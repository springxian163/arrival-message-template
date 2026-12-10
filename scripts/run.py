# -*- coding: utf-8 -*-
"""
到货订单 -> 消息模板生成器

读一张到货验收表（xlsx/xls/csv），按 SAP 订单号分组，输出可直接粘贴到 IM 群的
到货消息模板纯文本。

核心口径（与用户约定）：
1. 一个 SAP 订单号一组；组内一笔一行，行间用换行分隔（不插入分隔符）。
2. 组内明细排序：日期升序，同日按原表顺序。
3. 同日同项目同订单的相邻行视为「同一批次」，合并成一行，物料用「、」串接。
   **批次内相同物料合并为一条**（数量相加），不重复书写同一物料描述。
4. 「同一批次」行在末尾追加标记（默认「同一批次」），可用 --batch-note "" 关闭。
   多行合并而来即算同一批次，即使合并后只剩一个物料型号也要加标记。
5. 备注里的扣减数量（如「扣30根」）不参与数量计算；**备注原文另起一行紧跟明细行输出**
   （2026-11 用户要求），可用 --no-remark-line 关闭。
6. 跨项目共用同一订单号时原样保留，并在报告里给出告警，不改数据。
7. 备注不只取「备注」列：所有未映射列里的文字一并采集（滤占位语、纯数字），
   因为扣减说明常写在无表头的空列里（如「-35根不合格道木」）。
   扣减识别支持 扣30根 / 扣除42根不合格道木 / -35根不合格道木。
8. 单位不乱加（2026-11-17）：道木按根；物料描述自带单位（如「/瓶」）不再追加；
   识别不出的物料保持无单位并在控制台提示，只有显式 --unit 才强制统一追加。

两种模式（--mode）：
  group  （默认，普通总结）：按 SAP 订单号分组，组头 + 明细 + 订单累计。
  monthly（月度/月度总结）：不分组，一行一条到货记录，按日期升序平铺（1 号在最上面），
          格式：
          2026/10/10，满来梁项目部到货，SAP:9100069023，物料：道木/180*180*1200/杂木，
          验收人：付宝民，数量 :3514，已扣除不合格30根
          ——「已扣除不合格N根」只在备注里有扣减时出现，无扣减时整段省略。
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import html
import io
import os
import re
import sys
import zipfile
from collections import OrderedDict

# ---------------------------------------------------------------- 列名识别
# 每个逻辑字段给一组候选别名，按顺序匹配，命中即止（子串匹配，忽略空格与大小写）
COLUMN_ALIASES = {
    "seq": ["序号", "编号", "行号"],
    "date": ["日期", "到货日期", "收货日期", "验收日期", "date"],
    "project": ["项目单位", "项目部", "使用单位", "项目", "矿点", "project"],
    "inspector": ["验收人", "验收员", "收货人", "inspector"],
    "order": ["SAP订单号", "SAP订单", "订单号", "采购订单号", "sap_order", "order"],
    "material": ["物料描述", "物料名称", "物资名称", "品名", "规格型号", "material"],
    "qty": ["数量", "到货数量", "验收数量", "件数", "qty", "quantity"],
    "unit": ["单位"],  # 台账自带单位列（如 PC/M），按原值输出，不猜不翻译
    "remark": ["备注", "说明", "remark", "note"],
}

# 台账里常夹着占位说明（合并单元格留下来的「图片同上」之类），当备注采集时要滤掉
REMARK_NOISE = ("图片", "为同一批次", "同上", "见附图", "附照片", "见附件")

REQUIRED = ["date", "project", "inspector", "order", "material", "qty"]


def _norm(s) -> str:
    return re.sub(r"\s+", "", str(s or "")).lower()


def map_columns(header):
    """表头 -> {逻辑字段: 列下标}"""
    mapping = {}
    used = set()
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            hit = None
            for idx, cell in enumerate(header):
                if idx in used:
                    continue
                # 单位列必须表头完全等于「单位」，避免误匹配「项目单位」
                if field == "unit" and _norm(cell) != _norm(alias):
                    continue
                if _norm(alias) in _norm(cell):
                    hit = idx
                    break
            if hit is not None:
                mapping[field] = hit
                used.add(hit)
                break
    missing = [f for f in REQUIRED if f not in mapping]
    return mapping, missing


# ---------------------------------------------------------------- 日期与数字
def parse_date(val):
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    s = str(val or "").strip()
    if not s:
        return None
    s = s.replace("年", "-").replace("月", "-").replace("日", "")
    m = re.match(r"^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r"^\s*(\d{1,2})[-/.](\d{1,2})", s)  # 缺年份时用基准年
    if m:
        return None
    return None


def parse_qty(val):
    if isinstance(val, (int, float)):
        return val
    s = str(val or "").replace(",", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def fmt_qty(v):
    if v is None:
        return "0"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return f"{v:g}" if isinstance(v, float) else str(v)


def fmt_date(d):
    return d.strftime("%Y/%m/%d") if d else ""


# ---------------------------------------------------------------- 单位口径
# 2026-11-17 用户明确要求：不要乱添加单位。
#   1. 道木按「根」计（默认 unit）；
#   2. 物料描述本身已带单位的（如「乙炔气/≥3.0KG/40L/瓶」的「瓶」），不再追加任何单位；
#   3. 其余识别不出的物料一律「不加单位」，并在控制台提示人工确认 / 用 --unit 指定。
# 显式传 --unit 时，才强制给所有物料统一追加该单位（覆盖自动判定）。
UNIT_TOKENS = {
    "根", "瓶", "罐", "方", "立方米", "块", "个", "只", "支", "张", "片", "台",
    "套", "件", "桶", "袋", "箱", "包", "卷", "把", "双", "副", "组", "车",
    "捆", "条", "扇", "樘", "米", "平米", "平方米", "吨", "公斤", "千克",
    "kg", "KG", "Kg", "L", "l", "ml", "ML", "车皮",
}


def material_has_unit(material):
    """物料描述末尾是否已自带单位（按 / 切分的最后一段，或末尾括号里的单位）。"""
    s = str(material or "").strip()
    if not s:
        return False
    tail = re.split(r"[/／]", s)[-1].strip()
    if tail in UNIT_TOKENS:
        return True
    pat = r"[（(]\s*(%s)\s*[)）]$" % "|".join(re.escape(u) for u in UNIT_TOKENS)
    return bool(re.search(pat, s))


def material_unit(material, cfg):
    """返回该物料在明细/累计行里要追加的单位字符串（可为空字符串）。"""
    if cfg.get("unit_explicit"):
        return cfg["unit"]
    # 台账自带「单位」列时按原值追加（PC / M 等），这是表里的数据，不是猜测
    from_sheet = (cfg.get("unit_map") or {}).get(material)
    if from_sheet:
        return " " + from_sheet
    if material_has_unit(material):
        return ""
    if "道木" in str(material or ""):
        return cfg["unit"]  # 道木按根，沿用 --unit（默认「 根」）
    return ""  # 未知物料：不乱加单位


def unknown_unit_materials(records, cfg=None):
    """列出既非道木、描述又没带单位、台账也没有单位列的物料，供控制台提示人工确认。"""
    out = []
    unit_map = (cfg or {}).get("unit_map") or {}
    for r in records:
        m = str(r.get("material") or "").strip()
        if not m or m in out:
            continue
        if m in unit_map or material_has_unit(m) or "道木" in m:
            continue
        out.append(m)
    return out


# ---------------------------------------------------------------- 读文件
def _rows_from_xlsx_zip(path, sheet_index=0):
    """openpyxl 卡死时（SAP 超大导出）用 zipfile 流式兜底。"""
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")]
        names.sort()
        target = names[sheet_index]
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            raw = z.read("xl/sharedStrings.xml").decode("utf-8", "ignore")
            for si in re.findall(r"<si>(.*?)</si>", raw, re.S):
                texts = re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)
                shared.append(html.unescape("".join(texts)))
        data = z.read(target).decode("utf-8", "ignore")
    rows = []
    for rm in re.finditer(r"<row[^>]*>(.*?)</row>", data, re.S):
        cells = []
        for cm in re.finditer(r"<c([^>]*)>(.*?)</c>|<c([^>]*)/>", rm.group(1), re.S):
            attrs = cm.group(1) or cm.group(3) or ""
            body = cm.group(2) or ""
            ref = re.search(r'r="([A-Z]+)\d+"', attrs)
            col = 0
            if ref:
                for ch in ref.group(1):
                    col = col * 26 + (ord(ch) - 64)
                col -= 1
            typ = re.search(r't="(\w+)"', attrs)
            typ = typ.group(1) if typ else "n"
            v = re.search(r"<v>(.*?)</v>", body, re.S)
            if typ == "s" and v:
                val = shared[int(v.group(1))] if int(v.group(1)) < len(shared) else ""
            elif typ == "inlineStr":
                t = re.findall(r"<t[^>]*>(.*?)</t>", body, re.S)
                val = html.unescape("".join(t))
            elif v:
                txt = html.unescape(v.group(1))
                try:
                    num = float(txt)
                    val = int(num) if num.is_integer() and abs(num) < 1e15 else num
                except ValueError:
                    val = txt
            else:
                val = ""
            while len(cells) <= col:
                cells.append("")
            cells[col] = val
        while cells and cells[-1] == "":
            cells.pop()
        if cells:
            rows.append(tuple(cells))
    return rows


def load_rows(path, sheet=None):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".tsv"):
        enc = "utf-8-sig"
        with open(path, "r", encoding=enc, errors="ignore", newline="") as f:
            sample = f.read(4096)
            try:
                sample.encode("utf-8").decode("utf-8")
            except UnicodeDecodeError:
                enc = "gbk"
        with open(path, "r", encoding=enc, errors="ignore", newline="") as f:
            delim = "\t" if ext == ".tsv" else ","
            return [tuple(r) for r in csv.reader(f, delimiter=delim)]

    try:
        import openpyxl
    except ImportError:
        return _rows_from_xlsx_zip(path)

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return _rows_from_xlsx_zip(path)
    try:
        if sheet:
            ws = wb[sheet]
        else:
            ws = wb.worksheets[0]
        rows = []
        for r in ws.iter_rows(values_only=True):
            rows.append(tuple("" if c is None else c for c in r))
        wb.close()
        if len(rows) <= 1:
            wb2 = None
            return _rows_from_xlsx_zip(path)
        return rows
    finally:
        try:
            wb.close()
        except Exception:
            pass


# ---------------------------------------------------------------- 解析数据
def _is_noise(t):
    return any(k in t for k in REMARK_NOISE)


def _extra_notes(row, used_idx):
    """采集「备注」列之外的散落文字。

    台账里扣减说明常常写在没表头的空列里（如「-35根不合格道木」），
    只读表头叫「备注」的那一列会漏。规则：所有未被映射的列，取非空文字，
    滤掉图片/同一批次这类占位说明与纯数字，按出现顺序去重。
    """
    out = []
    for i, c in enumerate(row):
        if i in used_idx:
            continue
        t = re.sub(r"\s+", " ", str(c if c is not None else "")).strip()
        if not t or _is_noise(t):
            continue
        if re.fullmatch(r"[-+]?\d+(?:[.,]\d+)?", t):  # 纯数字（序号/空列残值）不要
            continue
        if t not in out:
            out.append(t)
    return out


def build_records(rows, base_year=None):
    mapping, missing = map_columns(rows[0])
    if missing:
        raise SystemExit(
            "表头缺少必需列：%s\n已识别到：%s\n首行表头：%s"
            % ("、".join(missing), mapping, rows[0])
        )
    used_idx = set(mapping.values())

    records = []
    warnings = []
    for r_no, row in enumerate(rows[1:], start=2):
        def cell(field):
            idx = mapping.get(field)
            if idx is None or idx >= len(row):
                return ""
            return row[idx]

        order = str(cell("order")).strip()
        if order.endswith(".0"):
            order = order[:-2]
        if not order or _norm(order) in ("none", "合计", "小计"):
            continue
        if _norm(cell("material")) in ("", "none") and _norm(cell("qty")) in ("", "none"):
            continue  # 空行 / 说明行

        d = parse_date(cell("date"))
        if d is None and base_year:
            s = str(cell("date") or "")
            m = re.match(r"^\s*(\d{1,2})[-/.](\d{1,2})", s)
            if m:
                d = dt.date(base_year, int(m.group(1)), int(m.group(2)))
        if d is None:
            warnings.append("第 %d 行订单 %s 日期无法识别：%r" % (r_no, order, cell("date")))

        qty = parse_qty(cell("qty"))
        if qty is None:
            warnings.append("第 %d 行订单 %s 数量无法识别：%r" % (r_no, order, cell("qty")))

        # 备注 = 表头「备注」列 + 散落在无表头列里的说明（去重、去占位语）
        remarks = []
        prim = re.sub(r"\s+", " ", str(cell("remark") or "")).strip()
        if prim and not _is_noise(prim):
            remarks.append(prim)
        for t in _extra_notes(row, used_idx):
            if t not in remarks:
                remarks.append(t)

        records.append({
            "row": r_no,
            "order": order,
            "project": str(cell("project")).strip(),
            "inspector": str(cell("inspector")).strip(),
            "material": str(cell("material")).strip(),
            "unit": str(cell("unit") or "").strip(),
            "qty": qty,
            "date": d,
            "remark": "；".join(remarks),
        })
    return records, warnings


# ---------------------------------------------------------------- 分组与渲染
def group_records(records):
    groups = OrderedDict()
    for rec in records:
        groups.setdefault(rec["order"], []).append(rec)
    # 组间按首次到货日期排序
    def key(kv):
        ds = [r["date"] for r in kv[1] if r["date"]]
        return (min(ds) if ds else dt.date.max, kv[0])
    return OrderedDict(sorted(groups.items(), key=key))


def _add_material(bucket, material, qty):
    """批次内累加物料：相同物料描述合并为一条（数量相加），保持首次出现顺序。

    例：两行都是「道木/180*180*1200/杂木」1342 + 845 -> 一条 2187，
    而不是「道木/... 1342 根、道木/... 845 根」重复两遍。
    """
    for i, (m, q) in enumerate(bucket):
        if m == material:
            bucket[i] = (m, (q or 0) + (qty or 0))
            return
    bucket.append((material, qty))


def merge_batches(recs):
    """同日同项目同验收人的相邻行合并为一条，物料串接（同类物料自动去重合并）。"""
    out = []
    for rec in recs:
        prev = out[-1] if out else None
        if (
            prev
            and prev["date"] == rec["date"]
            and prev["project"] == rec["project"]
            and prev["inspector"] == rec["inspector"]
        ):
            _add_material(prev["materials"], rec["material"], rec["qty"])
            prev["qty"] = (prev["qty"] or 0) + (rec["qty"] or 0)
            prev["batch"] = True
            if rec["remark"] and rec["remark"] not in prev["remarks"]:
                prev["remarks"].append(rec["remark"])
        else:
            out.append({
                "date": rec["date"],
                "project": rec["project"],
                "inspector": rec["inspector"],
                "materials": [(rec["material"], rec["qty"])],
                "qty": rec["qty"] or 0,
                "batch": False,
                "remarks": [rec["remark"]] if rec["remark"] else [],
            })
    return out


def render_group(order, recs, cfg):
    recs = sorted(recs, key=lambda r: (r["date"] or dt.date.max, r["row"]))
    lines = merge_batches(recs)

    # 组头
    head = None
    for tpl in (cfg["head"], "", cfg["head_plain"]):
        try:
            head = tpl.format(order=order)
            break
        except (KeyError, IndexError):
            head = None
    if head is None:
        head = "SAP 订单号：%s" % order

    out = [head] if head else []
    total = 0
    all_remarks = []
    # 按物料型号累计：保持首次出现顺序
    by_model = OrderedDict()
    for ln in lines:
        if len(ln["materials"]) == 1:
            mats = ln["materials"][0][0]
        else:
            mats = "、".join(
                "%s %s%s" % (m, fmt_qty(q), material_unit(m, cfg))
                for m, q in ln["materials"]
            )
        parts = [fmt_date(ln["date"])] if ln["date"] else []
        parts.append(cfg["project_fmt"].format(project=ln["project"]))
        parts.append(cfg["material_fmt"].format(material=mats))
        parts.append(cfg["inspector_fmt"].format(inspector=ln["inspector"]))
        parts.append(cfg["qty_fmt"].format(qty=fmt_qty(ln["qty"])))
        line = "，".join(p for p in parts if p)
        # 多行合并即「同一批次」，即使去重后只剩一个物料型号也保留标记
        if cfg["batch_note"] and ln["batch"]:
            line += "（%s）" % cfg["batch_note"]
        out.append(line)
        # 备注原文另起一行，紧贴明细行
        if cfg.get("show_remark", True) and cfg.get("remark_line", True):
            for rm in ln["remarks"]:
                out.append(rm)
        total += ln["qty"] or 0
        for m, q in ln["materials"]:
            by_model[m] = by_model.get(m, 0) + (q or 0)
        for rm in ln["remarks"]:
            all_remarks.append("%s %s" % (fmt_date(ln["date"]), rm) if ln["date"] else rm)

    if cfg["show_total"]:
        if cfg.get("total_mode", "model") == "model" and by_model:
            tail = cfg["total_by_model_fmt"].format(
                items="、".join("%s %s%s" % (m, fmt_qty(q), material_unit(m, cfg))
                               for m, q in by_model.items())
            )
        else:
            tail = cfg["total_fmt"].format(order=order, total=fmt_qty(total))
        if all_remarks and cfg.get("show_remark", True) and not cfg.get("remark_line", True):
            tail += "（备注：%s）" % "，".join(all_remarks)
        out.append(tail)
    return "\n".join(out), total, all_remarks, len(lines)


# ---------------------------------------------------------------- 月度总结模式
# 月度消息：一行一条，按日期升序（1 号在最上面），不再按订单号分组、不出累计行。
# 扣减根数的几种实际写法：
#   扣30根 / 扣除42根不合格道木 / -35根不合格道木 / －35根 / 不合格35根
DEDUCT_PATTERNS = [
    r"扣\s*除?\s*[-－—]?\s*(\d+)\s*根",
    r"扣\s*除?[^\d]{0,4}?(\d+)\s*(?:根|$)",
    r"(?:^|[\s，,；;、])[-－—]\s*(\d+)\s*根",
    r"不合格[^\d]{0,3}(\d+)\s*根",
    r"[-－—]\s*(\d+)\s*(?:根|$)",
]


def extract_deduct(remark):
    """从备注取扣减根数：'扣除42根不合格道木'->42；'扣30根'->30；'-35根不合格道木'->35。"""
    if not remark:
        return None
    text = str(remark)
    for pat in DEDUCT_PATTERNS:
        m = re.search(pat, text)
        if m:
            try:
                n = int(m.group(1))
            except (TypeError, ValueError):
                continue
            if n > 0:
                return n
    return None


def split_deduct(remark):
    """备注 -> (扣减根数 or None, 剩余非扣减文字)。扣减那句从文字里剔掉，避免重复输出。"""
    if not remark:
        return None, ""
    n = extract_deduct(remark)
    if n is None:
        return None, str(remark)
    rest = []
    for seg in re.split(r"[；;]", str(remark)):
        seg = seg.strip()
        if not seg:
            continue
        if extract_deduct(seg) is not None and re.search(r"\d", seg) and len(seg) <= 24:
            continue  # 这句就是扣减说明，已单独表达
        rest.append(seg)
    return n, "；".join(rest)


def monthly_project(p):
    """项目名补「项目部」后缀，已带则不再重复（满来梁 -> 满来梁项目部）。"""
    p = (p or "").strip()
    if not p:
        return ""
    if p.endswith("项目部") or p.endswith("项目"):
        return p
    return p + "项目部"


def _material_text(materials, cfg):
    """单物料只写描述；多物料带数量与单位（与分组模式口径一致）。"""
    if not materials:
        return ""
    if len(materials) == 1:
        return materials[0][0]
    return "、".join("%s %s%s" % (m, fmt_qty(q), material_unit(m, cfg))
                     for m, q in materials)


def merge_monthly(recs):
    """月度模式可选合并：同日 + 同项目 + 同验收人 + 同订单号的相邻行并为一条。"""
    out = []
    for rec in recs:
        prev = out[-1] if out else None
        if (
            prev
            and prev["date"] == rec["date"]
            and prev["project"] == rec["project"]
            and prev["inspector"] == rec["inspector"]
            and prev["order"] == rec["order"]
        ):
            _add_material(prev["materials"], rec["material"], rec["qty"])
            prev["qty"] = (prev["qty"] or 0) + (rec["qty"] or 0)
            if rec["remark"] and rec["remark"] not in prev["remarks"]:
                prev["remarks"].append(rec["remark"])
        else:
            out.append({
                "date": rec["date"],
                "project": rec["project"],
                "inspector": rec["inspector"],
                "order": rec["order"],
                "materials": [(rec["material"], rec["qty"])],
                "qty": rec["qty"] or 0,
                "remarks": [rec["remark"]] if rec["remark"] else [],
            })
    return out


def render_monthly(records, cfg, merge=False):
    """月度总结：按日期升序（1 号在最上面）平铺，一行一条到货记录。"""
    recs = sorted(records, key=lambda r: (r["date"] or dt.date.max, r["row"]))
    if merge:
        items = merge_monthly(recs)
    else:
        items = [{
            "date": r["date"],
            "project": r["project"],
            "inspector": r["inspector"],
            "order": r["order"],
            "materials": [(r["material"], r["qty"])],
            "qty": r["qty"] or 0,
            "remarks": [r["remark"]] if r["remark"] else [],
        } for r in recs]

    lines = []
    for it in items:
        parts = []
        if it["date"]:
            parts.append(fmt_date(it["date"]))
        proj = monthly_project(it["project"])
        if proj:
            parts.append(cfg["monthly_project_fmt"].format(project=proj))
        if it["order"]:
            parts.append(cfg["monthly_sap_fmt"].format(order=it["order"]))
        mat = _material_text(it["materials"], cfg)
        if mat:
            parts.append(cfg["monthly_material_fmt"].format(material=mat))
        if it["inspector"]:
            parts.append(cfg["monthly_inspector_fmt"].format(inspector=it["inspector"]))
        parts.append(cfg["monthly_qty_fmt"].format(qty=fmt_qty(it["qty"])))
        line = cfg["monthly_join"].join(parts)

        # 扣减：只有备注里真的扣了才追加「已扣除不合格N根」，无扣减整段不出现
        deducts, raws = [], []
        for rm in it["remarks"]:
            n, rest = split_deduct(rm)
            if n is not None:
                deducts.append(n)
            if rest:
                raws.append(rest)
        if deducts:
            line += cfg["monthly_join"] + cfg["monthly_deduct_fmt"].format(
                deduct=fmt_qty(sum(deducts)))
        if raws and cfg.get("show_remark", True):
            line += cfg["monthly_join"] + "；".join(raws)
        lines.append(line)
    # 每条消息之间空一行（一个回车分行），便于在 IM 里逐条阅读/复制
    return cfg.get("monthly_sep", "\n\n").join(lines)


DEFAULTS = {
    "head": "SAP 订单号：{order}",
    "head_plain": "订单号：{order}",
    "project_fmt": "{project}到货",
    "material_fmt": "物料：{material}",
    "inspector_fmt": "验收人：{inspector}",
    "qty_fmt": "数量 {qty}",
    "total_fmt": "订单累计：{total}",
    "total_by_model_fmt": "订单累计：{items}",
    "total_mode": "model",
    "batch_note": "同一批次",
    "unit": " 根",  # 仅用于道木等已知按根计量的物料；显式 --unit 时覆盖全部
    "unit_explicit": False,
    "show_total": True,
    "remark_line": True,
    # ---- 月度总结模式（--mode monthly）
    "monthly_project_fmt": "{project}到货",
    "monthly_sap_fmt": "SAP:{order}",
    "monthly_material_fmt": "物料：{material}",
    "monthly_inspector_fmt": "验收人：{inspector}",
    "monthly_qty_fmt": "数量 :{qty}",
    "monthly_deduct_fmt": "已扣除不合格{deduct}根",
    "monthly_join": "，",
    "monthly_sep": "\n\n",
}


def main():
    ap = argparse.ArgumentParser(description="到货订单 -> 消息模板（按 SAP 订单号分组）")
    ap.add_argument("--file", required=True, help="到货订单表路径 xlsx/xls/csv")
    ap.add_argument("--out", help="输出 txt 路径；缺省与源文件同目录")
    ap.add_argument("--sheet", help="工作表名，缺省第一张")
    ap.add_argument("--unit", default=None,
                    help='手动指定单位（如 " 根" " 方"），强制应用于所有物料；'
                         '缺省时不乱加：道木按根，描述自带单位（如 /瓶）不加，'
                         '其余未知物料不加单位并提示确认')
    ap.add_argument("--no-total", action="store_true", help="不输出订单累计行")
    ap.add_argument("--no-remark", action="store_true", help="完全不输出备注（行内与累计行都不写）")
    ap.add_argument("--no-remark-line", action="store_true",
                    help="备注不另起一行，改回附在累计行末尾「（备注：…）」")
    ap.add_argument("--total-mode", choices=["model", "sum"], default="model",
                    help="累计方式：model=按物料型号分别累计（默认）；sum=订单总数量")
    ap.add_argument("--batch-note", default=DEFAULTS["batch_note"],
                    help='同批次标记文字，传 "" 关闭')
    ap.add_argument("--no-head", action="store_true", help="不输出「SAP 订单号：xxx」组头")
    ap.add_argument("--sep", default="\n\n", help="组间分隔，默认两个换行")
    ap.add_argument("--base-year", type=int, help="日期缺年份时补的年份")
    ap.add_argument("--title", default="", help="文件首行标题")
    ap.add_argument("--deduct", action="store_true",
                    help="从备注「扣N根」再扣一次数量；默认关闭——台账数量通常已是扣后数，慎用")
    ap.add_argument("--mode", choices=["group", "monthly"], default="group",
                    help="group=按 SAP 订单号分组（普通总结，默认）；"
                         "monthly=月度总结（按日期 1-31 平铺，一行一条）")
    ap.add_argument("--monthly-merge", action="store_true",
                    help="月度模式下合并同日同项目同验收人同订单的行（默认不合并）")
    ap.add_argument("--monthly-sep", default="\n\n",
                    help='月度模式下每条消息之间的分隔，默认两个换行（即每条后空一行）；'
                         '传 "\\n" 回到紧凑的单换行')
    ap.add_argument("--month", help="只保留指定月份的数据，格式 2026-10")
    args = ap.parse_args()

    if not os.path.exists(args.file):
        raise SystemExit("文件不存在：%s" % args.file)

    rows = load_rows(args.file, args.sheet)
    if not rows:
        raise SystemExit("未读到任何数据")
    records, warnings = build_records(rows, args.base_year)
    if not records:
        raise SystemExit("未解析到有效数据行，请检查表头")

    if args.month:
        mm = re.match(r"^\s*(\d{4})[-/.](\d{1,2})\s*$", str(args.month))
        if not mm:
            raise SystemExit("--month 格式应为 2026-10，收到：%s" % args.month)
        _y, _m = int(mm.group(1)), int(mm.group(2))
        kept = [r for r in records if r["date"] and r["date"].year == _y and r["date"].month == _m]
        if not kept:
            raise SystemExit("按 --month %s 过滤后无数据" % args.month)
        records = kept

    if args.deduct:
        # 注意：用户的台账「数量」列本身就是扣减后的实际验收数，
        # 所以扣减只在显式传 --deduct 时执行，默认绝不再扣一次。
        for rec in records:
            n = extract_deduct(rec["remark"] or "")
            if n and rec["qty"]:
                rec["qty"] = max(0, rec["qty"] - n)

    cfg = dict(DEFAULTS)
    cfg["unit_map"] = {r["material"]: r["unit"] for r in records if r.get("unit")}
    cfg["unit_explicit"] = args.unit is not None
    if args.unit is not None:
        cfg["unit"] = args.unit
    cfg["batch_note"] = args.batch_note
    cfg["show_total"] = not args.no_total
    cfg["show_remark"] = not args.no_remark
    cfg["remark_line"] = not args.no_remark_line
    cfg["total_mode"] = args.total_mode
    cfg["monthly_sep"] = args.monthly_sep
    if args.no_head:
        cfg["head"] = ""
    if args.deduct:
        cfg["total_fmt"] = "订单累计：{total}"

    groups = None
    if args.mode == "monthly":
        body = render_monthly(records, cfg, merge=args.monthly_merge)
    else:
        groups = group_records(records)
        blocks = []
        report = []
        for order, recs in groups.items():
            block, total, remarks, n = render_group(order, recs, cfg)
            if block:
                blocks.append(block)
            projects = sorted({r["project"] for r in recs})
            report.append((order, n, len(recs), total, projects))
        body = args.sep.join(blocks)

    text = body
    if args.title:
        text = args.title + "\n\n" + text
    text += "\n"

    out_path = args.out or os.path.join(
        os.path.dirname(os.path.abspath(args.file)),
        "月度到货消息.txt" if args.mode == "monthly" else "到货消息模板.txt",
    )
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with open(out_path, "w", encoding="utf-8-sig", newline="\n") as f:
        f.write(text)

    # ---- 控制台报告
    print("=" * 64)
    print("到货消息模板已生成：%s" % out_path)
    print("=" * 64)
    if args.mode == "monthly":
        ds = sorted([r["date"] for r in records if r["date"]])
        span = ("%s ~ %s" % (fmt_date(ds[0]), fmt_date(ds[-1]))) if ds else "—"
        print("模式：月度总结（按日期升序）  数据行 %d 条 -> 消息 %d 条"
              % (len(records), len([x for x in body.splitlines() if x.strip()])))
        print("日期范围：%s%s" % (span, "  已合并同日同单行" if args.monthly_merge else ""))
        print("-" * 64)
    else:
        print("数据行 %d 条 -> 订单号 %d 个" % (len(records), len(groups)))
        print("-" * 64)
        for order, n_msg, n_row, total, projects in report:
            flag = "  ⚠ 跨项目：%s" % "/".join(projects) if len(projects) > 1 else ""
            print("  %-14s %d 行 -> %d 条消息  累计 %s%s"
                  % (order, n_row, n_msg, fmt_qty(total), flag))
        print("-" * 64)
    for w in warnings:
        print("  ! " + w)
    if not cfg["unit_explicit"]:
        for m in unknown_unit_materials(records, cfg):
            print("  ! 单位未定：物料「%s」描述未带单位、也不属于已知按根计的品类，"
                  "已原样输出未追加单位；请人工确认，必要时传 --unit" % m)
    if groups is not None and any(len(p) > 1 for *_, p in report):
        print("  ! 存在同一订单号挂多个项目单位，已按原表保留，请人工核对")
    print("-" * 64)
    print(text)


if __name__ == "__main__":
    main()
