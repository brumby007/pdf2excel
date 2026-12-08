# -*- coding: utf-8 -*-
"""Excel 导出：保留合并单元格、表头样式、安全的数据类型转换"""
import re
from decimal import Decimal, InvalidOperation
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter

NUM_RE = re.compile(r'^\(?[-+−]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\)?$')
PCT_RE = re.compile(r'^[-+−]?\d+(\.\d+)?%$')

def convert_value(s, mode="smart"):
    """返回 (值, 数字格式)。只有确定无损时才转为数字，否则保留文本。"""
    if mode == "text" or not s: return s, None
    t = s.strip().replace("−", "-").replace("，", ",")
    if "\n" in t: return s, None
    if PCT_RE.match(t):
        d = Decimal(t[:-1]); dec = len(t[:-1].split(".")[1]) if "." in t else 0
        return float(d / 100), "0" + ("." + "0" * dec if dec else "") + "%"
    if NUM_RE.match(t):
        neg = t.startswith("(") and t.endswith(")")
        core = t.strip("()").replace(",", "")
        digits = core.lstrip("+-").split(".")[0]
        if len(digits) > 1 and digits.startswith("0"): return s, None   # 编号/邮编，保持文本
        if len(core.replace(".", "").lstrip("+-")) > 15: return s, None  # 超过 Excel 精度(身份证/卡号)
        if t.startswith("(") != t.endswith(")"): return s, None
        try: d = Decimal(core)
        except InvalidOperation: return s, None
        if neg: d = -d
        dec = len(core.split(".")[1]) if "." in core else 0
        fmt = ("#,##0" if "," in t else "0") + ("." + "0" * dec if dec else "")
        if neg: fmt = fmt + ";(" + fmt + ")"
        v = int(d) if dec == 0 else float(d)
        return v, (fmt if fmt not in ("0",) else None)
    return s, None

def render_number(v, fmt):
    """按数字格式把值还原成显示文本，用于往返校验"""
    if fmt is None: fmt = "0"
    main = fmt.split(";")[0]
    pct = main.endswith("%"); dec = len(main.split(".")[1].rstrip("%")) if "." in main else 0
    d = Decimal(str(v)) * (100 if pct else 1)
    neg = d < 0 and ";" in fmt
    q = abs(d) if neg else d
    s = f"{q:,.{dec}f}" if "," in main else f"{q:.{dec}f}"
    if pct: s += "%"
    return f"({s})" if neg else s

def _norm(s):
    return s.strip().replace("−", "-").replace("，", ",").replace("+", "")

def check_roundtrip(text, v, fmt):
    """数值转换后显示是否与 PDF 原文完全一致"""
    if isinstance(v, str): return True
    try: return render_number(v, fmt) == _norm(text) or render_number(v, fmt).replace(",", "") == _norm(text).replace(",", "")
    except Exception: return False

import datetime as _dt
DATE_RES = [
    (re.compile(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$'), "yyyy-mm-dd"),
    (re.compile(r'^(\d{4})年(\d{1,2})月(\d{1,2})日$'), 'yyyy"年"m"月"d"日"'),
    (re.compile(r'^(\d{4})(\d{2})(\d{2})$'), "yyyy-mm-dd"),
]
DATETIME_RE = re.compile(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$')
YM_RE = [(re.compile(r'^(\d{4})[-/.](\d{1,2})$'), "yyyy-mm"), (re.compile(r'^(\d{4})年(\d{1,2})月$'), 'yyyy"年"m"月"')]

def parse_date(s):
    """返回 (datetime, 格式) 或 None"""
    t = s.strip()
    m = DATETIME_RE.match(t)
    try:
        if m:
            y, mo, d, h, mi, se = m.groups()
            return _dt.datetime(int(y), int(mo), int(d), int(h), int(mi), int(se or 0)), "yyyy-mm-dd hh:mm" + (":ss" if se else "")
        for rx, fmt in DATE_RES:
            m = rx.match(t)
            if m:
                y, mo, d = map(int, m.groups()); return _dt.datetime(y, mo, d), fmt
        for rx, fmt in YM_RE:
            m = rx.match(t)
            if m:
                y, mo = map(int, m.groups()); return _dt.datetime(y, mo, 1), fmt
    except ValueError:
        return None
    return None

COL_TYPES = {"auto": "自动", "text": "文本", "number": "数字", "date": "日期"}

def convert_typed(s, ctype="auto", mode="smart"):
    """按列类型转换，返回 (值, 格式, 问题说明或None)"""
    if not s or not s.strip(): return s, None, None
    if mode == "text" or ctype == "text": return s, None, None
    if ctype == "date":
        r = parse_date(s)
        if r: return r[0], r[1], None
        return s, None, f"「{s}」不是可识别的日期，已保留为文本"
    v, fmt = convert_value(s, "smart")
    if ctype == "number":
        if not isinstance(v, str):
            return v, fmt, None
        t = s.strip().replace(",", "")
        if re.fullmatch(r'[-+]?\d+(\.\d+)?', t):
            if len(t.lstrip("+-").replace(".", "")) > 15:
                return s, None, f"「{s}」超过 Excel 15 位精度，转数字会丢失末尾数字，已保留为文本"
            d = Decimal(t); dec = len(t.split(".")[1]) if "." in t else 0
            return (int(d) if dec == 0 else float(d)), ("0." + "0" * dec if dec else None), None   # 前导0被用户要求去掉
        return s, None, f"「{s}」不是数字，已保留为文本"
    return v, fmt, None

def infer_col_types(t):
    """自动模式下按整列判断：若某列含前导0编号等“文本型数字”，整列按文本处理，避免同列类型混杂。"""
    res = {}
    for j in range(t.ncols):
        vals = [r[j].text.strip() for r in t.grid[t.header_rows:] if r[j] and r[j].text.strip()]
        if not vals: continue
        codes = sum(1 for v in vals if re.fullmatch(r'0\d+', v))
        if codes and codes >= len(vals) * 0.3: res[j] = "text"; continue
        # 日期列：多数值是带分隔符的日期 => 整列按日期（纯 8 位数字也随列转为日期）
        dates = sum(1 for v in vals if not v.isdigit() and parse_date(v))
        if dates >= max(2, len(vals) * 0.6): res[j] = "date"
    return res

def effective_types(t):
    """用户指定优先；未指定的列用自动推断结果"""
    eff = infer_col_types(t)
    eff.update({j: ty for j, ty in (t.col_types or {}).items() if ty != "auto"})
    return eff

thin = Side(style="thin", color="000000")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HFILL = PatternFill("solid", fgColor="DDEBF7")
RFILL = PatternFill("solid", fgColor="FFC7CE")
YFILL = PatternFill("solid", fgColor="FFEB9C")

def _safe_title(s, used):
    """Excel 工作表名规则：≤31 字符、不含 \\ / * ? : [ ]、不以单引号开头/结尾、不叫 History、不区分大小写不可重名"""
    s = re.sub(r'[\\/*?:\[\]\x00-\x1f：]', '_', (s or "").strip())
    s = s.strip("'").strip() or "表格"
    if s.casefold() == "history": s = "History_1"
    s = s[:28]; base, k = s, 1
    while s.casefold() in used: k += 1; s = f"{base[:25]}_{k}"
    used.add(s.casefold()); return s

def verify_tables(tables, mode="smart"):
    """导出前的完整性校验，返回 [(表序号, 问题dict)]"""
    import re as _re
    out = []
    for ti, t in enumerate(tables):
        for it in t.issues: out.append((ti, it))
        eff = effective_types(t)
        for i, row in enumerate(t.grid):
            if i < t.header_rows: continue
            for j, c in enumerate(row):
                if not c or not c.text: continue
                ty = eff.get(j, "auto")
                v, fmt, err = convert_typed(c.text, ty, mode)
                if err:
                    out.append((ti, {"type": "类型", "page": None, "row": i, "col": j, "msg": err})); continue
                if ty == "auto" and not check_roundtrip(c.text, v, fmt):
                    out.append((ti, {"type": "类型", "page": None, "row": i, "col": j,
                                     "msg": f"「{c.text}」转数字后显示不一致，已保留为文本"}))
        # 结构检查：数据行中整行为空
        for i, row in enumerate(t.grid[t.header_rows:], t.header_rows):
            if all((c is None or not c.text) for c in row):
                out.append((ti, {"type": "空行", "page": None, "row": i, "col": None, "msg": "整行为空，请确认是否遗漏"}))
    return out

_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")

def _safe_text(v):
    """去掉 XML 非法控制字符；超长文本截断到 Excel 上限 32767"""
    if isinstance(v, str):
        v = _ILLEGAL.sub("", v)
        if len(v) > 32767: v = v[:32760] + "…"
    elif isinstance(v, float) and (v != v or v in (float("inf"), float("-inf"))):
        v = None
    return v

def _covered(ranges):
    cov = set()
    for (r0, c0, r1, c1) in ranges:
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1): cov.add((r, c))
    return cov

def write_tables(tables, out_path, mode="smart", one_sheet=False, with_title=True, report=True):
    wb = Workbook(); wb.remove(wb.active); used = set(); ws = None; r0 = 1
    problems = verify_tables(tables, mode); merged_cov = {}
    bad = {}
    for ti, it in problems:
        bad.setdefault(ti, {})[(it["row"], it["col"])] = it["type"]
    locs = []
    for ti, t in enumerate(tables):
        if not one_sheet or ws is None:
            name = _safe_title(getattr(t, "sheet_name", "") or (t.title if t.title and len(t.title) < 28 else f"表{ti+1}"), used)
            ws = wb.create_sheet(name); r0 = 1
        if with_title and t.title:
            ws.cell(r0, 1, _safe_text(t.title)).font = Font(bold=True, size=12); r0 += 1
        widths = {}; eff = effective_types(t)
        for i, row in enumerate(t.grid):
            for j, c in enumerate(row):
                if c is None: continue
                is_h = i < t.header_rows
                ty = eff.get(j, "auto")
                v, fmt, _ = (c.text, None, None) if is_h else convert_typed(c.text, ty, mode)
                if ty == "auto" and not check_roundtrip(c.text, v, fmt): v, fmt = c.text, None
                if not is_h and ty == "text" and c.text: fmt = "@"
                v = _safe_text(v)
                if (r0 + i, j + 1) in merged_cov.get(ws.title, set()): continue   # 防御：不往已合并区域写值
                cell = ws.cell(r0 + i, j + 1, v)
                if isinstance(v, str) and v.startswith("="): cell.data_type = "s"
                if fmt: cell.number_format = fmt
                cell.alignment = Alignment(wrap_text=True, vertical="center",
                                           horizontal="center" if is_h else ("right" if not isinstance(v, str) else "left"))
                if is_h: cell.font = Font(bold=True); cell.fill = HFILL
                elif c.bold: cell.font = Font(bold=True)
                if c.rowspan > 1 or c.colspan > 1:
                    rr1 = min(r0 + i + c.rowspan - 1, r0 + t.nrows - 1); cc1 = min(j + c.colspan, t.ncols)
                    rng = (r0 + i, j + 1, rr1, cc1)
                    cells_ = _covered([rng]); cov = merged_cov.setdefault(ws.title, set())
                    if not (cells_ & cov) and (rr1 > rng[0] or cc1 > rng[1]):
                        ws.merge_cells(start_row=rng[0], start_column=rng[1], end_row=rr1, end_column=cc1)
                        cov |= (cells_ - {(rng[0], rng[1])}); merged_cov.setdefault(ws.title + "#all", set()).update(cells_)
                if c.colspan == 1:
                    L = max((sum(2 if ord(ch) > 127 else 1 for ch in ln) for ln in c.text.split("\n")), default=0)
                    widths[j] = max(widths.get(j, 6), min(L + 2, 60))
        for i in range(t.nrows):
            for j in range(t.ncols): ws.cell(r0 + i, j + 1).border = BORDER
        for (bi, bj), typ in bad.get(ti, {}).items():
            fill = YFILL if typ in ("类型", "空行") else RFILL
            if bi is None: continue
            cols = [bj] if bj is not None else range(t.ncols)
            for cj in cols:
                if 0 <= bi < t.nrows and 0 <= cj < t.ncols: ws.cell(r0 + bi, cj + 1).fill = fill
        locs.append((ws.title, r0))
        for j, w in widths.items(): ws.column_dimensions[get_column_letter(j + 1)].width = w
        if t.header_rows and not one_sheet: ws.freeze_panes = ws.cell(r0 + t.header_rows, 1)
        r_end = r0 + t.nrows
        for f in t.footer: ws.cell(r_end, 1, _safe_text(f)).font = Font(italic=True, color="555555"); r_end += 1
        r0 = r_end + 2
    if not tables: wb.create_sheet("无表格")
    if report:
        rs = wb.create_sheet("校验报告", 0)
        rs.append(["表格", "所在工作表", "页码", "PDF字符数", "Excel字符数", "用户删除", "问题数", "识别置信度", "结论"])
        for ti, t in enumerate(tables):
            n_out = sum(len(re.sub(r"\s", "", c.text)) for r in t.grid for c in r if c)
            k = sum(1 for x, _ in problems if x == ti)
            conf = f"{getattr(t, 'confidence', 100)}（{getattr(t, 'level', '高')}）"
            concl = "⚠ 需核对" if k else ("✅ 通过" if getattr(t, "level", "高") == "高" else "✅ 字符完整，建议抽查结构")
            rm = getattr(t, "removed_chars", 0)
            if n_out + rm < t.src_chars and k == 0: concl = "⚠ 字符数不一致，请核对"
            rs.append([(f"表{ti+1} " + ("" if t.title.startswith("表") else t.title) + (f"（{t.title}）" if t.title.startswith("表") else "")).strip(), locs[ti][0], ",".join(map(str, t.pages)), t.src_chars, n_out, rm, k, conf, concl])
            cc = rs.cell(rs.max_row, 8)
            cc.fill = PatternFill("solid", fgColor={"高": "C6EFCE", "中": "FFEB9C", "低": "FFC7CE"}[getattr(t, "level", "高")])
        rs.append([]); rs.append(["表格", "页码", "Excel行", "Excel列", "类型", "说明"])
        for ti, it in problems:
            row = locs[ti][1] + it["row"] if it["row"] is not None else ""
            col = get_column_letter(it["col"] + 1) if it["col"] is not None else ""
            rs.append([f"表{ti+1}", it.get("page") or "", row, col, it["type"], _safe_text(it["msg"])])
        for ti, t in enumerate(tables):
            for rr in getattr(t, "reasons", []):
                row = locs[ti][1] + rr["row"] if rr.get("row") is not None else ""
                col = get_column_letter(rr["col"] + 1) if rr.get("col") is not None else ""
                rs.append([f"表{ti+1}", "", row, col, "提示" if rr["penalty"] else "信息", f"{rr['msg']}" + (f"（-{rr['penalty']}分）" if rr["penalty"] else "")])
        for c in rs[1]: c.font = Font(bold=True); c.fill = HFILL
        for col, wd in zip("ABCDEFGHI", (30, 18, 10, 10, 12, 70, 8, 14, 24)): rs.column_dimensions[col].width = wd
        rs.cell(len(tables) + 3, 1).font = Font(bold=True)
        rs.append([]); rs.append(["说明：红色=PDF 中有字符未进入表格（疑似遗漏/错位）；黄色=类型转换不一致或空行。识别置信度：高≥85、中60-84、低<60，“提示”行为降低置信度的原因，不代表数据错误，但建议人工核对对应位置。跨页重复的表头已从 PDF 字符数中扣除，PDF字符数 = Excel字符数 + 用户删除。"])
    # 原子写入：先写临时文件再替换，避免导出中断留下损坏文件
    import os as _os
    base, ext = _os.path.splitext(out_path)
    tmp = base + ".~tmp" + (ext or ".xlsx")
    try:
        wb.save(tmp)
        errs = validate_xlsx(tmp)
        if errs: raise ValueError("生成的 Excel 未通过结构校验：" + "；".join(errs[:5]))
        _os.replace(tmp, out_path)
    finally:
        if _os.path.exists(tmp): _os.remove(tmp)
    return problems

def validate_xlsx(path):
    """按 Excel 的严格规则检查文件结构，返回问题列表（空 = 通过）"""
    import zipfile
    from openpyxl.utils import range_boundaries, column_index_from_string
    errs = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if z.testzip() is not None: errs.append("压缩包损坏")
        wbx = z.read("xl/workbook.xml").decode("utf-8")
        sheets = re.findall(r'<sheet [^>]*name="([^"]+)"', wbx)
        low = [s.casefold() for s in sheets]
        if len(set(low)) != len(low): errs.append("工作表重名（Excel 不区分大小写）")
        for s in sheets:
            if len(s) > 31 or re.search(r'[\\/*?:\[\]]', s) or s.startswith("'") or s.endswith("'"):
                errs.append(f"非法工作表名 {s}")
        for n in names:
            if "webextension" in n: errs.append(f"包含外部加载项部件 {n}")
            if not re.match(r"xl/worksheets/sheet\d+\.xml$", n): continue
            x = z.read(n).decode("utf-8")
            ms = [range_boundaries(m) for m in re.findall(r'<mergeCell ref="([^"]+)"', x)]
            seen = {}
            for k, (c0, r0, c1, r1) in enumerate(ms):
                for r in range(r0, r1 + 1):
                    for c in range(c0, c1 + 1):
                        if (r, c) in seen: errs.append(f"{n} 合并单元格重叠"); break
                        seen[(r, c)] = k
            for m in re.finditer(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>(.*?)</c>)', x, re.S):
                col, row, inner = m.groups()
                key = (int(row), column_index_from_string(col))
                if inner and "<v>" in inner and key in seen:
                    k = seen[key]; c0, r0, c1, r1 = ms[k]
                    if key != (r0, c0): errs.append(f"{n} {col}{row} 位于合并区域内却有值")
                if inner and re.search(r"<v>(nan|inf|-inf|NaN)</v>", inner): errs.append(f"{n} {col}{row} 非法数值")
    return errs
