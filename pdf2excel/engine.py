# -*- coding: utf-8 -*-
"""PDF 表格识别核心引擎（矢量 PDF，不含 OCR）"""
import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple
import pdfplumber

CJK = re.compile(r'[\u3400-\u9fff\uf900-\ufaff\u3000-\u303f\uff00-\uffef]')

@dataclass
class Cell:
    text: str = ""
    rowspan: int = 1
    colspan: int = 1
    bold: bool = False

@dataclass
class TableData:
    grid: List[List[Optional[Cell]]]        # None 表示被合并单元格覆盖
    header_rows: int = 0
    pages: List[int] = field(default_factory=list)
    bbox: Tuple = None
    col_x: List[float] = field(default_factory=list)
    title: str = ""
    footer: List[str] = field(default_factory=list)
    method: str = "lattice"
    issues: List[dict] = field(default_factory=list)   # 校验问题
    src_chars: int = 0                                  # PDF 中表格区域内的字符总数
    col_types: dict = field(default_factory=dict)      # 列号 -> auto/text/number/date
    merge_notes: List[dict] = field(default_factory=list)  # 跨页合并判断记录
    confidence: int = 100                               # 识别置信度 0-100
    level: str = "高"
    reasons: List[dict] = field(default_factory=list)   # 扣分原因
    sheet_name: str = ""                                # 自定义工作表名
    dropped_cols: List[str] = field(default_factory=list)  # 被删除列的表头名（用于保存模板）
    template: str = ""                                  # 已套用的模板名
    removed_chars: int = 0                              # 用户主动删除的字符数（删行/删列/删表头）
    @property
    def nrows(self): return len(self.grid)
    @property
    def ncols(self): return len(self.grid[0]) if self.grid else 0
    def values(self):
        return [[(c.text if c else "") for c in r] for r in self.grid]

def _cluster(vals, tol=2.0):
    vals = sorted(vals); out = []
    for v in vals:
        if out and abs(v - out[-1][-1]) <= tol: out[-1].append(v)
        else: out.append([v])
    return [sum(g)/len(g) for g in out]

def _idx(arr, v, tol=2.5):
    best = min(range(len(arr)), key=lambda i: abs(arr[i]-v))
    return best if abs(arr[best]-v) <= tol else None

def _is_bold(ch):
    return "bold" in (ch.get("fontname") or "").lower() or "black" in (ch.get("fontname") or "").lower()

def chars_to_text(chars):
    """把单元格内字符拼成文字；兼容横排、竖排(逐字堆叠)、旋转文字。"""
    if not chars: return ""
    sp_chars = [c for c in chars if c["text"] == " "]
    chars = [c for c in chars if c["text"] != " "]
    if not chars: return ""
    rot = [c for c in chars if not c.get("upright", True)]
    if len(rot) > len(chars) / 2:
        # 旋转文字：按列(x)分组，列内按 y 排序；逆时针旋转为自下而上
        m = rot[0].get("matrix") or (1, 0, 0, 1, 0, 0)
        bottom_up = m[1] > 0
        cols = {}
        for c in rot:
            k = round(c["x0"] / max(c["size"] * .6, 1))
            cols.setdefault(k, []).append(c)
        parts = []
        for k in sorted(cols, reverse=not bottom_up):
            cs = sorted(cols[k], key=lambda c: c["top"], reverse=bottom_up)
            parts.append("".join(c["text"] for c in cs))
        return "\n".join(parts).strip()
    # 横排：按行聚类
    chars = sorted(chars, key=lambda c: (round(c["top"]), c["x0"]))
    lines = []
    for c in chars:
        h = c["bottom"] - c["top"]
        if lines and abs(c["top"] - lines[-1][0]["top"]) <= h * 0.5:
            lines[-1].append(c)
        else:
            lines.append([c])
    # 竖排堆叠：每行只有 1 个字且 x 基本一致 -> 直接拼接
    if len(lines) >= 2 and all(len(l) == 1 for l in lines):
        xs = [l[0]["x0"] for l in lines]
        if max(xs) - min(xs) < lines[0][0]["size"] * 0.8:
            return "".join(l[0]["text"] for l in lines).strip()
    out = []
    for l in lines:
        l.sort(key=lambda c: c["x0"]); s = ""; prev = None
        for c in l:
            if prev is not None:
                gap = c["x0"] - prev["x1"]
                has_sp = any(prev["x1"] - 0.5 <= (q["x0"] + q["x1"]) / 2 <= c["x0"] + 0.5
                             and abs(q["top"] - c["top"]) < c["size"] * 0.5 for q in sp_chars)
                if has_sp and not s.endswith(" "): s += " "
                elif gap > c["size"] * 0.25 and not (CJK.match(c["text"]) and CJK.match(prev["text"])) and not s.endswith(" "):
                    s += " "
            s += c["text"]; prev = c
        out.append(s.strip())
    # 多行：中文直接相连，英文以空格；保留真实换行
    res = out[0]
    for t in out[1:]:
        res += "\n" + t
    return res.strip()

def _grid_from_cells(page, cells, bbox):
    """由单元格矩形重建网格；字符按中心点二分定位到所属(合并)单元格，O(字符数·log)"""
    from bisect import bisect_right
    xs = _cluster([c[0] for c in cells] + [c[2] for c in cells])
    ys = _cluster([c[1] for c in cells] + [c[3] for c in cells])
    nr, nc = len(ys) - 1, len(xs) - 1
    if nr < 1 or nc < 1: return None
    grid = [[None] * nc for _ in range(nr)]
    owner = [[None] * nc for _ in range(nr)]
    for (x0, y0, x1, y1) in sorted(cells, key=lambda b: (b[1], b[0])):
        c0, c1, r0, r1 = _idx(xs, x0), _idx(xs, x1), _idx(ys, y0), _idx(ys, y1)
        if None in (c0, c1, r0, r1) or c1 <= c0 or r1 <= r0: continue
        if any(owner[r][c] is not None for r in range(r0, r1) for c in range(c0, c1)): continue
        grid[r0][c0] = Cell("", r1 - r0, c1 - c0)
        for r in range(r0, r1):
            for c in range(c0, c1): owner[r][c] = (r0, c0)
    for r in range(nr):
        for c in range(nc):
            if owner[r][c] is None: grid[r][c] = Cell(""); owner[r][c] = (r, c)
    bx0, by0, bx1, by1 = bbox
    bucket, n_chars, lost = {}, 0, []
    for ch in page.chars:
        t = ch["text"]
        if not t or (t != " " and not t.strip()): continue
        cx, cy = (ch["x0"] + ch["x1"]) / 2, (ch["top"] + ch["bottom"]) / 2
        if not (bx0 - 1 <= cx <= bx1 + 1 and by0 - 1 <= cy <= by1 + 1): continue
        ci = min(max(bisect_right(xs, cx) - 1, 0), nc - 1)
        ri = min(max(bisect_right(ys, cy) - 1, 0), nr - 1)
        bucket.setdefault(owner[ri][ci], []).append(ch)
        if t != " ": n_chars += 1
    for (r, c), chs in bucket.items():
        cell = grid[r][c]; real = [x for x in chs if x["text"] != " "]
        cell.text = chars_to_text(chs)
        cell.bold = bool(real) and sum(_is_bold(x) for x in real) > len(real) / 2
    _grid_from_cells.last = {"lost": lost, "n": n_chars, "ys": ys}
    return grid, xs

NUMLIKE_H = re.compile(r'^\(?[-+−]?[\d,]+(\.\d+)?\)?%?$')
COLNO = set("甲乙丙丁戊己庚辛壬癸")

def _owner_cells(row):
    return [c for c in row if c is not None]

def _is_colno_row(row):
    """栏次行：甲 乙 1 2 3 … / A B C … / (1)(2)(3)…"""
    vals = [re.sub(r"[()（）\s栏]", "", c.text) for c in _owner_cells(row) if c.text.strip()]
    if len(vals) < 3: return False
    digits = [int(v) for v in vals if v.isdigit()]
    other = [v for v in vals if not v.isdigit()]
    if other and not all(v in COLNO or re.fullmatch(r"[A-Z]", v) for v in other): return False
    if len(digits) >= 2:
        return all(b - a == 1 for a, b in zip(digits, digits[1:])) and digits[0] <= 2
    return len(other) >= 3 and not digits

def _isnum(t):
    t = t.replace(" ", "").replace("−", "-")
    return bool(NUMLIKE_H.match(t)) and any(ch.isdigit() for ch in t)

def _guess_header(grid):
    """多级表头识别（支持 5 行以上、大量合并/拆分）：
    1) 结构闭包：表头内的纵向合并必须完整；表头内的横向合并其下方被拆分的行也属于表头
    2) 栏次行(甲 乙 1 2 3…)属于表头
    3) 与数据区“列类型画像”对比：在数值列出现文字的行属于表头；加粗行属于表头
    """
    n = len(grid)
    if n < 2: return 0
    limit = min(n - 1, 25)
    owners = {}
    for r, row in enumerate(grid):
        for c, cell in enumerate(row):
            if cell is not None: owners[(r, c)] = cell
    def num_ratio(r):
        vals = [c.text.strip() for c in grid[r] if c is not None and c.text.strip()]
        return (sum(_isnum(v) for v in vals) / len(vals)) if vals else 0.0
    def closure(h):
        changed = True
        while changed and h < limit:
            changed = False
            for r in range(h):
                for c, cell in enumerate(grid[r]):
                    if cell is None: continue
                    if r + cell.rowspan > h:
                        h = min(r + cell.rowspan, limit); changed = True
                    if cell.colspan > 1:
                        below = r + cell.rowspan
                        if below < n and below >= h:
                            split = any(grid[below][k] is not None and grid[below][k].colspan < cell.colspan
                                        for k in range(c, c + cell.colspan))
                            if split and num_ratio(below) < 0.6 and not all(
                                    grid[below][k] is None or not grid[below][k].text.strip() for k in range(c, c + cell.colspan)):
                                h = min(below + 1, limit); changed = True
        return h
    # 数据区画像：下半部分每列的主导类型
    body = list(range(max(1, n // 2), n))
    prof = {}
    for j in range(len(grid[0])):
        vals = [grid[r][j].text.strip() for r in body if grid[r][j] is not None and grid[r][j].text.strip()]
        if len(vals) >= 2: prof[j] = sum(_isnum(v) for v in vals) / len(vals)
    numcols = [j for j, p in prof.items() if p >= 0.7]
    body_bold = sum(1 for r in body for c in grid[r] if c is not None and c.text.strip() and c.bold)
    body_cnt = sum(1 for r in body for c in grid[r] if c is not None and c.text.strip()) or 1
    def header_like(r):
        row = grid[r]
        if _is_colno_row(row): return True
        cells = [(j, c) for j, c in enumerate(row) if c is not None and c.text.strip()]
        if not cells: return False
        if numcols:
            hit = [j for j, c in cells if j in numcols]
            text_in_num = [j for j, c in cells if j in numcols and not _isnum(c.text)]
            if hit and len(text_in_num) >= max(1, len(hit) * 0.5): return True
            if hit: return False
        if body_bold / body_cnt < 0.2 and all(c.bold for _, c in cells): return True
        return False
    h = closure(1)
    while h < limit:
        if header_like(h): h = closure(h + 1)
        else: break
    # 数据区若没有数值列，回退到结构判断，避免把整张文字表当表头
    if not numcols:
        h = closure(1)
        while h < limit and (_is_colno_row(grid[h]) or (body_bold / body_cnt < 0.2 and
               all(c.bold for c in grid[h] if c is not None and c.text.strip()) and any(c is not None and c.text.strip() for c in grid[h]))):
            h = closure(h + 1)
    return min(h, n - 1)

NUM = re.compile(r'^[-+]?\d+(\.\d+)?%?$')

CID = re.compile(r"\(cid:\d+\)")

def _attach_check(td, pno):
    """把字符级核对结果挂到表格上"""
    info = _grid_from_cells.last
    td.src_chars = info["n"]; td._ys = info["ys"]
    for L in info["lost"]:
        td.issues.append({"type": "遗漏", "page": pno, "row": L["row"], "col": L["col"],
                          "msg": f"PDF 中的字符「{L['text']}」未写入任何单元格"})
    for i, r in enumerate(td.grid):
        for j, c in enumerate(r):
            if c and CID.search(c.text):
                td.issues.append({"type": "乱码", "page": pno, "row": i, "col": j,
                                  "msg": "PDF 字体缺少编码映射，文字无法还原，请人工核对"})

def extract_page_tables(page, pno):
    res = []
    ts = page.find_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines",
                           "snap_tolerance": 3, "join_tolerance": 3, "intersection_tolerance": 3})
    for t in ts:
        g = _grid_from_cells(page, t.cells, t.bbox)
        if not g: continue
        grid, xs = g
        if len(grid) < 2 and len(grid[0]) < 2: continue
        td = TableData(grid, _guess_header(grid), [pno], t.bbox, xs, method="lattice")
        _attach_check(td, pno); res.append(td)
    # 无框线表格：在框线表格以外的区域用文本对齐策略
    lat_boxes = [t.bbox for t in res]
    def outside(o):
        cx, cy = (o["x0"] + o["x1"]) / 2, (o["top"] + o["bottom"]) / 2
        return not any(b[0] - 2 <= cx <= b[2] + 2 and b[1] - 2 <= cy <= b[3] + 2 for b in lat_boxes)
    sub = page.filter(outside) if lat_boxes else page
    ts = sub.find_tables({"vertical_strategy": "text", "horizontal_strategy": "text",
                          "min_words_vertical": 3, "min_words_horizontal": 2})
    for t in ts:
        g = _grid_from_cells(sub, t.cells, t.bbox)
        if not g: continue
        grid, xs = g
        info = _grid_from_cells.last
        rkeep = [i for i, r in enumerate(grid) if any(c and c.text for c in r)]
        grid = [grid[i] for i in rkeep]
        if not grid: continue
        keep = [j for j in range(len(grid[0])) if any(r[j] and r[j].text for r in grid)]
        grid = [[r[j] for j in keep] for r in grid]
        for L in info["lost"]:
            L["row"] = rkeep.index(L["row"]) if L["row"] in rkeep else None
            L["col"] = keep.index(L["col"]) if L["col"] in keep else None
        if len(grid) >= 3 and len(keep) >= 2:
            # 以表格上方首行文字作为标题的情况：若首行只有一个非空单元格则视作标题
            td = TableData(grid, 1, [pno], t.bbox, [xs[j] for j in keep], method="stream")
            _attach_check(td, pno); res.append(td)
    # 表格边缘检测：紧贴表格左右两侧、处于表格行高范围内却不在任何表格中的字符 => 疑似溢出/错位
    for t in res:
        x0, y0, x1, y1 = t.bbox
        ys = getattr(t, "_ys", None) or [y0, y1]
        for ch in page.chars:
            if not ch["text"].strip(): continue
            cx, cy = (ch["x0"] + ch["x1"]) / 2, (ch["top"] + ch["bottom"]) / 2
            if not (y0 + 1 < cy < y1 - 1): continue
            if x0 - 1 <= cx <= x1 + 1: continue
            if any(o.bbox[0] - 1 <= cx <= o.bbox[2] + 1 and o.bbox[1] - 1 <= cy <= o.bbox[3] + 1 for o in res): continue
            if min(abs(cx - x0), abs(cx - x1)) > 25: continue
            row = next((k for k in range(len(ys) - 1) if ys[k] <= cy <= ys[k + 1]), None)
            col = 0 if cx < x0 else t.ncols - 1
            t.issues.append({"type": "遗漏", "page": pno, "row": row, "col": col,
                             "msg": f"表格边框外紧贴的字符「{ch['text']}」未纳入表格（疑似溢出单元格）"})
    # 表格上下方是否还有正文（排除页眉/页脚区域），用于跨页续表判断
    H = page.height
    for t in res:
        t.content_below = any(c["text"].strip() and c["top"] > t.bbox[3] + 2 and c["bottom"] < H * 0.92
                              and not any(o is not t and o.bbox[1] - 2 <= c["top"] <= o.bbox[3] + 2 for o in res) for c in page.chars)
        t.content_above = any(c["text"].strip() and c["bottom"] < t.bbox[1] - 2 and c["top"] > H * 0.08
                              and not any(o is not t and o.bbox[1] - 2 <= c["top"] <= o.bbox[3] + 2 for o in res) for c in page.chars)
    # 标题(表格上方最近一行文字)与表尾(表格下方紧邻的注释)
    words = page.extract_words(keep_blank_chars=True, use_text_flow=True)
    for t in res:
        above = [w for w in words if w["bottom"] <= t.bbox[1] + 3 and t.bbox[1] - w["bottom"] < 60 and not any(o is not t and o.bbox[1]-2 <= w["top"] <= o.bbox[3]+2 for o in res)]
        if above:
            lines = {}
            for w_ in above: lines.setdefault(round(w_["bottom"] / 3), []).append(w_)
            cand = []
            for k in sorted(lines, reverse=True):     # 由近到远
                txt = " ".join(w_["text"] for w_ in sorted(lines[k], key=lambda w_: w_["x0"])).strip()
                if txt: cand.append(txt)
            UNIT = re.compile(r"^(金额)?单位[:：]|^(编制|填报)单位[:：]|^(币种|单位)\s*[:：]|^[（(]?单位|^Unit", re.I)
            real = [c for c in cand if not UNIT.match(c)]
            t.title = (real or cand)[0]
        below = [w for w in words if w["top"] >= t.bbox[3] - 1 and w["top"] - t.bbox[3] < 30]
        t.footer = [w["text"] for w in sorted(below, key=lambda w: (w["top"], w["x0"]))]
    return res

def _rows_equal(a, b):
    return [c.text if c else None for c in a] == [c.text if c else None for c in b]

def merge_cross_page(tables, page_heights, page_texts=None):
    """跨页表格合并：上一页末尾表格与下一页首个表格列结构一致即视为同一表。
    同时记录判断依据，供置信度评估使用。"""
    out = []
    _cnt = lambda rows: sum(len(re.sub(r"\s", "", c.text)) for r in rows for c in r if c)
    for t in tables:
        if out:
            p = out[-1]
            consecutive = t.pages[0] == p.pages[-1] + 1
            ncol_eq = p.ncols == t.ncols
            dx = None
            if ncol_eq and p.col_x and t.col_x and len(p.col_x) == len(t.col_x):
                dx = max(abs(a - b) for a, b in zip(p.col_x, t.col_x))
            same_cols = ncol_eq and (dx is None or dx < 6)
            # 表格到页底，或其下方再无正文（如 Word 中“不允许跨页断行”导致整组移到下一页）
            hp = page_heights[p.pages[-1]]
            near_bottom = p.bbox[3] > hp * 0.70 or (p.bbox[3] > hp * 0.50 and not getattr(p, "content_below", True))
            near_top = t.bbox[1] < page_heights[t.pages[0]] * 0.30 or not getattr(t, "content_above", True)
            # 续页上方出现新标题 => 新表；但“（续）”或与上页相同的页眉文字不算
            prev_text = (page_texts or {}).get(p.pages[-1], "")
            new_title = bool(t.title and t.title != p.title and "续" not in t.title
                             and re.sub(r"\s", "", t.title) not in prev_text)
            if same_cols and consecutive and near_bottom and near_top and not new_title:
                g = t.grid
                h = p.header_rows; repeated = False
                if h and len(g) > h and all(_rows_equal(g[i], p.grid[i]) for i in range(h)):
                    g = g[h:]; repeated = True
                elif g and _rows_equal(g[0], p.grid[0]):
                    g = g[1:]; repeated = True
                # 跨页的纵向合并单元格（如“地区”分组跨页）：续页首行空白合并格并回上一页
                if g:
                    last = len(p.grid)
                    for j in range(min(p.ncols, len(g[0]))):
                        top = g[0][j]
                        if top is None or top.colspan < 1: continue
                        own = None
                        for r in range(last - 1, -1, -1):
                            for k in range(j, -1, -1):
                                c = p.grid[r][k]
                                if c is not None:
                                    if k + c.colspan > j and r + c.rowspan >= last: own = (r, k, c)
                                    break
                            if own or (p.grid[r][j] is not None): break
                        if not own: continue
                        r, k, c = own
                        if k != j or c.colspan != top.colspan or c.rowspan < 2 or r < p.header_rows: continue
                        if top.text.strip() and re.sub(r"\s", "", top.text) != re.sub(r"\s", "", c.text): continue
                        if not top.text.strip() and top.rowspan < 2: continue
                        if top.text.strip(): t.src_chars -= len(re.sub(r"\s", "", top.text))
                        c.rowspan += top.rowspan; g[0][j] = None
                        p.merge_notes.append({"kind": "span", "penalty": 0, "row": r,
                                              "msg": f"第{j+1}列的纵向合并单元格「{c.text[:10]}」跨页，已接续合并"})
                dropped = len(t.grid) - len(g)
                t.src_chars -= _cnt(t.grid[:dropped])
                t.issues = [x for x in t.issues if x["row"] is None or x["row"] >= dropped]
                off = len(p.grid) - dropped
                for it in t.issues:
                    it = dict(it)
                    if it["row"] is not None: it["row"] += off
                    p.issues.append(it)
                boundary = len(p.grid)
                if repeated and (dx is None or dx < 2):
                    p.merge_notes.append({"kind": "merged", "penalty": 0, "row": boundary,
                                          "msg": f"第{t.pages[0]}页续表已合并（表头重复、列位置一致，已去除重复表头）"})
                else:
                    why = []
                    if not repeated: why.append("续页没有重复表头")
                    if dx is not None and dx >= 2: why.append(f"列位置偏差 {dx:.1f}pt")
                    p.merge_notes.append({"kind": "merged_weak", "penalty": 16, "row": boundary,
                                          "msg": f"第{t.pages[0]}页按列结构判断为续表并已合并（{'，'.join(why)}），请确认第{boundary+1}行前后衔接正确"})
                p.src_chars += t.src_chars
                p.grid += g; p.pages += t.pages; p.bbox = t.bbox; p.footer = t.footer
                p.content_below = getattr(t, "content_below", True)
                continue
            # 未合并但“像续表”的情况
            if consecutive and (near_bottom or near_top):
                if ncol_eq and not same_cols:
                    t.merge_notes.append({"kind": "unmerged", "penalty": 15, "row": 0,
                        "msg": f"与上一页表格列数相同但列位置偏差 {dx:.1f}pt，未自动合并；如是同一张表请点「合并到上一表」"})
                elif ncol_eq and new_title:
                    t.merge_notes.append({"kind": "unmerged", "penalty": 5, "row": 0,
                        "msg": f"与上一页表格列结构相同，因有新标题「{t.title[:15]}」判断为新表；如是同一张表请点「合并到上一表」"})
                elif ncol_eq and near_bottom and not near_top:
                    t.merge_notes.append({"kind": "unmerged", "penalty": 10, "row": 0,
                        "msg": "与上一页表格列结构相同，但位置不在页底/页顶，未自动合并；如是同一张表请点「合并到上一表」"})
                elif not ncol_eq and abs(p.ncols - t.ncols) <= 2 and near_bottom and near_top:
                    t.merge_notes.append({"kind": "unmerged", "penalty": 12, "row": 0,
                        "msg": f"紧接上一页表格，疑似续表，但列数不同（{p.ncols} vs {t.ncols}），可能有列识别偏差"})
        out.append(t)
    return out


NUMLIKE = re.compile(r'^\(?[-+−]?[\d,]+(\.\d+)?\)?%?$')
CODE = re.compile(r'\d{6,}[\dXx]')   # 身份证/编码类
PLACEHOLDER = {"-", "—", "--", "/", "－", "*", "N/A", "n/a", "无", "—-"}

FOOT_KW = re.compile(r"^(合\s*计|总\s*计|小\s*计|累\s*计|注|说明|备注|附注|单位负责人|负责人|财务负责人|制表|审核|填报|编制|Total|Note)")

def footer_rows(t):
    """表尾行数：从底部向上，首个非空单元格以表尾关键词开头，或存在横跨半表以上的合并单元格"""
    k = 0
    for r in range(t.nrows - 1, t.header_rows, -1):
        cells = [c for c in t.grid[r] if c is not None and c.text.strip()]
        if not cells: k += 1; continue
        if FOOT_KW.match(cells[0].text.strip()) or any(c.colspan >= max(2, t.ncols / 2) for c in t.grid[r] if c is not None):
            k += 1
        else: break
    return min(k, 6)

def assess_table(t):
    """识别置信度评估：返回分数并写入 t.confidence / t.level / t.reasons"""
    reasons = []
    def add(p, msg, row=None, col=None): reasons.append({"penalty": p, "msg": msg, "row": row, "col": col})
    if t.method == "stream":
        add(20, "无框线表格：列边界由文字对齐推断，可能存在列划分偏差，请重点核对")
    for n in t.merge_notes:
        add(n["penalty"], n["msg"], n.get("row"))
    lost = sum(1 for i in t.issues if i["type"] in ("遗漏", "乱码"))
    if lost: add(min(40, 20 + lost * 5), f"有 {lost} 处字符遗漏/乱码（见校验问题）")
    if t.header_rows == 0: add(10, "未识别到表头，请在上方设置表头行数")
    elif t.header_rows >= 9: add(5, f"识别为 {t.header_rows} 行表头，请确认表头范围")
    if t.nrows < 3: add(10, "表格行数很少，可能是误识别（如排版框、文本框）")
    nf = footer_rows(t)
    data = t.grid[t.header_rows:t.nrows - nf]; base = t.header_rows
    if nf: add(0, f"末尾 {nf} 行识别为表尾（合计/注释/签字等），不参与数据检查", t.nrows - nf)
    cells = [c for r in data for c in r if c is not None]
    if cells:
        empty = sum(1 for c in cells if not c.text.strip()) / len(cells)
        if empty > 0.4: add(10, f"数据区空单元格占 {empty:.0%}，可能存在列错位或为稀疏表")
    counts = [sum(1 for c in r if c and c.text.strip()) for r in data]
    if len(counts) >= 5:
        med = sorted(counts)[len(counts) // 2]
        odd = [i for i, k in enumerate(counts) if 0 < k < med * 0.5]
        if odd and len(odd) <= max(1, len(counts) * 0.2):
            eg = "、".join(str(base + i + 1) for i in odd[:5])
            add(min(12, 3 * len(odd)), f"{len(odd)} 行内容明显少于其他行（第 {eg} 行），可能是小计/分组行，也可能是错位", base + odd[0])
    for j in range(t.ncols):
        vals = [(i, r[j].text.strip()) for i, r in enumerate(data) if r[j] and r[j].text.strip()]
        if len(vals) < 4: continue
        isnum = lambda x: bool(NUMLIKE.match(x.replace(" ", "")) or CODE.fullmatch(x))
        nums = [v for v in vals if isnum(v[1])]
        others = [v for v in vals if not isnum(v[1]) and v[1] not in PLACEHOLDER]
        if len(nums) >= len(vals) * 0.85 and others:
            add(min(12, 5 * len(others)), f"第 {j+1} 列以数字为主，但有 {len(others)} 个非数字值（如「{others[0][1][:12]}」），请确认没有错位",
                base + others[0][0], j)
        multi = [v for v in vals if re.fullmatch(r'[-+\d.,%()]+(\s+[-+\d.,%()]+)+', v[1])]
        if multi:
            add(12, f"第 {j+1} 列有 {len(multi)} 个单元格含多个数值（如「{multi[0][1][:16]}」），可能两列被合并成一列",
                base + multi[0][0], j)
    score = max(0, 100 - sum(r["penalty"] for r in reasons))
    t.confidence, t.reasons = score, reasons
    t.level = "高" if score >= 85 else ("中" if score >= 60 else "低")
    return score


class Cancelled(Exception):
    pass

def extract_pdf(path, pages=None, merge_pages=True, progress=None, cancel=None):
    """progress(已完成页, 总页数)；cancel() 返回 True 时中止"""
    tables, heights, texts = [], {}, {}
    with pdfplumber.open(path) as pdf:
        n = len(pdf.pages)
        if progress: progress(0, n)
        for i, page in enumerate(pdf.pages):
            if cancel and cancel(): raise Cancelled()
            if pages and (i + 1) not in pages:
                if progress: progress(i + 1, n)
                continue
            heights[i + 1] = page.height
            chars = page.chars
            texts[i + 1] = re.sub(r"\s", "", "".join(c["text"] for c in chars))
            if chars:  # 无文字层 => 扫描页，跳过
                tables += extract_page_tables(page, i + 1)
            close = getattr(page, "close", None)
            if close:
                try: close()
                except Exception: pass
            if progress: progress(i + 1, n)
    if merge_pages: tables = merge_cross_page(tables, heights, texts)
    for t in tables: assess_table(t)
    return tables


def table_stats(t):
    return sum(len(re.sub(r"\s", "", c.text)) for r in t.grid for c in r if c)


def fix_spans(t):
    """删行/删列后修正合并单元格"""
    nr, nc = t.nrows, t.ncols
    cov = [[False] * nc for _ in range(nr)]
    for i in range(nr):
        for j in range(nc):
            c = t.grid[i][j]
            if c is None: continue
            c.rowspan = max(1, min(c.rowspan, nr - i)); c.colspan = max(1, min(c.colspan, nc - j))
            for a in range(i, i + c.rowspan):
                for b in range(j, j + c.colspan):
                    if (a, b) != (i, j): cov[a][b] = True
    for i in range(nr):
        for j in range(nc):
            if t.grid[i][j] is None and not cov[i][j]: t.grid[i][j] = Cell("")

def delete_column(t, col):
    """删除一列，正确处理跨列合并单元格、列类型、问题定位"""
    import copy as _copy
    t.removed_chars += sum(len(re.sub(r"\s", "", r[col].text)) for r in t.grid if r[col] and r[col].colspan == 1)
    for row in t.grid:
        c = row[col]
        if c and c.colspan > 1 and col + 1 < len(row):
            n = _copy.copy(c); n.colspan -= 1; row[col + 1] = n
        for j in range(col):
            if row[j] and j + row[j].colspan > col: row[j].colspan -= 1
        del row[col]
    t.col_types = {(k - 1 if k > col else k): v for k, v in t.col_types.items() if k != col}
    t.issues = [dict(x, col=(x["col"] - 1 if x["col"] is not None and x["col"] > col else x["col"]))
                for x in t.issues if x["col"] != col]
    if t.col_x and len(t.col_x) > col: t.col_x = t.col_x[:col] + t.col_x[col + 1:]
    fix_spans(t)

def delete_row(t, r):
    import copy as _copy
    t.removed_chars += sum(len(re.sub(r"\s", "", c.text)) for c in t.grid[r] if c and c.rowspan == 1)
    for j, c in enumerate(t.grid[r]):
        if c and c.rowspan > 1 and r + 1 < t.nrows:
            n = _copy.copy(c); n.rowspan -= 1; t.grid[r + 1][j] = n
    for i in range(r):
        for c in t.grid[i]:
            if c and i + c.rowspan > r: c.rowspan -= 1
    del t.grid[r]
    if r < t.header_rows: t.header_rows -= 1
    t.issues = [dict(x, row=(x["row"] - 1 if x["row"] is not None and x["row"] > r else x["row"]))
                for x in t.issues if x["row"] != r]
    fix_spans(t)

def first_col_keys(t):
    """键值型小表（如封面信息表）的第一列标签"""
    return [re.sub(r"\s+", "", r[0].text) for r in t.grid if r and r[0] and r[0].text.strip()][:15]

def header_paths(t, header_rows=None):
    """每一列的多级表头路径，如 '2025年/收入(万元)'；用于按列名匹配模板"""
    h = t.header_rows if header_rows is None else header_rows
    owner = {}
    for i in range(min(h, t.nrows)):
        for j, c in enumerate(t.grid[i]):
            if c is None: continue
            for a in range(i, i + c.rowspan):
                for b in range(j, j + c.colspan): owner[(a, b)] = c
    paths = []
    for j in range(t.ncols):
        parts = []
        for i in range(min(h, t.nrows)):
            c = owner.get((i, j)); txt = re.sub(r"\s+", "", c.text) if c else ""
            if txt and (not parts or parts[-1] != txt): parts.append(txt)
        paths.append("/".join(parts))
    return paths
