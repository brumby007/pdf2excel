# -*- coding: utf-8 -*-
"""转换模板：保存并复用 表头行数 / 列类型 / 删除列 / 工作表名 / 忽略表格 / 全局选项
模板按“多级表头路径”匹配表格，列顺序变化、行数不同也能正确套用。"""
import json, os, re, time, datetime
from .engine import header_paths, delete_column, assess_table, first_col_keys

def template_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, "pdf2excel", "templates"); os.makedirs(d, exist_ok=True); return d

def _safe(name): return re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "模板"

def list_templates():
    out = []
    for f in sorted(os.listdir(template_dir())):
        if f.endswith(".json"):
            try: out.append(load_template(os.path.join(template_dir(), f)))
            except Exception: pass
    return out

def load_template(path):
    with open(path, encoding="utf-8") as fp: t = json.load(fp)
    t["_path"] = path; return t

def save_template(tpl, path=None):
    path = path or os.path.join(template_dir(), _safe(tpl["name"]) + ".json")
    data = {k: v for k, v in tpl.items() if not k.startswith("_")}
    with open(path, "w", encoding="utf-8") as fp: json.dump(data, fp, ensure_ascii=False, indent=2)
    return path

def delete_template(tpl):
    if tpl.get("_path") and os.path.exists(tpl["_path"]): os.remove(tpl["_path"])

def find_template(name_or_path):
    if os.path.isfile(name_or_path): return load_template(name_or_path)
    for t in list_templates():
        if t["name"] == name_or_path: return t
    raise FileNotFoundError(f"找不到模板：{name_or_path}")

def _sig(paths): return [p for p in paths if p]

def make_rule(t, skip=False):
    paths = header_paths(t)
    return {
        "headers": paths, "ncols": t.ncols, "header_rows": t.header_rows,
        "dropped": list(t.dropped_cols),
        "col_types": {(paths[j] or f"#{j+1}"): ty for j, ty in t.col_types.items() if ty != "auto" and j < len(paths)},
        "sheet_name": t.sheet_name or "", "skip": skip, "title": t.title,
        "keys": first_col_keys(t) if t.nrows <= 15 else [],
    }

def build_template(name, tables, options, skipped=None, note=""):
    """skipped: 被用户删除的表格（TableData 或规则 dict），保存为“忽略”规则"""
    sk = [make_rule(x, skip=True) if not isinstance(x, dict) else dict(x, skip=True) for x in (skipped or [])]
    rules = [make_rule(t) for t in tables] + sk
    # 同一表头结构只保留一条
    uniq, seen = [], set()
    for r in rules:
        k = (tuple(r["headers"]), r["skip"])
        if k not in seen: seen.add(k); uniq.append(r)
    return {"name": name, "version": 1, "note": note, "options": options, "rules": uniq,
            "created": datetime.datetime.now().strftime("%Y-%m-%d %H:%M")}

def _score(t, rule):
    """表头匹配度 0-1；原始列数 = 当前列数 + 模板中删掉的列数"""
    h = rule.get("header_rows", t.header_rows)
    if h > t.nrows: return 0.0
    mine = _sig(header_paths(t, h)); want = _sig(rule["headers"]) + [d for d in rule.get("dropped", []) if d]
    if not mine or not want: return 1.0 if (t.ncols == rule["ncols"] + len(rule.get("dropped", [])) and not mine and not want) else 0.0
    a, b = set(mine), set(want)
    jac = len(a & b) / len(a | b)
    if rule.get("keys") and t.nrows <= 15:   # 键值型小表：按第一列标签匹配
        k1, k2 = set(first_col_keys(t)), set(rule["keys"])
        if k1 and k2: jac = max(jac, len(k1 & k2) / len(k1 | k2))
    return jac

def match_rule(t, tpl, threshold=0.75):
    best, bs = None, 0.0
    for r in tpl.get("rules", []):
        sc = _score(t, r)
        if sc > bs: best, bs = r, sc
    return (best, bs) if bs >= threshold else (None, bs)

def template_fit(tables, tpl):
    """一个文件与模板的整体匹配度：能匹配上的表格比例"""
    if not tables: return 0.0
    return sum(1 for t in tables if match_rule(t, tpl)[0]) / len(tables)

def apply_template(tables, tpl, threshold=0.75):
    """就地套用模板，返回 (保留的表格, 日志)"""
    kept, log = [], []
    for i, t in enumerate(tables):
        rule, sc = match_rule(t, tpl, threshold)
        if not rule:
            log.append(f"表{i+1}：未匹配（最高匹配度 {sc:.0%}），按自动识别处理"); kept.append(t); continue
        if rule.get("skip"):
            log.append(f"表{i+1}：匹配到“忽略”规则，已跳过"); continue
        t.header_rows = min(rule.get("header_rows", t.header_rows), t.nrows)
        paths = header_paths(t)
        # 删除列（按表头名，从右往左删）
        for name in rule.get("dropped", []):
            if name and name in paths:
                j = len(paths) - 1 - paths[::-1].index(name)
                delete_column(t, j); paths.pop(j); t.dropped_cols.append(name)
        # 列类型（按表头名；无表头名的列用 #序号）
        t.col_types = {}
        for key, ty in rule.get("col_types", {}).items():
            if key.startswith("#") and key[1:].isdigit():
                j = int(key[1:]) - 1
                if j < t.ncols: t.col_types[j] = ty
            elif key in paths:
                for j, p in enumerate(paths):
                    if p == key: t.col_types[j] = ty
        if rule.get("sheet_name"): t.sheet_name = rule["sheet_name"]
        t.template = tpl["name"]
        missing = [k for k in rule.get("col_types", {}) if not k.startswith("#") and k not in paths]
        log.append(f"表{i+1}：已套用（匹配度 {sc:.0%}）" + (f"，模板中的列「{'、'.join(missing)}」本表没有" if missing else ""))
        assess_table(t)
        if sc < 1: t.reasons.append({"penalty": 0, "row": None, "col": None, "msg": f"模板「{tpl['name']}」部分匹配（{sc:.0%}），请确认列设置"})
        kept.append(t)
    return kept, log
