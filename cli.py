# -*- coding: utf-8 -*-
"""命令行批量转换
  python cli.py 输入(pdf或文件夹) [-o 输出文件夹] [--text] [--no-merge] [--template 名称或json路径 | --auto-template]
  python cli.py --list-templates
"""
import argparse, os, glob
from pdf2excel.engine import extract_pdf
from pdf2excel.excel_writer import write_tables
from pdf2excel import templates as TPL
ap = argparse.ArgumentParser(); ap.add_argument("inp", nargs="?"); ap.add_argument("-o", "--out", default=None)
ap.add_argument("--text", action="store_true"); ap.add_argument("--no-merge", action="store_true")
ap.add_argument("--template", default=None, help="模板名称或 .json 文件路径")
ap.add_argument("--auto-template", action="store_true", help="为每个文件自动匹配最合适的模板")
ap.add_argument("--list-templates", action="store_true")
a = ap.parse_args()
if a.list_templates:
    print("模板目录:", TPL.template_dir())
    for t in TPL.list_templates(): print(f"  {t['name']}  ({len(t['rules'])} 条规则)  {t.get('note','')}")
    raise SystemExit
if not a.inp: ap.error("请指定输入 PDF 或文件夹")
tpl = TPL.find_template(a.template) if a.template else None
opts = (tpl or {}).get("options", {})
mode = "text" if a.text else opts.get("mode", "smart"); merge = (not a.no_merge) and opts.get("merge_pages", True)
fs = glob.glob(os.path.join(a.inp, "**", "*.pdf"), recursive=True) if os.path.isdir(a.inp) else [a.inp]
all_tpl = TPL.list_templates() if a.auto_template else []
for f in fs:
    ts = extract_pdf(f, merge_pages=merge); used = tpl
    if a.auto_template and all_tpl:
        sc, best = max(((TPL.template_fit(ts, t), t) for t in all_tpl), key=lambda x: x[0])
        used = best if sc > 0 else None
    msg = ""
    if used:
        ts, log = TPL.apply_template(ts, used); msg = f"  📋{used['name']}"
    out = os.path.join(a.out or os.path.dirname(f), os.path.splitext(os.path.basename(f))[0] + ".xlsx")
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    p = write_tables(ts, out, mode=mode, one_sheet=(used or {}).get("options", {}).get("one_sheet", False))
    low = sum(1 for t in ts if t.level != "高")
    print(f"{f} -> {out}  ({len(ts)} 个表格){msg}  " + (f"⚠ {len(p)} 处需核对" if p else "✅ 校验通过") + (f"  🟡{low}表置信度偏低" if low else ""))
