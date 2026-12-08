# -*- coding: utf-8 -*-
"""PDF 表格转 Excel —— 图形界面 (PySide6 / PyQt5，Windows / 银河麒麟 V10 通用)"""
import os, sys, copy
from pdf2excel.qt_compat import *  # noqa
from pdf2excel.qt_compat import qexec, resource, QT_API
from pdf2excel import __version__
from pdf2excel.engine import extract_pdf, Cell, assess_table, delete_row, delete_column, header_paths
from pdf2excel import templates as TPL
from pdf2excel.excel_writer import write_tables, verify_tables, effective_types, infer_col_types, COL_TYPES
import pdfplumber

class Worker(QThread):
    """后台识别：逐页报告进度，可中途停止"""
    done = Signal(str, object, str)
    prog = Signal(int, int, int, int)      # 文件序号, 文件总数, 已完成页, 总页数
    def __init__(self, files, merge):
        super().__init__(); self.files, self.merge, self._stop = files, merge, False
    def stop(self): self._stop = True
    def run(self):
        from pdf2excel.engine import Cancelled
        n = len(self.files)
        for i, f in enumerate(self.files):
            if self._stop: break
            self.prog.emit(i, n, 0, 0)
            try:
                ts = extract_pdf(f, merge_pages=self.merge,
                                 progress=lambda p, m, i=i: self.prog.emit(i, n, p, m),
                                 cancel=lambda: self._stop)
                self.done.emit(f, ts, "")
            except Cancelled:
                break
            except Exception as e:
                import traceback; self.done.emit(f, [], f"{type(e).__name__}: {e}\n{traceback.format_exc()[-800:]}")
        self.prog.emit(n, n, 0, 0)

class PagePreview(QLabel):
    """左侧 PDF 页面预览，红框标出识别到的表格区域"""
    def show_page(self, path, pno, boxes):
        try:
            with pdfplumber.open(path) as pdf:
                pg = pdf.pages[pno - 1]; im = pg.to_image(resolution=90).original.convert("RGB")
                sc = 90 / 72
        except Exception: self.setText("无法渲染页面"); return
        buf = im.tobytes()
        qi = QImage(buf, im.width, im.height, im.width * 3, QImage.Format_RGB888).copy()
        pm = QPixmap.fromImage(qi); p = QPainter(pm); p.setPen(QPen(QColor(230, 40, 40), 2))
        for b in boxes: p.drawRect(int(b[0]*sc), int(b[1]*sc), int((b[2]-b[0])*sc), int((b[3]-b[1])*sc))
        p.end(); self.setPixmap(pm)

class Main(QMainWindow):
    def __init__(self):
        super().__init__(); self.setWindowTitle(f"PDF 表格转 Excel  v{__version__}")
        ic = resource(os.path.join("assets", "icon.png"))
        if os.path.exists(ic): self.setWindowIcon(QIcon(ic)); self.resize(1400, 820)
        self.results = {}   # path -> [TableData]
        tb = QToolBar(); self.addToolBar(tb)
        for txt, fn in [("➕ 添加PDF", self.add_files), ("📁 添加文件夹", self.add_dir), ("🗑 清空", self.clear),
                        ("🔍 识别", self.recognize), ("⏹ 停止", self.stop_recognize), ("💾 导出当前", self.export_one), ("📦 批量导出", self.export_all)]:
            a = QAction(txt, self); a.triggered.connect(fn); tb.addAction(a)
        tb.addSeparator()
        self.cb_merge = QCheckBox("跨页表格自动合并"); self.cb_merge.setChecked(True); tb.addWidget(self.cb_merge)
        self.cb_mode = QComboBox(); self.cb_mode.addItems(["智能识别数字(推荐)", "全部保留为文本"]); tb.addWidget(self.cb_mode)
        self.cb_sheet = QComboBox(); self.cb_sheet.addItems(["每个表格一个工作表", "所有表格放一个工作表"]); tb.addWidget(self.cb_sheet)
        tb.addSeparator(); tb.addWidget(QLabel(" 模板: "))
        self.cb_tpl = QComboBox(); self.cb_tpl.setMinimumWidth(170); tb.addWidget(self.cb_tpl)
        for txt, fn in [("📋 保存为模板", self.save_tpl), ("⚙ 管理模板", self.manage_tpl)]:
            a_ = QAction(txt, self); a_.triggered.connect(fn); tb.addAction(a_)
        self.raw = {}       # path -> 识别原始结果（用于切换模板时重新套用）
        self.deleted = {}   # path -> 被用户删除的表格（保存模板时记为“忽略”）
        self.tpl_log = {}   # path -> 模板套用日志
        self.reload_tpl_combo(); self.cb_tpl.currentIndexChanged.connect(self.on_tpl_changed)

        self.files = QListWidget(); self.files.currentItemChanged.connect(self.on_file)
        self.tables = QListWidget(); self.tables.currentRowChanged.connect(self.on_table)
        left = QWidget(); lv = QVBoxLayout(left); lv.addWidget(QLabel("① PDF 文件")); lv.addWidget(self.files, 2)
        lv.addWidget(QLabel("② 识别出的表格")); lv.addWidget(self.tables, 1)
        self.preview = PagePreview(); sa = QScrollArea(); sa.setWidget(self.preview); sa.setWidgetResizable(True)
        right = QWidget(); rv = QVBoxLayout(right)
        bar = QHBoxLayout(); bar.addWidget(QLabel("③ 转换预览（可直接编辑单元格）  表头行数:"))
        self.sp_head = QSpinBox(); self.sp_head.setRange(0, 20); self.sp_head.valueChanged.connect(self.on_head); bar.addWidget(self.sp_head)
        for txt, fn in [("合并到上一表", self.merge_prev), ("拆分(从选中行)", self.split_here), ("删除选中行", self.del_rows),
                        ("删除选中列", self.del_cols), ("删除此表", self.del_table)]:
            b = QPushButton(txt); b.clicked.connect(fn); bar.addWidget(b)
        bar.addStretch(); rv.addLayout(bar)
        tip = QLabel("提示：右键列标题（或单元格）可把整列设为 文本 / 数字 / 日期；可多选列一起设置。")
        tip.setStyleSheet("color:#666"); rv.addWidget(tip)
        self.grid = QTableWidget(); self.grid.itemChanged.connect(self.on_edit)
        self.grid.setSelectionMode(QAbstractItemView.ExtendedSelection)
        hh = self.grid.horizontalHeader(); hh.setContextMenuPolicy(Qt.CustomContextMenu)
        hh.customContextMenuRequested.connect(self.col_menu)
        self.grid.setContextMenuPolicy(Qt.CustomContextMenu)
        self.grid.customContextMenuRequested.connect(lambda pos: self.col_menu(pos, from_cell=True))
        vs = QSplitter(Qt.Vertical); vs.addWidget(self.grid)
        iw = QWidget(); il = QVBoxLayout(iw); il.setContentsMargins(0, 0, 0, 0)
        self.lb_check = QLabel("④ 完整性校验"); il.addWidget(self.lb_check)
        self.issues = QListWidget(); self.issues.itemClicked.connect(self.goto_issue); il.addWidget(self.issues)
        vs.addWidget(iw); vs.setSizes([560, 140]); rv.addWidget(vs)
        sp = QSplitter(); sp.addWidget(left); sp.addWidget(sa); sp.addWidget(right); sp.setSizes([260, 480, 660])
        self.setCentralWidget(sp)
        self.prog = QProgressBar(); self.prog.setMinimumWidth(300); self.prog.setRange(0, 100); self.prog.setValue(0)
        self.prog.setTextVisible(True); self.prog.setFormat("就绪"); self.w = None; self._pending = False
        st = QStatusBar(); st.addPermanentWidget(self.prog); self.setStatusBar(st)
        self.setAcceptDrops(True); self._loading = False
        self.statusBar().showMessage("拖入 PDF 或点击“添加PDF”开始")

    def closeEvent(self, e):
        if self.w is not None and self.w.isRunning():
            self.w.stop(); self.w.wait(5000)
        e.accept()

    # ---------- 文件 ----------
    def dragEnterEvent(self, e): e.acceptProposedAction() if e.mimeData().hasUrls() else None
    def dropEvent(self, e):
        fs = []
        for u in e.mimeData().urls():
            p = u.toLocalFile()
            if os.path.isdir(p): fs += [os.path.join(p, f) for f in os.listdir(p) if f.lower().endswith(".pdf")]
            elif p.lower().endswith(".pdf"): fs.append(p)
        self._add(fs)
    def add_files(self): self._add(QFileDialog.getOpenFileNames(self, "选择PDF", "", "PDF (*.pdf)")[0])
    def add_dir(self):
        d = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if d: self._add([os.path.join(r, f) for r, _, fs in os.walk(d) for f in fs if f.lower().endswith(".pdf")])
    def _add(self, fs):
        have = {self.files.item(i).data(Qt.UserRole) for i in range(self.files.count())}
        for f in fs:
            if f in have: continue
            it = QListWidgetItem("⏸ 等待识别  " + os.path.basename(f)); it.setData(Qt.UserRole, f); self.files.addItem(it)
        if fs: self.recognize()
    def clear(self):
        self.stop_recognize(); self.files.clear(); self.tables.clear(); self.grid.clear(); self.results.clear(); self.raw.clear(); self.preview.clear()

    def recognize(self):
        if self.w is not None and self.w.isRunning():
            self._pending = True; return          # 正在识别：结束后自动继续处理新加入的文件
        todo = [self.files.item(i).data(Qt.UserRole) for i in range(self.files.count())
                if self.files.item(i).data(Qt.UserRole) not in self.results]
        if not todo: return
        self._todo = todo
        self.w = Worker(todo, self.cb_merge.isChecked())
        self.w.done.connect(self.on_done); self.w.prog.connect(self.on_prog); self.w.finished.connect(self.on_finished)
        self.prog.setValue(0); self.prog.setFormat("0%"); self.w.start()
    def stop_recognize(self):
        if self.w is not None and self.w.isRunning():
            self.w.stop(); self._pending = False; self.statusBar().showMessage("正在停止…（当前页处理完即停止）")
    def _item_of(self, f):
        for i in range(self.files.count()):
            if self.files.item(i).data(Qt.UserRole) == f: return self.files.item(i)
    def on_prog(self, i, n, p, m):
        """总进度 = (已完成文件 + 当前文件页进度) / 文件数"""
        if i >= n:
            return
        frac = (p / m) if m else 0.0
        pct = int(round((i + frac) / n * 100))
        self.prog.setValue(pct); self.prog.setFormat(f"{pct}%  （文件 {i+1}/{n}）")
        f = self._todo[i]; it = self._item_of(f)
        if it: it.setText(f"⏳ {int(frac*100)}%  {os.path.basename(f)}" + (f"  （第 {p}/{m} 页）" if m else "  （打开中…）"))
        self.statusBar().showMessage(f"正在识别 {i+1}/{n}：{os.path.basename(f)}  " + (f"第 {p}/{m} 页" if m else "正在打开…"))
    def on_finished(self):
        stopped = self.w is not None and self.w._stop
        for f in self._todo:
            if f not in self.results:
                it = self._item_of(f)
                if it: it.setText(("⏹ 已停止  " if stopped else "⏸ 等待识别  ") + os.path.basename(f))
        self.prog.setValue(100 if not stopped else self.prog.value())
        self.prog.setFormat("已停止" if stopped else "完成 100%")
        if not stopped: self.statusBar().showMessage(f"识别完成：{len(self.results)} 个文件")
        if self._pending:
            self._pending = False; self.recognize()
    def on_done(self, f, ts, err):
        try:
            self.raw[f] = copy.deepcopy(ts)
            self.results[f] = self._apply_tpl(f, ts)
        except Exception as e:
            import traceback; err = f"{type(e).__name__}: {e}\n{traceback.format_exc()[-800:]}"
            self.results[f] = ts or []
        if err: log_error(f"识别失败 {f}\n{err}")
        self._update_file_item(f, err)
        if self.files.currentItem() is None: self.files.setCurrentRow(0)
        elif self.cur_file() == f: self.on_file(self.files.currentItem(), None)
    def _update_file_item(self, f, err=""):
        ts = self.results.get(f) or []
        for i in range(self.files.count()):
            it = self.files.item(i)
            if it.data(Qt.UserRole) == f:
                k = len(verify_tables(ts)) if ts else 0
                low = sum(1 for t in ts if t.level != "高")
                it.setText(("❌ " if err else ("⚠ " if (k or not ts) else ("🟡 " if low else "✅ "))) + os.path.basename(f)
                           + (f"  [{len(ts)}表]" if ts else "") + (f" {k}处待核对" if k else "") + (f" {low}表置信度偏低" if low else ""))
                tn = {t.template for t in ts if t.template}
                if tn: it.setText(it.text() + "  📋" + "、".join(tn))
                it.setToolTip(err or ("未发现表格(或为扫描版PDF，本软件不处理扫描件)" if not ts else
                                      f + ("\n" + "\n".join(self.tpl_log.get(f, [])) if self.tpl_log.get(f) else "")))

    # ---------- 预览 ----------
    def cur_file(self): it = self.files.currentItem(); return it.data(Qt.UserRole) if it else None
    def cur_table(self):
        ts = self.results.get(self.cur_file()) or []; i = self.tables.currentRow()
        return ts[i] if 0 <= i < len(ts) else None
    def on_file(self, cur, _):
        self.tables.clear()
        for i, t in enumerate(self.results.get(self.cur_file()) or []):
            pg = f"P{t.pages[0]}" + (f"-{t.pages[-1]}" if len(t.pages) > 1 else "")
            self.tables.addItem(self._table_label(i, t))
        if self.tables.count(): self.tables.setCurrentRow(0)
        else: self.grid.clear(); self.grid.setRowCount(0); self.grid.setColumnCount(0)
    def on_table(self, _):
        t = self.cur_table()
        if not t: return
        self.preview.show_page(self.cur_file(), t.pages[0], [o.bbox for o in self.results[self.cur_file()] if o.pages[0] == t.pages[0]])
        self._loading = True; g = self.grid; g.clearSpans(); g.clear()
        g.setRowCount(t.nrows); g.setColumnCount(t.ncols)
        for i, row in enumerate(t.grid):
            for j, c in enumerate(row):
                if c is None: continue
                it = QTableWidgetItem(c.text)
                if i < t.header_rows: it.setBackground(QColor(221, 235, 247)); f = it.font(); f.setBold(True); it.setFont(f)
                g.setItem(i, j, it)
                if c.rowspan > 1 or c.colspan > 1: g.setSpan(i, j, c.rowspan, c.colspan)
        assess_table(t)
        self.issues.clear(); probs = verify_tables([t], self._opts()["mode"])
        for _, p in probs:
            col = QColor(255, 199, 206) if p["type"] in ("遗漏", "乱码") else QColor(255, 235, 156)
            cols = [p["col"]] if p["col"] is not None else range(t.ncols)
            if p["row"] is not None:
                for cj in cols:
                    it = g.item(p["row"], cj)
                    if it: it.setBackground(col)
            li = QListWidgetItem(f"[{p['type']}] 第{(p['row'] or 0)+1}行 {'' if p['col'] is None else '第'+str(p['col']+1)+'列'}  {p['msg']}")
            li.setData(Qt.UserRole, (p["row"], p["col"])); li.setForeground(QColor(180, 0, 0) if p["type"] in ("遗漏", "乱码") else QColor(150, 100, 0))
            self.issues.addItem(li)
        for rr in t.reasons:
            li = QListWidgetItem(("[提示] " if rr["penalty"] else "[信息] ")
                                 + (f"第{rr['row']+1}行 " if rr.get("row") is not None else "")
                                 + (f"第{rr['col']+1}列 " if rr.get("col") is not None else "")
                                 + rr["msg"] + (f"  (-{rr['penalty']})" if rr["penalty"] else ""))
            li.setData(Qt.UserRole, (rr.get("row"), rr.get("col")))
            li.setForeground(QColor(30, 90, 170) if rr["penalty"] else QColor(110, 110, 110)); self.issues.addItem(li)
            if rr["penalty"] and rr.get("row") is not None:
                for cj in ([rr["col"]] if rr.get("col") is not None else range(t.ncols)):
                    it = g.item(rr["row"], cj)
                    if it and it.background().style() == Qt.NoBrush:
                        it.setBackground(QColor(214, 230, 250))
        dot = {"高": "🟢", "中": "🟡", "低": "🔴"}[t.level]
        self.lb_check.setText(f"{dot} 识别置信度 {t.confidence}（{t.level}）    |    ④ 完整性校验：PDF 字符 {t.src_chars} / 表格字符 {sum(len(''.join(c.text.split())) for r in t.grid for c in r if c)}  —  "
                              + ("✅ 全部通过" if not probs else f"⚠ {len(probs)} 处需核对（点击定位）"))
        self._set_headers(t)
        g.resizeColumnsToContents(); g.resizeRowsToContents()
        self.sp_head.blockSignals(True); self.sp_head.setValue(t.header_rows); self.sp_head.blockSignals(False)
        self._loading = False
        self.statusBar().showMessage(f"第 {t.pages} 页 | {t.nrows} 行 × {t.ncols} 列 | 识别方式: {'框线' if t.method=='lattice' else '文本对齐'}")
    def _set_headers(self, t):
        eff, auto = effective_types(t), infer_col_types(t)
        labels = []
        for j in range(t.ncols):
            letter = "".join(chr(65 + k) for k in self._letters(j))
            user = (t.col_types or {}).get(j, "auto")
            if user != "auto": labels.append(f"{letter}\n[{COL_TYPES[user]}]")
            elif j in auto: labels.append(f"{letter}\n[{COL_TYPES[auto[j]]}·自动]")
            else: labels.append(f"{letter}\n[自动]")
        self.grid.setHorizontalHeaderLabels(labels)
        for j in range(t.ncols):
            hi = self.grid.horizontalHeaderItem(j)
            if (t.col_types or {}).get(j, "auto") != "auto": hi.setForeground(QColor(0, 90, 200))
    @staticmethod
    def _letters(j):
        out = []
        j += 1
        while j: j, r = divmod(j - 1, 26); out.insert(0, r)
        return out
    def col_menu(self, pos, from_cell=False):
        t = self.cur_table()
        if not t: return
        if from_cell:
            cols = sorted({i.column() for i in self.grid.selectedIndexes()})
            glob = self.grid.viewport().mapToGlobal(pos)
        else:
            c = self.grid.horizontalHeader().logicalIndexAt(pos)
            sel = sorted({i.column() for i in self.grid.selectedIndexes()})
            cols = sel if c in sel else [c]
            glob = self.grid.horizontalHeader().mapToGlobal(pos)
        cols = [c for c in cols if c >= 0]
        if not cols: return
        m = QMenu(self); m.addSection(f"设置第 {', '.join(str(c+1) for c in cols)} 列类型")
        cur = {(t.col_types or {}).get(c, "auto") for c in cols}
        for key, name in [("auto", "自动识别"), ("text", "文本（原样保留，如编号/身份证/代码）"),
                          ("number", "数字（强制转换，去掉前导0）"), ("date", "日期（2026-11-22 / 2026年11月22日 等）")]:
            act = m.addAction(name); act.setCheckable(True); act.setChecked(cur == {key})
            act.triggered.connect(lambda _=False, k=key: self.set_col_type(cols, k))
        m.addSeparator()
        ap = m.addAction("应用到本文件所有同列数的表格")
        ap.triggered.connect(lambda: self.apply_types_all(t))
        qexec(m, glob)
    def set_col_type(self, cols, key):
        t = self.cur_table()
        for c in cols:
            if key == "auto": t.col_types.pop(c, None)
            else: t.col_types[c] = key
        self.on_table(0); self._refresh_marks()
    def apply_types_all(self, t):
        for o in self.results.get(self.cur_file()) or []:
            if o is not t and o.ncols == t.ncols: o.col_types = dict(t.col_types)
        self._refresh_marks(); self.statusBar().showMessage("已把列类型应用到同列数的表格")
    def _table_label(self, i, t):
        assess_table(t)
        k = len(verify_tables([t], self._opts()["mode"]))
        pg = f"P{t.pages[0]}" + (f"-{t.pages[-1]}" if len(t.pages) > 1 else "")
        dot = {"高": "🟢", "中": "🟡", "低": "🔴"}[t.level]
        it = QListWidgetItem(f"{dot}{'⚠' if k else ''}{'📋' if t.template else ''} 表{i+1} {pg}  {t.nrows}×{t.ncols}  {t.confidence}分  {t.sheet_name or t.title[:16]}")
        it.setToolTip("\n".join(r["msg"] for r in t.reasons if r["penalty"]) or "识别结构可信")
        return it
    def _refresh_marks(self):
        ts = self.results.get(self.cur_file()) or []
        for i, t in enumerate(ts):
            old = self.tables.item(i)
            if old:
                n = self._table_label(i, t); old.setText(n.text()); old.setToolTip(n.toolTip())
    def goto_issue(self, li):
        r, c = li.data(Qt.UserRole)
        if r is not None: self.grid.setCurrentCell(r, c or 0); self.grid.scrollToItem(self.grid.item(r, c or 0))
    def on_edit(self, it):
        t = self.cur_table()
        if self._loading or not t: return
        c = t.grid[it.row()][it.column()]
        if c is not None: c.text = it.text()
        self._refresh_marks()
    def on_head(self, v):
        t = self.cur_table()
        if t: t.header_rows = v; self.on_table(0)

    # ---------- 调整 ----------
    def _sel_rows(self): return sorted({i.row() for i in self.grid.selectedIndexes()}, reverse=True)
    def _fix_spans(self, t):
        from pdf2excel.engine import fix_spans; fix_spans(t)
    def del_rows(self):
        t = self.cur_table()
        if not t: return
        for r in self._sel_rows(): delete_row(t, r)
        self.on_table(0); self._refresh_marks()
    def del_cols(self):
        t = self.cur_table()
        if not t: return
        paths = header_paths(t)
        for col in sorted({i.column() for i in self.grid.selectedIndexes()}, reverse=True):
            if paths[col]: t.dropped_cols.append(paths[col])
            delete_column(t, col); paths.pop(col)
        self.on_table(0); self._refresh_marks()
    def merge_prev(self):
        ts = self.results.get(self.cur_file()); i = self.tables.currentRow()
        if not ts or i <= 0: return
        a, b = ts[i - 1], ts[i]
        if a.ncols != b.ncols:
            QMessageBox.warning(self, "无法合并", f"列数不同({a.ncols} vs {b.ncols})"); return
        a.grid += b.grid[b.header_rows:] if b.header_rows and b.values()[:b.header_rows] == a.values()[:b.header_rows] else b.grid
        a.merge_notes.append({"kind": "manual", "penalty": 0, "row": None, "msg": f"已手动合并第{b.pages[0]}页的表格"})
        a.pages += b.pages; del ts[i]; self.on_file(None, None); self.tables.setCurrentRow(i - 1)
    def split_here(self):
        ts = self.results.get(self.cur_file()); t = self.cur_table(); rows = self._sel_rows()
        if not t or not rows: return
        r = min(rows)
        if r <= t.header_rows: return
        n = copy.deepcopy(t); n.grid = copy.deepcopy(t.grid[:t.header_rows]) + t.grid[r:]; t.grid = t.grid[:r]
        n.merge_notes = []; t.merge_notes = [m for m in t.merge_notes if m.get("row") is None or m["row"] < r]
        n.issues = []; t.issues = [x for x in t.issues if x["row"] is None or x["row"] < r]
        self._fix_spans(t); i = ts.index(t); ts.insert(i + 1, n); self.on_file(None, None); self.tables.setCurrentRow(i + 1)
    def del_table(self):
        ts = self.results.get(self.cur_file()); i = self.tables.currentRow()
        if ts and 0 <= i < len(ts):
            self.deleted.setdefault(self.cur_file(), []).append(ts[i]); del ts[i]; self.on_file(None, None)

    # ---------- 模板 ----------
    def reload_tpl_combo(self, select=None):
        cur = select or self.cb_tpl.currentText()
        self.cb_tpl.blockSignals(True); self.cb_tpl.clear()
        self.cb_tpl.addItems(["不使用模板", "自动匹配模板"] + [t["name"] for t in TPL.list_templates()])
        k = self.cb_tpl.findText(cur); self.cb_tpl.setCurrentIndex(k if k >= 0 else 1)
        self.cb_tpl.blockSignals(False)
    def _apply_tpl(self, f, ts):
        """按当前模板选择处理识别结果"""
        sel = self.cb_tpl.currentText(); self.tpl_log[f] = []
        if sel == "不使用模板" or not ts: return ts
        tpls = TPL.list_templates()
        if sel == "自动匹配模板":
            cand = [(TPL.template_fit(ts, t), t) for t in tpls]
            cand = [c for c in cand if c[0] > 0]
            if not cand: return ts
            tpl = max(cand, key=lambda c: c[0])[1]
        else:
            tpl = next((t for t in tpls if t["name"] == sel), None)
            if not tpl: return ts
        kept, log = TPL.apply_template(ts, tpl)
        self.tpl_log[f] = [f"模板「{tpl['name']}」:"] + log
        return kept
    def on_tpl_changed(self, _):
        sel = self.cb_tpl.currentText()
        tpl = next((t for t in TPL.list_templates() if t["name"] == sel), None)
        if tpl:   # 同步模板中的全局选项
            o = tpl.get("options", {})
            self.cb_mode.setCurrentIndex(0 if o.get("mode", "smart") == "smart" else 1)
            self.cb_sheet.setCurrentIndex(1 if o.get("one_sheet") else 0)
            if o.get("merge_pages", True) != self.cb_merge.isChecked():
                self.cb_merge.setChecked(o.get("merge_pages", True))
                self.results.clear(); self.raw.clear(); self.recognize(); return
        if self.raw and QMessageBox.question(self, "重新套用", "按新的模板设置重新处理已识别的文件？\n（你在预览中的手动修改将被覆盖）") != QMessageBox.Yes:
            return
        for f, ts in self.raw.items():
            self.results[f] = self._apply_tpl(f, copy.deepcopy(ts)); self.deleted.pop(f, None); self._update_file_item(f)
        self.on_file(self.files.currentItem(), None)
    def save_tpl(self):
        f = self.cur_file(); ts = self.results.get(f)
        if not ts:
            QMessageBox.information(self, "保存模板", "请先识别一个 PDF，并在预览中调整好表头行数、列类型、删除不需要的列/表格。"); return
        dlg = QDialog(self); dlg.setWindowTitle("保存为转换模板"); v = QVBoxLayout(dlg)
        v.addWidget(QLabel("模板名称："))
        exist = [t["name"] for t in TPL.list_templates()]
        name = QComboBox(); name.setEditable(True); name.addItems(exist)
        name.setEditText(ts[0].template or os.path.splitext(os.path.basename(f))[0]); v.addWidget(name)
        v.addWidget(QLabel("说明（可选）：")); note = QLineEdit(); v.addWidget(note)
        cb_skip = QCheckBox(f"把已删除的 {len(self.deleted.get(f, []))} 个表格记为“忽略”（以后自动跳过）")
        cb_skip.setChecked(True); v.addWidget(cb_skip)
        info = QTextEdit(); info.setReadOnly(True); info.setMaximumHeight(170)
        lines = ["将保存以下设置："]
        for i, t in enumerate(ts):
            ps = header_paths(t)
            ct = "、".join(f"{ps[j] or '#'+str(j+1)}→{ {'text':'文本','number':'数字','date':'日期'}[y]}" for j, y in t.col_types.items() if y != "auto" and j < len(ps))
            lines.append(f"· 表{i+1}：表头{t.header_rows}行" + (f"；列类型 {ct}" if ct else "") +
                         (f"；删除列 {'、'.join(t.dropped_cols)}" if t.dropped_cols else "") + (f"；工作表名 {t.sheet_name}" if t.sheet_name else ""))
        o = self._opts(); lines.append(f"· 全局：{'智能识别数字' if o['mode']=='smart' else '全部文本'}，{'一个工作表' if o['one_sheet'] else '每表一个工作表'}，跨页合并{'开' if self.cb_merge.isChecked() else '关'}")
        info.setPlainText("\n".join(lines)); v.addWidget(info)
        bb = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel); v.addWidget(bb)
        bb.accepted.connect(dlg.accept); bb.rejected.connect(dlg.reject)
        if qexec(dlg) != QDialog.Accepted: return
        nm = name.currentText().strip()
        if not nm: return
        opts = dict(o, merge_pages=self.cb_merge.isChecked())
        new = TPL.build_template(nm, ts, opts, self.deleted.get(f, []) if cb_skip.isChecked() else [], note.text())
        if nm in exist:
            old = next(t for t in TPL.list_templates() if t["name"] == nm)
            r = QMessageBox.question(self, "模板已存在", f"模板「{nm}」已存在。\n是：追加本文件的表格规则（适合一个模板覆盖多种表）\n否：覆盖原模板",
                                     QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
            if r == QMessageBox.Cancel: return
            if r == QMessageBox.Yes:
                keys = {(tuple(x["headers"]), x["skip"]) for x in new["rules"]}
                new["rules"] += [x for x in old["rules"] if (tuple(x["headers"]), x["skip"]) not in keys]
                new["created"] = old.get("created", new["created"])
            TPL.delete_template(old)
        TPL.save_template(new); self.reload_tpl_combo()
        for t in ts: t.template = nm
        self._refresh_marks(); self._update_file_item(f)
        self.statusBar().showMessage(f"已保存模板「{nm}」（{len(new['rules'])} 条规则）。以后选择“自动匹配模板”即可自动套用。")
    def manage_tpl(self):
        dlg = QDialog(self); dlg.setWindowTitle("管理转换模板"); dlg.resize(620, 400); h = QHBoxLayout(dlg)
        lst = QListWidget(); h.addWidget(lst, 1); detail = QTextEdit(); detail.setReadOnly(True); h.addWidget(detail, 2)
        btns = QVBoxLayout(); h.addLayout(btns)
        def refresh():
            lst.clear()
            for t in TPL.list_templates():
                it = QListWidgetItem(t["name"]); it.setData(Qt.UserRole, t); lst.addItem(it)
        def show(it):
            if not it: detail.clear(); return
            t = it.data(Qt.UserRole); L = [f"名称：{t['name']}", f"创建：{t.get('created','')}", f"说明：{t.get('note','')}", ""]
            for i, r in enumerate(t["rules"]):
                L.append(f"规则{i+1}{'（忽略此表）' if r.get('skip') else ''}：{r.get('title') or ''}")
                L.append(f"   表头：{' | '.join(x for x in r['headers'] if x)[:120]}")
                if not r.get("skip"):
                    L.append(f"   表头行数 {r.get('header_rows')}；列类型 {r.get('col_types') or '自动'}；删除列 {r.get('dropped') or '无'}"
                             + (f"；工作表名 {r['sheet_name']}" if r.get("sheet_name") else ""))
            detail.setPlainText("\n".join(L))
        lst.currentItemChanged.connect(lambda c, _: show(c))
        def cur(): it = lst.currentItem(); return it.data(Qt.UserRole) if it else None
        def rename():
            t = cur()
            if not t: return
            n, ok = QInputDialog.getText(dlg, "重命名", "新名称：", text=t["name"])
            if ok and n.strip(): TPL.delete_template(t); t["name"] = n.strip(); TPL.save_template(t); refresh()
        def remove():
            t = cur()
            if t and QMessageBox.question(dlg, "删除", f"删除模板「{t['name']}」？") == QMessageBox.Yes: TPL.delete_template(t); refresh()
        def imp():
            for p in QFileDialog.getOpenFileNames(dlg, "导入模板", "", "模板 (*.json)")[0]:
                try: t = TPL.load_template(p); t.pop("_path", None); TPL.save_template(t)
                except Exception as e: QMessageBox.warning(dlg, "导入失败", f"{p}\n{e}")
            refresh()
        def exp():
            t = cur()
            if not t: return
            p = QFileDialog.getSaveFileName(dlg, "导出模板", t["name"] + ".json", "模板 (*.json)")[0]
            if p: TPL.save_template(t, p)
        for txt, fn in [("重命名", rename), ("删除", remove), ("导入…", imp), ("导出…", exp),
                        ("打开模板文件夹", lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(TPL.template_dir())))]:
            b = QPushButton(txt); b.clicked.connect(fn); btns.addWidget(b)
        btns.addStretch(); refresh(); qexec(dlg); self.reload_tpl_combo()

    # ---------- 导出 ----------
    def _opts(self): return dict(mode="smart" if self.cb_mode.currentIndex() == 0 else "text", one_sheet=self.cb_sheet.currentIndex() == 1)
    def export_one(self):
        f = self.cur_file()
        if not f or not self.results.get(f): return
        out = QFileDialog.getSaveFileName(self, "保存Excel", os.path.splitext(f)[0] + ".xlsx", "Excel (*.xlsx)")[0]
        if out:
            p = write_tables(self.results[f], out, **self._opts())
            self.statusBar().showMessage(f"已导出: {out}" + (f"  ⚠ {len(p)} 处需核对，见“校验报告”工作表" if p else "  ✅ 校验通过"))
    def export_all(self):
        d = QFileDialog.getExistingDirectory(self, "选择导出文件夹")
        if not d: return
        n, warn = 0, []
        for f, ts in self.results.items():
            if ts:
                p = write_tables(ts, os.path.join(d, os.path.splitext(os.path.basename(f))[0] + ".xlsx"), **self._opts()); n += 1
                if p: warn.append(f"{os.path.basename(f)}：{len(p)} 处")
        msg = f"已导出 {n} 个文件到\n{d}"
        if warn: msg += "\n\n以下文件有需核对项（已在 Excel 中标红/标黄，并生成“校验报告”）：\n" + "\n".join(warn)
        else: msg += "\n\n✅ 全部通过完整性校验"
        QMessageBox.information(self, "完成", msg)

def log_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, "pdf2excel", "logs"); os.makedirs(d, exist_ok=True); return d

def log_error(msg):
    import datetime
    try:
        with open(os.path.join(log_dir(), "error.log"), "a", encoding="utf-8") as fp:
            fp.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")
    except Exception: pass

def _excepthook(tp, val, tb):
    import traceback
    msg = "".join(traceback.format_exception(tp, val, tb)); log_error(msg)
    try: QMessageBox.critical(None, "程序出错", f"{val}\n\n详细信息已记录到：\n{os.path.join(log_dir(), 'error.log')}")
    except Exception: pass

def main():
    sys.excepthook = _excepthook
    app = QApplication(sys.argv); app.setStyle("Fusion")
    app.setApplicationName("pdf2excel"); app.setApplicationVersion(__version__)
    w = Main(); w.show(); sys.exit(qexec(app))
if __name__ == "__main__": main()
