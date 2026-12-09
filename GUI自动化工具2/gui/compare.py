# -*- coding: utf-8 -*-
"""结果比对标签页
====================
UI 功能：
  - 支持两种比对模式（单选切换）：
      * 文件夹比对：上传两个文件夹（基准 / 对照），对其中文件名一致的文件做内容比对
      * 文件比对：直接上传两个文件（基准 / 对照）做一对一比对，无需放进文件夹
  - 上传通过「浏览」按钮选择（按模式弹出文件夹/文件对话框），
    也支持把文件或文件夹直接拖到对应上传区
  - 内容比对（.xls/.xlsx 行级比对，其余类型做哈希比对），比对进度实时反馈，
    结果以表格呈现（一致 / 不一致 / 仅基准 / 仅对照 / 错误）
  - 全部比对完成后，输出一份总结报告（可导出为 txt 文件，也可直接查看）

设计：
  - 与 TaskCenter / SchedulerPanel 同构：ComparePanel(parent, controller)
  - 上传以「浏览」按钮作为最可靠入口；拖放使用 Qt 原生 MIME URL 数据，
    不依赖任何额外第三方扩展
  - 比对在后台线程执行，避免大文件夹卡死界面；线程回写 UI 统一走 ui_call
"""

import os
import threading

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import compare as cmp
from gui.shell_open import open_path
from gui.qt_compat import (
    BooleanVar,
    StringVar,
    get_existing_directory,
    get_open_file,
    get_save_file,
    show_error,
    show_info,
    show_warning,
    ui_call,
)


class ComparePanel(QWidget):
    """结果比对面板（挂在主窗口右侧标签容器的「结果比对」页）"""

    # 结果状态 -> (树标签, 配色名)
    TAGS = {
        "equal": ("一致", "c_equal"),
        "diff": ("不一致", "c_diff"),
        "only_a": ("仅基准", "c_only"),
        "only_b": ("仅对照", "c_only"),
        "error": ("错误", "c_diff"),
    }

    _TAG_COLORS = {
        "c_equal": "#008000",
        "c_diff": "#f44747",
        "c_only": "#FF8C00",
    }

    def __init__(self, parent, controller):
        super().__init__(parent)
        self.parent = parent
        self.controller = controller
        self.gui = controller.gui

        self.folder_a = StringVar(value="")
        self.folder_b = StringVar(value="")
        self.recursive = BooleanVar(value=False)
        self.ignore_order = BooleanVar(value=True)
        # 比对模式：folder=文件夹比对（原有） / file=单文件比对
        self.mode = StringVar(value="folder")

        self.data = None          # 最近一次比对结果结构
        self._running = False
        self._zones = {}          # side -> {"frame":..., "label":..., "edit":...}

        self.setAcceptDrops(True)
        self._build_ui()

    # ====================== UI 构建 ======================
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(5)

        # —— 顶部：两个上传区（并排）——
        top = QWidget(self)
        top_layout = QHBoxLayout(top)
        top_layout.setContentsMargins(0, 0, 0, 0)
        top_layout.setSpacing(6)
        self._build_drop_zone(top_layout, 0, "a")
        self._build_drop_zone(top_layout, 1, "b")
        root.addWidget(top)

        # —— 选项 + 操作按钮（两行布局）——
        # row 0: 选项（单选/复选框，独占整行宽度，再窄也不会被裁）
        # row 1: 状态(左, 伸缩) | 按钮(右, 固定)
        opts = QWidget(self)
        opts_layout = QHBoxLayout(opts)
        opts_layout.setContentsMargins(0, 0, 0, 0)
        opts_layout.setSpacing(8)

        self.folder_radio = QRadioButton("文件夹比对", opts)
        self.folder_radio.setChecked(self.mode.get() == "folder")
        self.folder_radio.toggled.connect(
            lambda checked: self._on_mode_radio(checked, "folder"))
        opts_layout.addWidget(self.folder_radio)

        self.file_radio = QRadioButton("文件比对", opts)
        self.file_radio.setChecked(self.mode.get() == "file")
        self.file_radio.toggled.connect(
            lambda checked: self._on_mode_radio(checked, "file"))
        opts_layout.addWidget(self.file_radio)

        self.recursive_btn = QCheckBox("递归子目录", opts)
        self.recursive_btn.setChecked(self.recursive.get())
        self.recursive_btn.toggled.connect(self.recursive.set)
        opts_layout.addWidget(self.recursive_btn)

        ignore_btn = QCheckBox("忽略行顺序（按内容比对）", opts)
        ignore_btn.setChecked(self.ignore_order.get())
        ignore_btn.toggled.connect(self.ignore_order.set)
        opts_layout.addWidget(ignore_btn)
        opts_layout.addStretch(1)
        root.addWidget(opts)

        bot = QWidget(self)
        bot_layout = QHBoxLayout(bot)
        bot_layout.setContentsMargins(0, 0, 0, 0)
        bot_layout.setSpacing(6)

        self.status_label = QLabel("就绪", bot)
        self.status_label.setObjectName("hintLabel")
        bot_layout.addWidget(self.status_label, 1)

        self.export_btn = QPushButton("导出报告", bot)
        self.export_btn.setFixedWidth(90)
        self.export_btn.setEnabled(False)
        self.export_btn.clicked.connect(self._on_export)
        bot_layout.addWidget(self.export_btn)

        self.compare_btn = QPushButton("开始比对", bot)
        self.compare_btn.setFixedWidth(90)
        self.compare_btn.clicked.connect(self._on_compare)
        bot_layout.addWidget(self.compare_btn)
        root.addWidget(bot)

        # —— 结果列表 ——
        result_box = QGroupBox("比对结果", self)
        result_layout = QVBoxLayout(result_box)
        result_layout.setContentsMargins(6, 6, 6, 6)
        result_layout.setSpacing(4)

        self.tree = QTableWidget(0, 6, result_box)
        self.tree.setHorizontalHeaderLabels(
            ["文件名", "类型", "基准(A)", "对照(B)", "比对结果", "摘要"])
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tree.setAlternatingRowColors(True)
        self.tree.verticalHeader().setVisible(False)

        header = self.tree.horizontalHeader()
        # 列对齐与固定宽度（窗口过窄时各列保持此宽度，自然产生横向溢出）
        aligns = (
            Qt.AlignmentFlag.AlignLeft,
            Qt.AlignmentFlag.AlignCenter,
            Qt.AlignmentFlag.AlignCenter,
            Qt.AlignmentFlag.AlignCenter,
            Qt.AlignmentFlag.AlignCenter,
            Qt.AlignmentFlag.AlignLeft,
        )
        self._cell_aligns = aligns
        for col in range(5):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        for col, width in enumerate((75, 50, 48, 48, 60, 200)):
            self.tree.setColumnWidth(col, width)
        result_layout.addWidget(self.tree, 1)
        root.addWidget(result_box, 1)

        # 双击查看单文件差异详情
        self.tree.itemDoubleClicked.connect(self._on_row_double)

        # —— 底部总结 ——
        sum_box = QGroupBox("总结", self)
        sum_layout = QVBoxLayout(sum_box)
        sum_layout.setContentsMargins(6, 6, 6, 6)
        self.summary_text = QPlainTextEdit(sum_box)
        self.summary_text.setReadOnly(True)
        self.summary_text.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        summary_font = QFont("Consolas", 9)
        summary_font.setStyleHint(QFont.StyleHint.Monospace)
        self.summary_text.setFont(summary_font)
        self.summary_text.setFixedHeight(110)
        sum_layout.addWidget(self.summary_text)
        root.addWidget(sum_box)

    # ====================== 上传区（文件夹 / 文件） ======================
    def _zone_title(self, side):
        """上传区标题随比对模式变化。"""
        is_file = self.mode.get() == "file"
        if is_file:
            head = "基准文件" if side == "a" else "对照文件"
        else:
            head = "基准文件夹" if side == "a" else "对照文件夹"
        return f"{head} ({'A' if side == 'a' else 'B'})"

    def _zone_hint(self):
        """拖入提示文案随比对模式变化。"""
        if self.mode.get() == "file":
            return "\U0001F4C4 把文件拖到这里"
        return "\U0001F4C1 把文件夹拖到这里"

    def _build_drop_zone(self, layout, col, side):
        """构建一个上传区（文件夹或文件）：浏览按钮 + 拖入区。"""
        outer = QGroupBox(self._zone_title(side), self)
        outer.setAcceptDrops(False)
        layout.addWidget(outer, 1)

        zone_layout = QVBoxLayout(outer)
        zone_layout.setContentsMargins(6, 6, 6, 6)
        zone_layout.setSpacing(4)

        # 路径显示 + 浏览按钮（先固定按钮宽度，路径框填充剩余空间）
        row1 = QWidget(outer)
        row1_layout = QHBoxLayout(row1)
        row1_layout.setContentsMargins(0, 0, 0, 0)
        row1_layout.setSpacing(4)
        var = self.folder_a if side == "a" else self.folder_b

        edit = QLineEdit(row1)
        edit.setReadOnly(True)
        edit.setAcceptDrops(False)
        edit.setText(var.get())
        var.changed.connect(edit.setText)
        row1_layout.addWidget(edit, 1)

        browse = QPushButton("浏览", row1)
        browse.setFixedWidth(70)
        browse.clicked.connect(lambda _checked=False, s=side: self._browse(s))
        row1_layout.addWidget(browse)
        zone_layout.addWidget(row1)

        # 拖入提示区
        hint = QLabel(self._zone_hint(), outer)
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint.setAcceptDrops(False)
        hint.setObjectName("hintLabel")
        zone_layout.addWidget(hint, 1)

        self._zones[side] = {"frame": outer, "label": hint, "edit": edit}

    def _on_mode_radio(self, checked, value):
        if checked:
            self.mode.set(value)
            self._on_mode_change()

    def _on_mode_change(self):
        """比对模式切换：同步更新上传区标题/拖入提示、递归复选框与已选路径。"""
        is_file = self.mode.get() == "file"
        self.recursive_btn.setEnabled(not is_file)
        for side in ("a", "b"):
            zone = self._zones.get(side)
            if zone:
                zone["frame"].setTitle(self._zone_title(side))
                zone["label"].setText(self._zone_hint())
            var = self.folder_a if side == "a" else self.folder_b
            p = var.get()
            if p and ((is_file and not os.path.isfile(p)) or
                      (not is_file and not os.path.isdir(p))):
                var.set("")

    # ---------- Qt 原生拖放 ----------
    @staticmethod
    def _event_pos(event):
        """兼容新版 position() 与旧式 pos()。"""
        if hasattr(event, "position"):
            return event.position().toPoint()
        return event.pos()

    def dragEnterEvent(self, event):
        mime = event.mimeData()
        urls = mime.urls() if mime is not None else []
        if any(url.isLocalFile() for url in urls):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        mime = event.mimeData()
        urls = mime.urls() if mime is not None else []
        if not urls:
            return
        url = urls[0]
        if not url.isLocalFile():
            return
        path = url.toLocalFile()
        if not path:
            return
        self._handle_drop(self._drop_side(self._event_pos(event)), path)
        event.acceptProposedAction()

    def _drop_side(self, pos):
        """根据拖放坐标定位上传区；不在任何上传区时优先选尚空的一侧。"""
        for side in ("a", "b"):
            frame = self._zones.get(side, {}).get("frame")
            if frame is not None and frame.rect().contains(frame.mapFrom(self, pos)):
                return side
        for side in ("a", "b"):
            var = self.folder_a if side == "a" else self.folder_b
            if not var.get().strip():
                return side
        return "a"

    def _handle_drop(self, side, path):
        name = "基准" if side == "a" else "对照"
        if self.mode.get() == "file":
            if os.path.isfile(path):
                self._set_folder(side, path)
                self.gui._log(f"[结果比对] 拖入{name}文件: {path}")
            else:
                show_info(self, "提示", "文件比对模式请拖入单个文件")
            return
        if os.path.isfile(path):
            path = os.path.dirname(path)
        if os.path.isdir(path):
            self._set_folder(side, path)
            self.gui._log(f"[结果比对] 拖入{name}文件夹: {path}")

    def _browse(self, side):
        """点击「浏览」按钮，按当前比对模式选择文件或文件夹。"""
        initial = (self.folder_a.get() if side == "a" else self.folder_b.get()) or os.path.expanduser("~")
        initial = initial if os.path.isdir(initial) else os.path.dirname(initial)
        if not initial:
            initial = os.path.expanduser("~")
        if self.mode.get() == "file":
            path = get_open_file(
                self, title="选择文件", directory=initial,
                file_filter="所有文件 (*.*)")
        else:
            path = get_existing_directory(
                self, title="选择文件夹", initialdir=initial)
        if path:
            self._set_folder(side, path)

    def _set_folder(self, side, path):
        if side == "a":
            self.folder_a.set(path)
        else:
            self.folder_b.set(path)

    # ====================== 开始比对 ======================
    def _on_compare(self):
        if self._running:
            show_warning(self, "提示", "正在比对，请稍候")
            return
        fa, fb = self.folder_a.get().strip(), self.folder_b.get().strip()
        is_file = self.mode.get() == "file"
        if not fa or (not os.path.isfile(fa) if is_file else not os.path.isdir(fa)):
            show_warning(self, "提示", f"请先选择/拖入基准{'文件' if is_file else '文件夹'} (A)")
            return
        if not fb or (not os.path.isfile(fb) if is_file else not os.path.isdir(fb)):
            show_warning(self, "提示", f"请先选择/拖入对照{'文件' if is_file else '文件夹'} (B)")
            return

        self.compare_btn.setEnabled(False)
        self.export_btn.setEnabled(False)
        self.tree.setRowCount(0)
        self._set_summary("比对中...")
        kind = "文件" if is_file else "文件夹"
        self.gui._log(f"[结果比对] 开始比对（{kind}模式）\n  基准: {fa}\n  对照: {fb}")

        self._running = True
        args = (fa, fb, is_file, self.recursive.get(), self.ignore_order.get())
        threading.Thread(target=self._worker, args=args, daemon=True).start()

    def _worker(self, pa, pb, is_file, recursive, ignore_order):
        def progress(done, total, name):
            ui_call(self.status_label.setText, f"比对中 {done}/{total}：{name}")
        try:
            if is_file:
                data = cmp.compare_single_files(
                    pa, pb, ignore_row_order=ignore_order, progress_cb=progress
                )
            else:
                data = cmp.compare_folders(
                    pa, pb, recursive=recursive, ignore_row_order=ignore_order,
                    progress_cb=progress
                )
        except Exception as e:
            ui_call(self._on_error, e)
            return
        ui_call(self._on_done, data)

    def _on_error(self, exc):
        self._running = False
        self.compare_btn.setEnabled(True)
        self.status_label.setText("比对出错")
        show_error(self, "比对出错", str(exc))
        self.gui.logger.error(f"[结果比对] 出错: {exc}")

    def _on_done(self, data):
        self.data = data
        self._running = False
        self.compare_btn.setEnabled(True)
        self.export_btn.setEnabled(True)
        self._populate(data)
        stat = cmp.summarize(data)
        self.gui._log(
            f"[结果比对] 完成：共 {stat['total']} 个文件 | 一致 {stat['equal']} | "
            f"不一致 {stat['different']} | 仅基准 {stat['only_a']} | 仅对照 {stat['only_b']} | 错误 {stat['error']}"
        )

    # ====================== 结果呈现 ======================
    def _populate(self, data):
        self.tree.setRowCount(0)
        for f in data["files"]:
            if not f["in_a"]:
                status, tag = "only_b", "c_only"
                result_text = "仅对照"
                summary = "基准文件夹中不存在"
                atxt, btxt = "\u2014", "\u2713"
            elif not f["in_b"]:
                status, tag = "only_a", "c_only"
                result_text = "仅基准"
                summary = "对照文件夹中不存在"
                atxt, btxt = "\u2713", "\u2014"
            else:
                r = f.get("result", {})
                if not r.get("ok", False):
                    status, tag = "error", "c_diff"
                    result_text = "错误"
                    summary = r.get("error", "")
                    atxt, btxt = "\u2713", "\u2713"
                elif r.get("all_equal"):
                    status, tag = "equal", "c_equal"
                    result_text = "一致"
                    summary = "内容完全相同"
                    atxt, btxt = "\u2713", "\u2713"
                else:
                    status, tag = "diff", "c_diff"
                    result_text = "不一致"
                    summary = self._file_summary(f["name"], r, data["ignore_row_order"])
                    atxt, btxt = "\u2713", "\u2713"

            ext = os.path.splitext(f["name"])[1].lower()
            typ = "Excel" if ext in cmp.EXCEL_EXTS else (ext[1:].upper() if ext else "文件")
            row = self.tree.rowCount()
            self.tree.insertRow(row)
            color = self._TAG_COLORS.get(tag)
            values = (f["name"], typ, atxt, btxt, result_text, summary)
            for col, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                item.setTextAlignment(self._cell_aligns[col] | Qt.AlignmentFlag.AlignVCenter)
                if color:
                    item.setForeground(QBrush(QColor(color)))
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, status)
                self.tree.setItem(row, col, item)

        # 总结
        stat = cmp.summarize(data)
        lines = [
            f"文件总数: {stat['total']}    "
            f"一致: {stat['equal']}    "
            f"不一致: {stat['different']}",
            f"仅基准(A): {stat['only_a']}    "
            f"仅对照(B): {stat['only_b']}    "
            f"错误: {stat['error']}",
        ]
        self._set_summary("\n".join(lines))
        self.status_label.setText("比对完成")

    def _file_summary(self, name, r, ignore_order):
        if r.get("type") != "excel":
            return f"大小 A={r.get('size_a')} / B={r.get('size_b')}，内容不同"
        if ignore_order:
            only_a = sum(len(s.get("removed", [])) for s in r.get("sheets", []))
            only_b = sum(len(s.get("added", [])) for s in r.get("sheets", []))
            s = f"新增{only_b}行 / 减少{only_a}行"
        else:
            s = f"{sum(len(s.get('cell_diffs', [])) for s in r.get('sheets', []))}处单元格差异"
        extra = []
        if r.get("only_a"):
            extra.append("缺工作表:" + "/".join(map(str, r["only_a"])))
        if r.get("only_b"):
            extra.append("多工作表:" + "/".join(map(str, r["only_b"])))
        if extra:
            s += "\uff1b" + "\uff0c".join(extra)
        return s

    def _set_summary(self, text):
        self.summary_text.setPlainText(text)

    # ====================== 单文件明细 ======================
    def _on_row_double(self, item=None):
        row = item.row() if item is not None else self.tree.currentRow()
        if row < 0 or self.data is None:
            return
        cell = self.tree.item(row, 0)
        if cell is None:
            return
        name = cell.text()
        f = next((x for x in self.data["files"] if x["name"] == name), None)
        if not f or not (f["in_a"] and f["in_b"]):
            return
        r = f.get("result", {})
        if not r.get("ok") or r.get("all_equal"):
            return
        self._show_detail(name, r)

    def _show_detail(self, name, r):
        dialog = QDialog(self)
        dialog.setWindowTitle(f"比对明细 - {name}")
        dialog.resize(760, 520)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(6, 6, 6, 6)

        text = QPlainTextEdit(dialog)
        text.setReadOnly(True)
        font = QFont("Consolas", 9)
        font.setStyleHint(QFont.StyleHint.Monospace)
        text.setFont(font)
        text.setPlainText(self._detail_text(name, r))
        layout.addWidget(text)

        close_btn = QPushButton("关闭", dialog)
        close_btn.clicked.connect(dialog.accept)
        layout.addWidget(close_btn, 0, Qt.AlignmentFlag.AlignCenter)
        dialog.exec()

    def _detail_text(self, name, r):
        L = [f"文件: {name}", ""]
        if r.get("type") == "excel":
            if r.get("only_a"):
                L.append(f"仅基准存在的工作表: {', '.join(map(str, r['only_a']))}")
            if r.get("only_b"):
                L.append(f"仅对照存在的工作表: {', '.join(map(str, r['only_b']))}")
            for s in r.get("sheets", []):
                if s.get("equal"):
                    continue
                L.append(f"\u25cf 工作表\u300c{s['name']}\u300d (基准 {s['rows_a']} 行 / 对照 {s['rows_b']} 行)")
                if s.get("mode") == "ignore_order":
                    removed, rtr = cmp._short_rows(s.get("removed", []))
                    added, atr = cmp._short_rows(s.get("added", []))
                    L.append(f"  减少的行 ({len(s.get('removed', []))}):")
                    for row in removed:
                        L.append("    - " + " | ".join(row))
                    if rtr:
                        L.append("    ...(已截断)")
                    L.append(f"  新增的行 ({len(s.get('added', []))}):")
                    for row in added:
                        L.append("    + " + " | ".join(row))
                    if atr:
                        L.append("    ...(已截断)")
                else:
                    diffs = s.get("cell_diffs", [])
                    shown, trunc = cmp._short_rows(diffs)
                    L.append(f"  单元格差异 ({len(diffs)}):")
                    for (rr, cc, va, vb) in shown:
                        if cc is None:
                            L.append(f"    行{rr + 1}: 基准={'无' if va is None else va} / 对照={'无' if vb is None else vb}")
                        else:
                            L.append(f"    行{rr + 1}列{cc + 1}: 基准={va!r} / 对照={vb!r}")
                    if trunc:
                        L.append("    ...(已截断)")
                L.append("")
        else:
            L.append(f"大小: 基准 {r.get('size_a')} / 对照 {r.get('size_b')}\uff1bMD5 不一致")
        return "\n".join(L)

    # ====================== 导出报告 ======================
    def _on_export(self):
        if self.data is None:
            show_info(self, "提示", "请先完成一次比对")
            return
        default = os.path.join(
            os.path.expanduser("~"), "Desktop",
            f"比对报告_{self.data['generated_at'].replace(':', '').replace(' ', '_')}.txt"
        )
        path = get_save_file(
            self, title="导出比对报告",
            directory=os.path.dirname(default), defaultname=os.path.basename(default),
            defaultextension=".txt",
            filetypes=[("文本文件", ["*.txt"]), ("All files", ["*.*"])],
        )
        if not path:
            return
        try:
            cmp.export_report(self.data, path)
            self.gui._log(f"[结果比对] 报告已导出: {path}")
            show_info(self, "成功", f"报告已导出:\n{path}")
            try:
                open_path(path)
            except Exception:
                pass
        except Exception as e:
            show_error(self, "导出失败", str(e))
