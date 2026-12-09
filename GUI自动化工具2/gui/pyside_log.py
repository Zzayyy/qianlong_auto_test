# -*- coding: utf-8 -*-
"""PySide6 版「运行日志」面板。

可独立运行预览，也可作为 QWidget 嵌入 PySide6 主窗口。日志区采用深石墨
终端风格，时间戳、级别与正文分层着色；业务日志内容保持不变。

功能对齐 gui/widgets.py::ColoredLogText + main_window.py 的运行日志标签页：
  - 时间戳 + 成功/错误/警告/信息/分隔/高亮/状态失败分级配色
  - 5000 行上限
  - 关键字搜索（大小写不敏感）、↑/↓ 定位、全部/当前匹配高亮、匹配计数
  - 跟随滚动开关；搜索时自动暂停跟随，清空搜索时按需恢复
  - 清空日志

独立预览：
    python GUI自动化工具2/gui/pyside_log.py
"""
from __future__ import annotations

import sys
from datetime import datetime

from PySide6.QtCore import Qt, Signal, Slot
from PySide6.QtGui import (
    QAction,
    QColor,
    QFont,
    QKeySequence,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from gui.icons import icon
from gui.theme import PALETTE

MAX_LINES = 5000
DEFAULT_COLOR = PALETTE["log_text"]
LOG_COLORS = {
    "success": "#5fd3a0",
    "error": "#ff7b72",
    "warning": "#e3b341",
    "info": "#79b8ff",
    "separator": "#7d8590",
    "highlight": "#d7ba7d",
    "status_fail": "#e3b341",
}
LEVEL_LABELS = {
    "success": "成功",
    "error": "错误",
    "warning": "警告",
    "info": "信息",
    "status_fail": "状态",
    "highlight": "数据",
}
SEARCH_ALL_COLOR = "#fff3bf"
SEARCH_CURRENT_COLOR = "#ffd43b"


def log_color_tag(message: str) -> str | None:
    """按日志内容返回颜色标签，规则与 Tk 版 ColoredLogText._get_tag 一致。"""
    msg_lower = message.lower()
    msg_stripped = message.strip()

    # 交易系统设置的状态“执行失败”是状态标签而非运行异常，使用中性金色。
    if "执行失败" in message:
        return "status_fail"

    if any(kw in msg_lower for kw in [
        "成功", "完成", "success", "[ok]", "已找到", "已切换", "已点击",
        "已设置", "已选择", "主动打开",
    ]):
        return "success"
    if any(kw in msg_lower for kw in [
        "错误", "失败", "error", "异常", "exception", "未找到", "找不到", "超时",
    ]):
        return "error"
    if any(kw in msg_lower for kw in [
        "警告", "warn", "提示", "注意", "[停止]", "请", "倒计时", "秒后",
    ]):
        return "warning"
    if any(kw in msg_lower for kw in [
        "开始执行", "切换分类", "导出格式", "自动打开", "路径", "excel文件",
        "委托数量", "目标:", "窗口", "输出路径", "脚本路径", "txt路径", "xls路径",
    ]):
        return "info"
    if msg_stripped.startswith("=") or msg_stripped.startswith("-") * 10:
        return "separator"
    if any(kw in msg_lower for kw in ["[预览]", "字段", "共", "行"]):
        return "highlight"
    return None


class ColoredLogEdit(QPlainTextEdit):
    """只读彩色日志文本区，替换 Tk 的 ColoredLogText。"""

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setReadOnly(True)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._show_context_menu)
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        # 不启用 centerOnScroll：它会把滚动条变成按行数跳转，自动跟随时
        # 会直接滚到末尾空行；用 scroll_to_bottom() 按像素滚动更稳定。
        self.document().setMaximumBlockCount(MAX_LINES)

        self._auto_scroll = True
        self._search_pattern = ""
        self._search_matches: list[tuple[int, int]] = []
        self._search_idx = -1
        self._search_stale = False

    def _show_context_menu(self, pos) -> None:
        """中文右键菜单，替代系统默认的英文菜单。"""
        menu = QMenu(self)
        menu.setObjectName("logContextMenu")
        copy_action = QAction(icon("copy", size=14), "复制", menu)
        copy_action.setShortcut(QKeySequence("Ctrl+C"))
        copy_action.setEnabled(self.textCursor().hasSelection())
        copy_action.triggered.connect(self.copy)
        select_action = QAction(icon("tasks", size=14), "全选", menu)
        select_action.setShortcut(QKeySequence("Ctrl+A"))
        select_action.triggered.connect(self.selectAll)
        menu.addAction(copy_action)
        menu.addAction(select_action)
        menu.exec(self.viewport().mapToGlobal(pos))

    # ---------- 日志追加 / 滚动 ----------
    def append_line(self, message: str) -> None:
        """追加一行日志（须在 UI 线程调用；LogPanel.append 会自动切回 UI 线程）。"""
        message = str(message)
        if self.document().blockCount() >= MAX_LINES:
            self._search_stale = True

        tag = log_color_tag(message)
        cursor = self.textCursor()
        cursor.movePosition(QTextCursor.End)
        # 在下一条日志前补换行，避免末尾空块把自动滚动带到空白行。
        if self.document().characterCount() > 1:
            cursor.insertText("\n")

        time_fmt = QTextCharFormat()
        time_fmt.setForeground(QColor(PALETTE["log_muted"]))
        cursor.insertText(f"[{datetime.now():%H:%M:%S}] ", time_fmt)

        level = LEVEL_LABELS.get(tag)
        if level:
            level_fmt = QTextCharFormat()
            level_fmt.setForeground(QColor(LOG_COLORS.get(tag, DEFAULT_COLOR)))
            level_fmt.setFontWeight(QFont.Weight.Medium)
            cursor.insertText(f"[{level}] ", level_fmt)

        body_fmt = QTextCharFormat()
        if tag in ("separator", "highlight"):
            body_fmt.setForeground(QColor(LOG_COLORS[tag]))
        else:
            body_fmt.setForeground(QColor(DEFAULT_COLOR))
        cursor.insertText(message, body_fmt)

        if self._auto_scroll:
            self.scroll_to_bottom()

    def scroll_to_bottom(self) -> None:
        scrollbar = self.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def set_auto_scroll(self, on: bool, jump_to_end: bool = True) -> None:
        """开关自动滚动；jump_to_end=False 时只恢复标志，不打扰当前视口。"""
        self._auto_scroll = bool(on)
        if on and jump_to_end:
            self.scroll_to_bottom()

    def clear_log(self) -> None:
        self.clear()
        self._search_stale = True
        self.clear_search()

    # ---------- 搜索 ----------
    def search_find(self, pattern: str, forward: bool = True) -> tuple[int, int]:
        """搜索并定位，返回 (总数, 当前序号)；无匹配返回 (0, -1)。"""
        pattern = str(pattern or "")
        doc_end = max(0, self.document().characterCount() - 1)
        positions_valid = all(end <= doc_end for _, end in self._search_matches)
        if pattern != self._search_pattern or self._search_stale or not positions_valid:
            self._search_pattern = pattern
            self._search_matches = self._collect_matches(pattern)
            self._search_idx = self._nearest_index_after_view_top() if self._search_matches else -1
            self._search_stale = False
            self._redraw_search_marks()

        if not self._search_matches:
            return 0, -1

        total = len(self._search_matches)
        if forward:
            self._search_idx = (self._search_idx + 1) % total
        else:
            self._search_idx = (self._search_idx - 1) % total
        self._locate_current()
        return total, self._search_idx + 1

    def _collect_matches(self, pattern: str) -> list[tuple[int, int]]:
        """收集全部匹配位置（默认大小写不敏感），带 20000 条防御上限。"""
        if not pattern:
            return []
        matches: list[tuple[int, int]] = []
        flags = QTextDocument.FindFlag(0)
        cursor = self.document().find(pattern, 0, flags)
        while not cursor.isNull():
            start, end = cursor.selectionStart(), cursor.selectionEnd()
            matches.append((start, end))
            if len(matches) >= 20000 or end <= start:
                break
            cursor = self.document().find(pattern, cursor, flags)
        return matches

    def _nearest_index_after_view_top(self) -> int:
        """从当前视口顶部之后的第一个匹配开始定位，否则从第一个开始。"""
        if not self._search_matches:
            return -1
        block = self.firstVisibleBlock()
        first_pos = block.position() if block.isValid() else 0
        for i, (start, _) in enumerate(self._search_matches):
            if start >= first_pos:
                return i
        return 0

    def _make_selection(self, start: int, end: int, color: str) -> QTextEdit.ExtraSelection:
        doc_end = max(0, self.document().characterCount() - 1)
        start = min(max(0, start), doc_end)
        end = min(max(start, end), doc_end)
        cursor = QTextCursor(self.document())
        cursor.setPosition(start)
        cursor.setPosition(end, QTextCursor.KeepAnchor)
        fmt = QTextCharFormat()
        fmt.setBackground(QColor(color))
        fmt.setForeground(QColor("#000000"))
        selection = QTextEdit.ExtraSelection()
        selection.cursor = cursor
        selection.format = fmt
        return selection

    def _redraw_search_marks(self) -> None:
        selections = [
            self._make_selection(start, end, SEARCH_ALL_COLOR)
            for start, end in self._search_matches
        ]
        if 0 <= self._search_idx < len(self._search_matches):
            start, end = self._search_matches[self._search_idx]
            selections.append(self._make_selection(start, end, SEARCH_CURRENT_COLOR))
        self.setExtraSelections(selections)

    def _locate_current(self) -> None:
        self._redraw_search_marks()
        if not 0 <= self._search_idx < len(self._search_matches):
            return
        start, _ = self._search_matches[self._search_idx]
        cursor = QTextCursor(self.document())
        cursor.setPosition(start)
        self.setTextCursor(cursor)
        self.ensureCursorVisible()

    def clear_search(self) -> None:
        self._search_pattern = ""
        self._search_matches = []
        self._search_idx = -1
        self._search_stale = False
        self.setExtraSelections([])


class _SearchLineEdit(QLineEdit):
    """支持 Enter / Shift+Enter 向前、向后查找的搜索框。"""

    find_next_requested = Signal()
    find_previous_requested = Signal()

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            if event.modifiers() & Qt.ShiftModifier:
                self.find_previous_requested.emit()
            else:
                self.find_next_requested.emit()
            event.accept()
            return
        super().keyPressEvent(event)


class LogPanel(QWidget):
    """可独立显示、也可嵌入主窗口的 PySide6 运行日志面板。"""

    line_received = Signal(str)

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setWindowTitle("运行日志")
        self.line_received.connect(self._append_line)
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(4)

        self.log_edit = ColoredLogEdit()
        self.log_edit.setObjectName("logEdit")
        font = QFont("Consolas", 9)
        font.setStyleHint(QFont.Monospace)
        self.log_edit.setFont(font)
        self.log_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        root.addWidget(self.log_edit, 1)

        bar = QWidget()
        bar.setObjectName("logSearchBar")
        bar_layout = QHBoxLayout(bar)
        bar_layout.setContentsMargins(0, 4, 0, 0)
        bar_layout.setSpacing(4)

        self.search_edit = _SearchLineEdit()
        self.search_edit.setPlaceholderText("搜索日志…")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.find_next_requested.connect(lambda: self.find_log(forward=True))
        self.search_edit.find_previous_requested.connect(lambda: self.find_log(forward=False))
        self.search_edit.textChanged.connect(self._on_search_text_changed)
        bar_layout.addWidget(self.search_edit, 1)

        prev_btn = QPushButton("↑")
        prev_btn.setFixedWidth(30)
        prev_btn.setToolTip("上一个匹配（Shift+Enter）")
        prev_btn.clicked.connect(lambda: self.find_log(forward=False))
        bar_layout.addWidget(prev_btn)

        next_btn = QPushButton("↓")
        next_btn.setFixedWidth(30)
        next_btn.setToolTip("下一个匹配（Enter）")
        next_btn.clicked.connect(lambda: self.find_log(forward=True))
        bar_layout.addWidget(next_btn)

        self.search_info = QLabel("0/0")
        self.search_info.setObjectName("hintLabel")
        self.search_info.setFixedWidth(56)
        self.search_info.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        bar_layout.addWidget(self.search_info)

        self.auto_scroll_check = QCheckBox("跟随滚动")
        self.auto_scroll_check.setChecked(True)
        self.auto_scroll_check.setToolTip("新日志自动滚动到底部；搜索时自动暂停")
        self.auto_scroll_check.toggled.connect(self._on_auto_scroll_toggled)
        bar_layout.addWidget(self.auto_scroll_check)

        clear_btn = QPushButton("清空日志")
        clear_btn.clicked.connect(self.clear_log)
        bar_layout.addWidget(clear_btn)

        root.addWidget(bar)

    # ---------- 对外接口 ----------
    def append(self, message: str) -> None:
        """线程安全地追加日志：工作线程 emit 后由 Qt 自动切回 UI 线程执行。"""
        self.line_received.emit(str(message))

    @Slot(str)
    def _append_line(self, message: str) -> None:
        self.log_edit.append_line(message)

    def find_log(self, forward: bool = True) -> None:
        pattern = self.search_edit.text()
        total, idx = self.log_edit.search_find(pattern, forward=forward)
        if total:
            self.search_info.setText(f"{idx}/{total}")
        elif pattern:
            self.search_info.setText("无匹配")
        else:
            self.search_info.setText("0/0")
        if pattern:
            self.auto_scroll_check.setChecked(False)
            self.log_edit.set_auto_scroll(False)

    def clear_log(self) -> None:
        """清空日志与搜索状态，并恢复跟随滚动。"""
        self.log_edit.clear_log()
        self._clear_search(restore_scroll=True)

    def _on_search_text_changed(self, text: str) -> None:
        """搜索词删空时清除高亮与计数，但保持当前视口位置。"""
        if not text:
            self._clear_search(restore_scroll=False)

    def _clear_search(self, restore_scroll: bool) -> None:
        self.search_edit.blockSignals(True)
        self.search_edit.clear()
        self.search_edit.blockSignals(False)
        self.auto_scroll_check.blockSignals(True)
        self.auto_scroll_check.setChecked(True)
        self.auto_scroll_check.blockSignals(False)
        self.log_edit.clear_search()
        self.search_info.setText("0/0")
        self.log_edit.set_auto_scroll(True, jump_to_end=restore_scroll)

    def _on_auto_scroll_toggled(self, checked: bool) -> None:
        self.log_edit.set_auto_scroll(checked)


def _run_preview() -> int:
    app = QApplication(sys.argv)
    panel = LogPanel()
    panel.resize(920, 520)
    panel.setWindowTitle("运行日志 - PySide6 预览")
    panel.show()

    samples = [
        "GUI自动化工具启动",
        "切换分类: 下单",
        "开始执行: 期权下单",
        "输出路径: D:\\output",
        "[预览] 共 12 行，成功读取",
        "已选择脚本: 三键下单",
        "========================================",
        "警告: 操作倒计时 3 秒后继续",
        "提示: 请确认客户端已登录",
        "执行成功: 期权下单",
        "未找到控件: 报价方式",
        "状态: 执行失败",
        "错误: 超时，未找到窗口",
    ]
    for message in samples:
        panel.append(message)
    return app.exec()


if __name__ == "__main__":
    sys.exit(_run_preview())
