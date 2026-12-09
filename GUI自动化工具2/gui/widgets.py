# -*- coding: utf-8 -*-
"""通用 GUI 控件（PySide6 版）。

保留原有导入名，内部改为复用 PySide6 实现：
  - ColoredLogText -> gui.pyside_log.LogPanel
  - ChineseDialog / ask_string -> gui.qt_compat
"""
from PySide6.QtWidgets import QLabel, QLineEdit, QVBoxLayout

from gui.pyside_log import ColoredLogEdit, LogPanel
from gui.qt_compat import ChineseDialog, ask_string

ColoredLogText = LogPanel


class ChineseInputDialog(ChineseDialog):
    """中文按钮的文本输入对话框（兼容旧调用名）。"""

    def __init__(self, parent=None, title="", prompt="", initialvalue=""):
        super().__init__(parent, title=title)
        self._prompt_label = QLabel(prompt, self)
        self._entry = QLineEdit(str(initialvalue or ""), self)
        self.add_widget(self._prompt_label)
        self.add_widget(self._entry)
        self.result = None
        self.accepted.connect(self._on_accepted)

    def _on_accepted(self) -> None:
        self.result = self._entry.text()


__all__ = [
    "ColoredLogEdit",
    "ColoredLogText",
    "LogPanel",
    "ChineseDialog",
    "ChineseInputDialog",
    "ask_string",
]
