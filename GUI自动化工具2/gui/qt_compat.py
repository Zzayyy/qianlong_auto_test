# -*- coding: utf-8 -*-
"""PySide6 迁移兼容层。

只提供界面迁移中反复用到的 Qt 基础设施：
  - 与 Tk Variable 读写方式一致的 StringVar / BooleanVar / IntVar
  - 后台线程安全切回 UI 线程的 ui_call
  - 中文按钮的消息框 / 输入框 / 文件对话框封装

业务数据层与自动化脚本不依赖本模块。
"""
from __future__ import annotations

import os
import traceback

from PySide6.QtCore import Qt, QObject, QTimer, Signal, Slot
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from gui.icons import icon


class _Variable(QObject):
    """Tk Variable 风格变量的基类；changed 信号在 set() 时触发。"""

    def __init__(self, value=None):
        super().__init__()
        self._value = self._coerce(value)

    @staticmethod
    def _coerce(value):
        return value

    def get(self):
        return self._value

    def set(self, value) -> None:
        value = self._coerce(value)
        if value == self._value:
            return
        self._value = value
        self.changed.emit(value)


class StringVar(_Variable):
    changed = Signal(str)

    @staticmethod
    def _coerce(value):
        return "" if value is None else str(value)


class BooleanVar(_Variable):
    changed = Signal(bool)

    @staticmethod
    def _coerce(value):
        return bool(value)


class IntVar(_Variable):
    changed = Signal(int)

    @staticmethod
    def _coerce(value):
        try:
            return int(value)
        except (TypeError, ValueError):
            return 0


class _UiDispatcher(QObject):
    """把任意线程的调用投递到创建该对象（UI）的线程。"""

    call_requested = Signal(object, tuple, dict)

    def __init__(self):
        super().__init__()
        self.call_requested.connect(self._invoke)

    @Slot(object, tuple, dict)
    def _invoke(self, fn, args, kwargs) -> None:
        try:
            fn(*args, **kwargs)
        except Exception:
            traceback.print_exc()


_dispatcher = _UiDispatcher()


def ui_call(fn, *args, **kwargs) -> None:
    """线程安全地执行 UI 更新；UI 线程内为直接调用，工作线程为队列投递。"""
    _dispatcher.call_requested.emit(fn, args, kwargs)


class ChineseDialog(QDialog):
    """中文按钮对话框基类：底部统一为「确定 / 取消」。"""

    def __init__(self, parent=None, title="", ok_text="确定", cancel_text="取消"):
        super().__init__(parent)
        self.setWindowTitle(title)
        self._root_layout = QVBoxLayout(self)
        self.button_box = QDialogButtonBox(self)
        self.ok_button = QPushButton(ok_text, self)
        self.cancel_button = QPushButton(cancel_text, self)
        self.button_box.addButton(self.ok_button, QDialogButtonBox.ButtonRole.AcceptRole)
        self.button_box.addButton(self.cancel_button, QDialogButtonBox.ButtonRole.RejectRole)
        self.ok_button.clicked.connect(self.accept)
        self.cancel_button.clicked.connect(self.reject)
        self._root_layout.addWidget(self.button_box)

    def add_widget(self, widget) -> None:
        """把内容控件插到按钮栏上方。"""
        self._root_layout.insertWidget(self._root_layout.count() - 1, widget)

    def add_layout(self, layout) -> None:
        self._root_layout.insertLayout(self._root_layout.count() - 1, layout)


def _message_dialog(
    parent,
    title,
    message,
    kind,
    ok_text,
    cancel_text=None,
    default_cancel=False,
):
    """统一风格的模态消息框，返回是否点击了确认按钮。"""
    dialog = QDialog(parent)
    dialog.setObjectName("messageDialog")
    dialog.setWindowTitle(title)
    dialog.setModal(True)
    dialog.setMinimumWidth(360)

    root = QVBoxLayout(dialog)
    root.setContentsMargins(18, 14, 18, 14)
    root.setSpacing(12)

    top = QHBoxLayout()
    top.setSpacing(12)
    icon_label = QLabel(dialog)
    icon_label.setObjectName("messageIcon")
    colors = {
        "info": "#2563eb",
        "question": "#2563eb",
        "warning": "#9a6700",
        "error": "#b42318",
    }
    icon_label.setPixmap(icon(kind, colors.get(kind), 22).pixmap(22, 22))
    icon_label.setAlignment(Qt.AlignmentFlag.AlignTop)
    top.addWidget(icon_label, 0, Qt.AlignmentFlag.AlignTop)

    text_label = QLabel(str(message), dialog)
    text_label.setObjectName("messageText")
    text_label.setWordWrap(True)
    text_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    top.addWidget(text_label, 1)
    root.addLayout(top, 1)

    buttons = QHBoxLayout()
    buttons.addStretch(1)
    ok_button = QPushButton(ok_text, dialog)
    ok_button.setObjectName("dialogPrimaryButton")
    ok_button.clicked.connect(dialog.accept)
    buttons.addWidget(ok_button)

    if cancel_text is not None:
        cancel_button = QPushButton(cancel_text, dialog)
        cancel_button.setObjectName("dialogSecondaryButton")
        cancel_button.clicked.connect(dialog.reject)
        buttons.addWidget(cancel_button)
        if default_cancel:
            cancel_button.setDefault(True)
            ok_button.setDefault(False)
        else:
            ok_button.setDefault(True)
            cancel_button.setDefault(False)
    else:
        ok_button.setDefault(True)
    root.addLayout(buttons)

    return dialog.exec() == QDialog.DialogCode.Accepted


def show_info(parent, title, message) -> None:
    _message_dialog(parent, title, message, "info", "确定")


def show_warning(parent, title, message) -> None:
    _message_dialog(parent, title, message, "warning", "确定")


def show_error(parent, title, message) -> None:
    _message_dialog(parent, title, message, "error", "确定")


def ask_yes_no(parent, title, message) -> bool:
    return _message_dialog(
        parent, title, message, "question", "是", "否", default_cancel=True
    )


def ask_string(parent, title, prompt, initialvalue=""):
    dialog = QInputDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setLabelText(prompt)
    dialog.setTextValue(str(initialvalue or ""))
    dialog.setOkButtonText("确定")
    dialog.setCancelButtonText("取消")
    if dialog.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialog.textValue()


def get_open_file(parent=None, title="选择文件", directory="", file_filter="所有文件 (*.*)"):
    path, _ = QFileDialog.getOpenFileName(parent, title, directory or "", file_filter)
    return path


def get_existing_directory(parent=None, title="选择目录", initialdir=""):
    path = QFileDialog.getExistingDirectory(parent, title, initialdir or "")
    return path


def get_save_file(parent=None, title="保存文件", directory="", defaultname="",
                  defaultextension="", filetypes=None):
    if filetypes:
        filter_string = ";;".join(
            f"{name} ({' '.join(patterns)})" for name, patterns in filetypes
        )
    else:
        filter_string = "所有文件 (*.*)"
    initial = os.path.join(directory or "", defaultname or "")
    path, _ = QFileDialog.getSaveFileName(parent, title, initial, filter_string)
    if path and defaultextension and not os.path.splitext(path)[1]:
        path += defaultextension
    return path
