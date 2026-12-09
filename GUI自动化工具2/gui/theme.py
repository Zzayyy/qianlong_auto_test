# -*- coding: utf-8 -*-
"""统一 QSS 主题。

浅色金融终端风格：浅灰白背景、白色内容区、低对比边框、单一克制蓝色强调。
不引入渐变、重阴影和大量卡片，避免影响业务控件的可读性。
"""
import os
from string import Template

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QBrush, QColor, QPainter, QPen
from PySide6.QtWidgets import QAbstractItemView, QProxyStyle, QStyle, QStyleOptionButton

ARROW_PATH = os.path.join(os.path.dirname(__file__), "combo_arrow.svg").replace("\\", "/")

PALETTE = {
    "bg": "#f4f6f8",
    "surface": "#ffffff",
    "surface_alt": "#f8fafc",
    "border": "#d9dee5",
    "border_strong": "#c5ccd6",
    "text": "#1f2937",
    "text_secondary": "#4b5563",
    "text_muted": "#6b7280",
    "text_disabled": "#a3aab5",
    "accent": "#2563eb",
    "accent_hover": "#1d4ed8",
    "accent_pressed": "#1e40af",
    "accent_soft": "#eaf1ff",
    "primary": "#1f4fd8",
    "primary_hover": "#1a43bd",
    "primary_pressed": "#163897",
    "primary_border": "#1741b8",
    "danger": "#b42318",
    "success": "#1f7a4d",
    "warning": "#9a6700",
    "error": "#b42318",
    "log_bg": "#20252b",
    "log_text": "#d7dde5",
    "log_muted": "#8b949e",
}

_QSS = r"""
QMainWindow, QDialog {
    background: $bg;
    color: $text;
}
QDialog#messageDialog {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
}
QFrame#topBar {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
}
QFrame#navPane {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
}
QWidget#workspacePane { background: $bg; }
QLabel#messageText {
    color: $text;
    padding: 2px 0px;
}
QLabel#messageIcon { padding: 0px; }
QWidget {
    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
    font-size: 9pt;
}
QMenuBar {
    background: $surface;
    border-bottom: 1px solid $border;
    padding: 2px 6px;
}
QMenuBar::item {
    background: transparent;
    padding: 5px 10px;
}
QMenuBar::item:selected, QMenuBar::item:pressed {
    background: $accent_soft;
    color: $accent;
}
QMenuBar#topMenuBar {
    background: transparent;
    border: none;
    padding: 0px;
}
QMenuBar#topMenuBar::item {
    background: transparent;
    padding: 7px 10px;
    border-radius: 4px;
}
QMenuBar#topMenuBar::item:selected, QMenuBar#topMenuBar::item:pressed {
    background: #eef2f7;
    color: $text;
}
QMenu {
    background: $surface;
    border: 1px solid $border;
    border-radius: 5px;
    color: $text;
    padding: 4px 0px;
}
QMenu#taskContextMenu { min-width: 112px; }
QMenu#logContextMenu { min-width: 132px; }
QMenu::item { padding: 5px 10px 5px 4px; }
QMenu::item:selected { background: #eef2f7; color: $text; }
QMenu::item:disabled { color: $text_disabled; }
QMenu::separator { height: 1px; background: $border; margin: 4px 8px; }

QStatusBar {
    background: $surface;
    border-top: 1px solid $border;
    color: $text_muted;
}
QStatusBar QLabel { color: $text_muted; padding: 2px 4px; }

QLabel { color: $text; }
QLabel#hintLabel, QLabel#mutedLabel { color: $text_muted; }
QLabel#errorLabel { color: $error; }
QLabel#successLabel { color: $success; }
QLabel#navTitle {
    font-size: 9pt;
    font-weight: 600;
    color: $text_muted;
    padding: 4px 2px 6px 8px;
}
QLabel#brandTitle { font-size: 11pt; font-weight: 600; color: $text; }
QLabel#workspaceTitle {
    font-size: 13pt;
    font-weight: 600;
    color: $text;
    padding: 2px 0px 6px 2px;
}

QGroupBox {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
    margin-top: 0px;
    padding: 24px 10px 10px 10px;
}
QGroupBox::title {
    subcontrol-origin: padding;
    subcontrol-position: top left;
    left: 10px;
    top: 7px;
    padding: 0px;
    color: $text_secondary;
    font-weight: 600;
}
QGroupBox#workInfoPanel, QGroupBox#workFlowPanel {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
    margin-top: 0px;
    padding: 24px 10px 10px 10px;
}
QLabel#flowLabel {
    color: $text_muted;
    padding: 2px 0px;
}

QFrame#statCard {
    background: $surface;
    border: 1px solid $border;
    border-radius: 6px;
    min-height: 56px;
}
QLabel#statTitle {
    color: $text_muted;
    font-size: 8.5pt;
}
QLabel#statValue, QLabel#statValueMuted, QLabel#statValueGood,
QLabel#statValueWarn, QLabel#statValueBad {
    font-size: 14pt;
    font-weight: 600;
    padding: 1px 0px 0px 0px;
}
QLabel#statValue { color: $text; }
QLabel#statValueMuted { color: $text_muted; }
QLabel#statValueGood { color: $success; }
QLabel#statValueWarn { color: $warning; }
QLabel#statValueBad { color: $error; }

QLineEdit, QComboBox, QSpinBox, QDateEdit, QTimeEdit {
    background: $surface;
    border: 1px solid $border;
    border-radius: 4px;
    padding: 3px 7px;
    min-height: 22px;
    color: $text;
    selection-background-color: $accent;
}
QLineEdit:hover, QComboBox:hover, QSpinBox:hover {
    border-color: $border_strong;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus {
    border-color: $accent;
}
QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled {
    background: $surface_alt;
    color: $text_disabled;
}
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    border-left: 1px solid $border;
    width: 18px;
    background: transparent;
}
QComboBox::down-arrow {
    image: url("$arrow");
    width: 12px;
    height: 12px;
}
QComboBox QAbstractItemView {
    background: $surface;
    border: 1px solid $border;
    border-radius: 5px;
    color: $text;
    outline: none;
    padding: 4px 0px;
    selection-background-color: #eef2f7;
    selection-color: $text;
}
QComboBox QAbstractItemView::item {
    min-height: 22px;
    padding: 3px 7px;
}
QComboBox QAbstractItemView::item:hover { background: #eef3fa; }
QComboBox QAbstractItemView::item:selected {
    background: #eef2f7;
    color: $text;
}

QPushButton {
    background: $surface;
    border: 1px solid $border;
    border-radius: 4px;
    padding: 4px 10px;
    min-height: 22px;
    color: $text;
}
QPushButton:hover { background: #f7f9fc; border-color: $border_strong; }
QPushButton:pressed { background: #e9edf3; }
QPushButton:disabled { background: $surface_alt; color: $text_disabled; border-color: $border; }
QPushButton#executeButton {
    background: $primary;
    border: 1px solid $primary_border;
    color: #ffffff;
    font-weight: 600;
    padding: 4px 16px;
}
QPushButton#executeButton:hover { background: $primary_hover; border-color: $primary_border; }
QPushButton#executeButton:pressed { background: $primary_pressed; border-color: $primary_pressed; }
QPushButton#executeButton:disabled {
    background: #c3d0ea;
    border-color: #c3d0ea;
    color: #f5f7fb;
}
QPushButton#stopButton { color: $text_secondary; }
QPushButton#stopButton:hover { background: #f7f9fc; border-color: $border_strong; }
QPushButton#stopButton:pressed { background: #e9edf3; }
QPushButton#stopButton:disabled { color: $text_disabled; border-color: $border; background: $surface_alt; }
QPushButton#dialogPrimaryButton {
    background: $primary;
    border: 1px solid $primary_border;
    color: #ffffff;
    min-width: 64px;
    font-weight: 600;
}
QPushButton#dialogPrimaryButton:hover { background: $primary_hover; border-color: $primary_border; }
QPushButton#dialogPrimaryButton:pressed { background: $primary_pressed; }
QPushButton#dialogSecondaryButton {
    background: $surface;
    border: 1px solid $border;
    color: $text;
    min-width: 64px;
}
QPushButton#dialogSecondaryButton:hover { background: $surface_alt; border-color: $border_strong; }

QToolButton {
    background: transparent;
    border: 1px solid transparent;
    border-radius: 4px;
    padding: 3px;
}
QToolButton:hover { background: $accent_soft; border-color: $border; }
QToolButton:pressed { background: #dbe7ff; }

QCheckBox, QRadioButton { spacing: 6px; padding: 2px 0px; color: $text; }
QCheckBox:disabled, QRadioButton:disabled { color: $text_disabled; }

QTreeWidget, QTreeView, QTableView, QTableWidget, QListWidget {
    background: $surface;
    alternate-background-color: $surface_alt;
    border: 1px solid $border;
    border-radius: 5px;
    color: $text;
}
QTreeWidget::item, QTableView::item, QTableWidget::item {
    padding: 3px 5px;
    border-bottom: 1px solid #f0f2f5;
}
QTreeWidget::item:selected, QTableView::item:selected, QTableWidget::item:selected {
    background: #eef2f7;
    color: $text;
}
QTableView#previewTable {
    background: transparent;
    border: none;
    border-radius: 0px;
}
QTreeWidget#script_tree {
    background: transparent;
    border: none;
}
QTreeWidget#script_tree::item {
    padding: 5px 6px 5px 2px;
    border-radius: 5px;
    border-bottom: none;
}
QTreeWidget#script_tree::item:hover { background: #eef3fa; }
QTreeWidget#script_tree::item:selected {
    background: #eef2f7;
    color: $text;
    border-left: 2px solid $accent;
    font-weight: 600;
}
QHeaderView::section {
    background: $surface_alt;
    border: none;
    border-bottom: 1px solid $border;
    border-right: 1px solid $border;
    padding: 5px 7px;
    color: $text_muted;
    font-weight: 600;
}

QTabWidget::pane {
    border: 1px solid $border;
    border-radius: 5px;
    background: $surface;
    top: -1px;
}
QTabBar::tab {
    background: $surface_alt;
    border: 1px solid $border;
    border-bottom: 2px solid transparent;
    border-top-left-radius: 5px;
    border-top-right-radius: 5px;
    padding: 6px 8px;
    margin-right: 0px;
    color: $text_muted;
}
QTabBar::tab:selected {
    background: $surface;
    color: $text;
    font-weight: 600;
    border-bottom-color: $accent;
}
QTabBar::tab:hover:!selected { background: #eef3fa; color: $text; }

QSplitter::handle { background: transparent; }
QSplitter::handle:horizontal { width: 6px; }
QSplitter::handle:horizontal:hover { background: $accent_soft; }
QSplitter::handle:vertical { height: 6px; }
QSplitter::handle:vertical:hover { background: $accent_soft; }

QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: $border_strong;
    border-radius: 5px;
    min-height: 24px;
}
QScrollBar::handle:vertical:hover { background: $text_muted; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar:horizontal {
    background: transparent;
    height: 10px;
    margin: 0;
}
QScrollBar::handle:horizontal {
    background: $border_strong;
    border-radius: 5px;
    min-width: 24px;
}
QScrollBar::handle:horizontal:hover { background: $text_muted; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }

QPlainTextEdit#logEdit {
    background: $log_bg;
    color: $log_text;
    border: none;
    border-radius: 5px;
    padding: 8px 10px;
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 9pt;
    selection-background-color: #2f5f92;
}
QWidget#logSearchBar {
    background: $surface;
    border-top: 1px solid $border;
}
QFrame#navSeparator {
    background: $border;
    border: none;
    max-height: 1px;
}
"""

APP_STYLESHEET = Template(_QSS).substitute(PALETTE, arrow=ARROW_PATH)


class FintechStyle(QProxyStyle):
    """自绘复选框/单选框指示器：白底、蓝勾/蓝点，选中清晰但不刺眼。"""

    def drawPrimitive(self, element, option, painter, widget=None):
        # 列表/表格已有明确选中态，Qt 默认的虚线焦点框只会显得冗余。
        if (
            element == QStyle.PrimitiveElement.PE_FrameFocusRect
            and isinstance(widget, QAbstractItemView)
        ):
            return
        if isinstance(option, QStyleOptionButton):
            if element == QStyle.PrimitiveElement.PE_IndicatorCheckBox:
                self._draw_checkbox(option, painter)
                return
            if element == QStyle.PrimitiveElement.PE_IndicatorRadioButton:
                self._draw_radio(option, painter)
                return
        super().drawPrimitive(element, option, painter, widget)

    def drawComplexControl(self, control, option, painter, widget=None):
        if control == QStyle.ComplexControl.CC_ComboBoxDropDown:
            rect = option.rect
            center = rect.center()
            painter.save()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            painter.setPen(
                QPen(
                    QColor(PALETTE["text_muted"]), 1.5,
                    Qt.PenStyle.SolidLine,
                    Qt.PenCapStyle.RoundCap,
                    Qt.PenJoinStyle.RoundJoin,
                )
            )
            painter.drawLine(
                QPoint(center.x() - 4, center.y() - 1),
                QPoint(center.x(), center.y() + 3),
            )
            painter.drawLine(
                QPoint(center.x(), center.y() + 3),
                QPoint(center.x() + 4, center.y() - 1),
            )
            painter.restore()
            return
        super().drawComplexControl(control, option, painter, widget)

    def pixelMetric(self, metric, option=None, widget=None):
        if metric == QStyle.PixelMetric.PM_MenuHMargin:
            return 2
        if metric == QStyle.PixelMetric.PM_MenuVMargin:
            return 2
        if metric == QStyle.PixelMetric.PM_MenuPanelWidth:
            return 0
        return super().pixelMetric(metric, option, widget)

    @staticmethod
    def _pen_color(option, color_key):
        enabled = option.state & QStyle.StateFlag.State_Enabled
        return PALETTE["text_disabled"] if not enabled else PALETTE[color_key]

    def _draw_checkbox(self, option, painter):
        rect = option.rect.adjusted(1, 1, -1, -1)
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        checked = bool(option.state & QStyle.StateFlag.State_On)
        border = self._pen_color(option, "accent" if hovered else "border_strong")

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(QPen(QColor(border), 1))
        painter.setBrush(QBrush(QColor(PALETTE["surface"])))
        painter.drawRoundedRect(rect, 3, 3)

        if checked:
            color = self._pen_color(option, "accent")
            painter.setPen(
                QPen(
                    QColor(color), 2,
                    Qt.PenStyle.SolidLine,
                    Qt.PenCapStyle.RoundCap,
                    Qt.PenJoinStyle.RoundJoin,
                )
            )
            left, top = rect.left(), rect.top()
            h = rect.height()
            painter.drawLine(
                QPoint(left + 3, top + h // 2),
                QPoint(left + 6, top + h - 3),
            )
            painter.drawLine(
                QPoint(left + 6, top + h - 3),
                QPoint(rect.right() - 3, top + 3),
            )
        painter.restore()

    def _draw_radio(self, option, painter):
        rect = option.rect.adjusted(1, 1, -1, -1)
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        checked = bool(option.state & QStyle.StateFlag.State_On)
        border = self._pen_color(option, "accent" if hovered or checked else "border_strong")

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(QPen(QColor(border), 2 if checked else 1))
        painter.setBrush(QBrush(QColor(PALETTE["surface"])))
        painter.drawEllipse(rect)
        if checked:
            dot = rect.adjusted(4, 4, -4, -4)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QBrush(QColor(self._pen_color(option, "accent"))))
            painter.drawEllipse(dot)
        painter.restore()


def apply_theme(app) -> None:
    """把统一主题与自绘控件样式应用到 QApplication。"""
    app.setStyle(FintechStyle())
    app.setStyleSheet(APP_STYLESHEET)
