# -*- coding: utf-8 -*-
"""统一线性 SVG 图标。

使用内联 SVG 渲染为 QIcon，避免新增二进制资源文件；描边统一为 1.6。
"""
from __future__ import annotations

from functools import lru_cache

from PySide6.QtCore import QByteArray, Qt
from PySide6.QtGui import QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

from gui.theme import PALETTE

_STROKE = (
    'fill="none" stroke="{color}" stroke-width="1.6" '
    'stroke-linecap="round" stroke-linejoin="round"'
)

_PATHS = {
    "logo": (
        '<rect x="3" y="3" width="18" height="18" rx="3" {stroke}/>'
        '<path d="M7 15.5 10.5 12l2.5 2.5L17 9" {stroke}/>'
        '<path d="M14 9h3v3" {stroke}/>'
    ),
    "query": (
        '<circle cx="10.5" cy="10.5" r="5.5" {stroke}/>'
        '<path d="m14.7 14.7 4.3 4.3" {stroke}/>'
    ),
    "order": (
        '<path d="M5 4h14v16l-3-2-4 2-4-2-3 2V4Z" {stroke}/>'
        '<path d="M9 9h6M9 13h4" {stroke}/>'
    ),
    "combo": (
        '<path d="m12 3 8 4-8 4-8-4 8-4Z" {stroke}/>'
        '<path d="m4 12 8 4 8-4M4 16l8 4 8-4" {stroke}/>'
    ),
    "strategy": (
        '<circle cx="12" cy="12" r="8" {stroke}/>'
        '<circle cx="12" cy="12" r="3.2" {stroke}/>'
        '<path d="M12 2v3M12 19v3M2 12h3M19 12h3" {stroke}/>'
    ),
    "settings": (
        '<path d="M4 7h16M4 12h16M4 17h16" {stroke}/>'
        '<circle cx="9" cy="7" r="2" fill="{surface}" {stroke}/>'
        '<circle cx="15" cy="12" r="2" fill="{surface}" {stroke}/>'
        '<circle cx="8" cy="17" r="2" fill="{surface}" {stroke}/>'
    ),
    "gear": (
        '<path d="M12.2 2h-.4a2 2 0 0 0-2 2v.2a2 2 0 0 1-1 1.7l-.4.3'
        'a2 2 0 0 1-2 0l-.2-.1a2 2 0 0 0-2.7.8l-.2.4a2 2 0 0 0 .7 2.7l.2.1'
        'a2 2 0 0 1 1 1.7v.5a2 2 0 0 1-1 1.7l-.2.1a2 2 0 0 0-.7 2.7l.2.4'
        'a2 2 0 0 0 2.7.8l.2-.1a2 2 0 0 1 2 0l.4.3a2 2 0 0 1 1 1.7V20'
        'a2 2 0 0 0 2 2h.4a2 2 0 0 0 2-2v-.2a2 2 0 0 1 1-1.7l.4-.3'
        'a2 2 0 0 1 2 0l.2.1a2 2 0 0 0 2.7-.8l.2-.4a2 2 0 0 0-.7-2.7'
        'l-.2-.1a2 2 0 0 1-1-1.7v-.5a2 2 0 0 1 1-1.7l.2-.1'
        'a2 2 0 0 0 .7-2.7l-.2-.4a2 2 0 0 0-2.7-.8l-.2.1'
        'a2 2 0 0 1-2 0l-.4-.3a2 2 0 0 1-1-1.7V4a2 2 0 0 0-2-2Z" {stroke}/>'
        '<circle cx="12" cy="12" r="3" {stroke}/>'
    ),
    "log": (
        '<rect x="3" y="4" width="18" height="16" rx="2" {stroke}/>'
        '<path d="m7 10 2.5 2L7 14M12 14h5" {stroke}/>'
    ),
    "history": (
        '<circle cx="12" cy="12" r="8.5" {stroke}/>'
        '<path d="M12 7v5l3.5 2" {stroke}/>'
    ),
    "tasks": (
        '<path d="M9 6h11M9 12h11M9 18h11" {stroke}/>'
        '<path d="m3.5 6 1.5 1.5L7.5 5M3.5 12l1.5 1.5L7.5 11M3.5 18l1.5 1.5L7.5 17" {stroke}/>'
    ),
    "schedule": (
        '<rect x="4" y="5" width="16" height="15" rx="2" {stroke}/>'
        '<path d="M8 3v4M16 3v4M4 10h16" {stroke}/>'
    ),
    "compare": (
        '<path d="M4 5v14M10 5v14M14 5v14M20 5v14" {stroke}/>'
        '<path d="M4 9h6M14 15h6" {stroke}/>'
    ),
    "report": (
        '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2" {stroke}/>'
    ),
    "play": '<path d="M8 5.5v13l10-6.5L8 5.5Z" {stroke}/>',
    "stop": '<rect x="6.5" y="6.5" width="11" height="11" rx="1" {stroke}/>',
    "folder": (
        '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7Z" {stroke}/>'
    ),
    "refresh": (
        '<path d="M20 11a8 8 0 1 0-2.3 6.2" {stroke}/>'
        '<path d="M20 5v6h-6" {stroke}/>'
    ),
    "trash": (
        '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13" {stroke}/>'
        '<path d="M10 11v5M14 11v5" {stroke}/>'
    ),
    "search": (
        '<circle cx="10.5" cy="10.5" r="5.5" {stroke}/>'
        '<path d="m14.7 14.7 4.3 4.3" {stroke}/>'
    ),
    "info": (
        '<circle cx="12" cy="12" r="9" {stroke}/>'
        '<path d="M12 11v5" {stroke}/>'
        '<circle cx="12" cy="7.8" r="0.9" fill="{color}" stroke="none"/>'
    ),
    "warning": (
        '<path d="M12 3.2 21.5 20H2.5L12 3.2Z" {stroke}/>'
        '<path d="M12 9v5" {stroke}/>'
        '<circle cx="12" cy="17" r="0.9" fill="{color}" stroke="none"/>'
    ),
    "error": (
        '<circle cx="12" cy="12" r="9" {stroke}/>'
        '<path d="m9 9 6 6M15 9l-6 6" {stroke}/>'
    ),
    "question": (
        '<circle cx="12" cy="12" r="9" {stroke}/>'
        '<path d="M9.4 9.2a2.7 2.7 0 1 1 3.8 2.5c-.8.4-1.2 1-1.2 1.9v.4" {stroke}/>'
        '<circle cx="12" cy="17.2" r="0.9" fill="{color}" stroke="none"/>'
    ),
    "copy": (
        '<rect x="8" y="8" width="12" height="12" rx="2" {stroke}/>'
        '<path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2" {stroke}/>'
    ),
    "up": '<path d="m7 14 5-5 5 5" {stroke}/>',
    "down": '<path d="m7 10 5 5 5-5" {stroke}/>',
    "clear": (
        '<path d="M5 7h14M9 7V4h6v3" {stroke}/>'
        '<path d="m9 11 6 6M15 11l-6 6" {stroke}/>'
    ),
}

_TAB_ICONS = {
    "运行日志": "log",
    "任务历史": "history",
    "任务中心": "tasks",
    "定时任务": "schedule",
    "结果比对": "compare",
    "报告中心": "report",
}

_MODULE_ICONS = {
    "行情交易": "query",
    "超级策略": "strategy",
    "交易系统设置": "gear",
}

_CATEGORY_ICONS = {
    "查询": "query",
    "通知查询": "history",
    "下单": "order",
    "组合申报": "combo",
}


def tab_icon(name: str, color: str | None = None) -> QIcon:
    return icon(_TAB_ICONS.get(name, "tasks"), color, 14)


def module_icon(name: str, color: str | None = None) -> QIcon:
    return icon(_MODULE_ICONS.get(name, "tasks"), color)


def category_icon(name: str, color: str | None = None) -> QIcon:
    return icon(_CATEGORY_ICONS.get(name, "order"), color)


@lru_cache(maxsize=128)
def icon(name: str, color: str | None = None, size: int = 16) -> QIcon:
    """返回指定名称的统一线性图标。未知名称回退到通用任务图标。"""
    path = _PATHS.get(name, _PATHS["tasks"])
    stroke = _STROKE.format(color=color or PALETTE["text"])
    svg = (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{s}" height="{s}">'  # noqa: E501
        + path.format(
            stroke=stroke,
            surface=PALETTE["surface"],
            color=color or PALETTE["text"],
        )
        + "</svg>"
    ).format(s=size)
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    image = QImage(size, size, QImage.Format.Format_ARGB32)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    renderer.render(painter)
    painter.end()
    return QIcon(QPixmap.fromImage(image))
