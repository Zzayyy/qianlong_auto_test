# -*- coding: utf-8 -*-
"""任务历史标签页面板
========================
与 TaskCenter / SchedulerPanel / ComparePanel / SettingsReportPanel 同构：
HistoryPanel(parent, controller)，挂在主窗口右侧标签容器的「任务历史」页。

数据层（HistoryManager）在 gui/history.py，仅负责 记录增删改 + JSON 持久化；
本面板只负责 统计卡片 / 列表视图 / 筛选分页 / 详情与清空 等纯 UI 交互。

对主窗口的依赖：
  - controller.gui：用于调用 _log 与访问 history（主窗口 self.gui = self）
  - controller（主窗口）：history_page 置顶由外部在新增任务时调用 reset_page()
"""
from datetime import datetime

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from gui.history import (
    STATUS_SUCCESS,
    STATUS_FAILED,
    STATUS_ERROR,
    STATUS_STOPPED,
    STATUS_RUNNING,
)
from gui.qt_compat import StringVar, ask_yes_no, show_info

# 状态 -> 行文本颜色（与原列表配色一致）
STATUS_COLORS = {
    STATUS_SUCCESS: "#008000",
    STATUS_FAILED: "#f44747",
    STATUS_ERROR: "#f44747",
    STATUS_STOPPED: "#FF8C00",
    STATUS_RUNNING: "#0000FF",
}


class HistoryPanel(QWidget):
    """任务历史标签页面板（统计面板 + 列表视图 + 筛选分页 + 详情/清空）"""

    def __init__(self, parent, controller):
        super().__init__(parent)
        self.parent = parent
        self.controller = controller
        self.gui = controller.gui

        # 分页状态（每页默认 100 条，可在界面切换 50/100/200）
        self.history_page = 1
        self.history_page_size = 100
        self.history_page_size_var = StringVar(value="100")

        # 筛选状态
        self.history_filter_var = StringVar(value="全部")
        self.history_range_var = StringVar(value="全部")
        self.history_category_var = StringVar(value="全部")

        self._build_ui()
        self.refresh()

    # ====================== UI 构建 ======================
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(5)

        # —— 统计面板（成功率 / 平均耗时 / 今日执行 / 历史总计）——
        stats_widget = QWidget(self)
        stats_layout = QHBoxLayout(stats_widget)
        stats_layout.setContentsMargins(0, 0, 0, 0)
        stats_layout.setSpacing(6)

        self.stat_success = self._make_stat_card(stats_layout, "成功率")
        self.stat_avg = self._make_stat_card(stats_layout, "平均耗时")
        self.stat_today = self._make_stat_card(stats_layout, "今日执行")
        self.stat_total = self._make_stat_card(stats_layout, "历史总计")
        root.addWidget(stats_widget)

        # —— 列表视图（工具条 + 表格 + 分页栏）——
        self._build_list(root)

    def _make_stat_card(self, layout, title):
        """生成统一风格的统计卡（标题 + 数值），返回数值标签引用。"""
        card = QFrame(self)
        card.setObjectName("statCard")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(10, 7, 10, 8)
        card_layout.setSpacing(2)

        title_label = QLabel(title, card)
        title_label.setObjectName("statTitle")
        card_layout.addWidget(title_label)

        value_label = QLabel("—", card)
        value_label.setObjectName("statValue")
        value_label.setAlignment(
            Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter
        )
        card_layout.addWidget(value_label)

        layout.addWidget(card, 1)
        return value_label

    @staticmethod
    def _set_stat_tone(label, tone="default"):
        """切换统计数值的语义色，样式统一由 QSS 提供。"""
        names = {
            "default": "statValue",
            "muted": "statValueMuted",
            "good": "statValueGood",
            "warn": "statValueWarn",
            "bad": "statValueBad",
        }
        label.setObjectName(names.get(tone, "statValue"))
        label.style().unpolish(label)
        label.style().polish(label)

    def _make_combo(self, items, var, layout, on_changed=None, width=None):
        """按 qt_compat 变量创建下拉框，并同步变量值。"""
        combo = QComboBox(self)
        combo.addItems(list(items))
        combo.setCurrentText(var.get())
        combo.setMinimumHeight(26)
        if width is not None:
            combo.setFixedWidth(width)
        layout.addWidget(combo)
        # 先更新变量，再执行业务回调，保证刷新时读到的是最新筛选值
        combo.currentTextChanged.connect(var.set)
        if on_changed is not None:
            combo.currentTextChanged.connect(
                lambda _text, callback=on_changed: callback())
        return combo

    def _build_list(self, root):
        """构建列表视图：工具条（统计/筛选/清空）+ 表格 + 分页栏"""
        # —— 筛选工具条 ——
        tool = QWidget(self)
        tool_layout = QHBoxLayout(tool)
        tool_layout.setContentsMargins(0, 0, 0, 0)
        tool_layout.setSpacing(3)

        tool_layout.addWidget(QLabel("状态:", self))
        self._make_combo(
            ["全部", "成功", "失败", "异常", "已停止", "运行中"],
            self.history_filter_var, tool_layout,
            on_changed=self.reset_and_refresh, width=92,
        )

        tool_layout.addSpacing(6)
        tool_layout.addWidget(QLabel("时间:", self))
        self._make_combo(
            ["全部", "今天", "近一周", "近一月"],
            self.history_range_var, tool_layout,
            on_changed=self.reset_and_refresh, width=92,
        )

        tool_layout.addSpacing(6)
        tool_layout.addWidget(QLabel("分类:", self))
        self.history_category_combo = self._make_combo(
            ["全部"], self.history_category_var, tool_layout,
            on_changed=self.reset_and_refresh, width=120,
        )

        tool_layout.addStretch(1)
        tool_layout.addWidget(QLabel("每页:", self))
        self._make_combo(
            ["50", "100", "200"], self.history_page_size_var, tool_layout,
            on_changed=self.change_page_size, width=72,
        )
        root.addWidget(tool)

        # —— 表格 ——
        self.history_tree = QTableWidget(0, 5, self)
        self.history_tree.setHorizontalHeaderLabels(["时间", "任务", "分类", "状态", "耗时"])
        self.history_tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.history_tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.history_tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.history_tree.setAlternatingRowColors(True)
        self.history_tree.verticalHeader().setVisible(False)

        header = self.history_tree.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Fixed)
        for col, width in enumerate((85, 120, 80, 55, 55)):
            self.history_tree.setColumnWidth(col, width)
        root.addWidget(self.history_tree, 1)

        # 双击查看详情
        self.history_tree.itemDoubleClicked.connect(self._show_history_detail)

        # —— 底部分页栏 ——
        pager = QWidget(self)
        pager_layout = QHBoxLayout(pager)
        pager_layout.setContentsMargins(0, 0, 0, 0)
        pager_layout.setSpacing(4)

        self.history_prev_btn = QPushButton("上一页", pager)
        self.history_prev_btn.setFixedWidth(72)
        self.history_prev_btn.clicked.connect(self.prev_page)
        pager_layout.addWidget(self.history_prev_btn)

        self.history_page_label = QLabel("第 1 / 1 页", pager)
        self.history_page_label.setObjectName("hintLabel")
        pager_layout.addWidget(self.history_page_label)

        self.history_next_btn = QPushButton("下一页", pager)
        self.history_next_btn.setFixedWidth(72)
        self.history_next_btn.clicked.connect(self.next_page)
        pager_layout.addWidget(self.history_next_btn)

        # 清空记录放右下角，避免被工具栏筛选控件挤掉
        pager_layout.addStretch(1)
        clear_btn = QPushButton("清空记录", pager)
        clear_btn.setFixedWidth(84)
        clear_btn.clicked.connect(self.clear_history)
        pager_layout.addWidget(clear_btn)
        root.addWidget(pager)

    # ====================== 刷新入口 ======================
    def refresh(self):
        """刷新任务历史：统计面板 + 列表视图"""
        self._refresh_stats()
        self._refresh_list()

    def _refresh_stats(self):
        """计算并显示统计卡片：成功率 / 平均耗时 / 今日执行 / 历史总计

        统计交给数据库聚合（SQL），不再把全部记录读进内存：
        数据量涨到几万条时这里仍是毫秒级。
        """
        st = self.gui.history.stats()
        rate = st["rate"]

        self.stat_total.setText(str(st["total"]))
        self.stat_today.setText(str(st["today"]))
        self.stat_avg.setText(self.gui.history.format_elapsed(st["avg_elapsed"]))
        self.stat_success.setText(f"{rate:.0f}%")

        # 成功率语义色；其它统计值保持中性深色，避免整片高饱和。
        if not st["finished"]:
            tone = "muted"
        elif rate >= 80:
            tone = "good"
        elif rate >= 50:
            tone = "warn"
        else:
            tone = "bad"
        self._set_stat_tone(self.stat_success, tone)
        for label in (self.stat_avg, self.stat_today, self.stat_total):
            self._set_stat_tone(label)

    def _refresh_list(self):
        """刷新列表视图（筛选交给 SQL，只取当前页，不读全表）"""
        tree = self.history_tree
        tree.setRowCount(0)

        filt = self.history_filter_var.get() if hasattr(self, "history_filter_var") else "全部"
        rng = self.history_range_var.get() if hasattr(self, "history_range_var") else "全部"
        cat = self.history_category_var.get() if hasattr(self, "history_category_var") else "全部"

        # 分类下拉项来自数据库的去重列表；若当前选择已无记录则回退
        cats = self.gui.history.categories()
        if hasattr(self, "history_category_combo"):
            combo = self.history_category_combo
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(["全部"] + list(cats))
            if cat != "全部" and cat not in cats:
                self.history_category_var.set("全部")
                cat = "全部"
            combo.setCurrentText(cat)
            combo.blockSignals(False)
        elif cat != "全部" and cat not in cats:
            self.history_category_var.set("全部")
            cat = "全部"

        since = self.gui.history.range_to_since(rng)
        status_arg = None if filt == "全部" else filt
        category_arg = None if cat == "全部" else cat

        # 先取总数，用于纠正页码后再取本页数据
        total = self.gui.history.count(status=status_arg,
                                       category=category_arg, since=since)
        size = self.history_page_size
        total_pages = max(1, (total + size - 1) // size)
        if self.history_page > total_pages:
            self.history_page = total_pages
        if self.history_page < 1:
            self.history_page = 1

        rows, _ = self.gui.history.query_page(
            page=self.history_page, size=size, status=status_arg,
            category=category_arg, since=since)

        for rec in rows:
            status = rec.get("status", "")
            color = STATUS_COLORS.get(status)
            row = tree.rowCount()
            tree.insertRow(row)
            values = (
                self._concise_time(rec.get("time", "")),
                rec.get("task", ""),
                rec.get("category", ""),
                status,
                self.gui.history.format_elapsed(rec.get("elapsed", 0)),
            )
            for col, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, rec["id"])
                if color:
                    item.setForeground(QBrush(QColor(color)))
                tree.setItem(row, col, item)

        # 计数 + 页码（合并到分页栏，避免工具栏拥挤）
        self.history_page_label.setText(
            f"共 {total} 条 · 第 {self.history_page} / {total_pages} 页")
        self.history_prev_btn.setEnabled(self.history_page > 1)
        self.history_next_btn.setEnabled(self.history_page < total_pages)

    # ---------- 分页控制 ----------
    def prev_page(self):
        """上一页"""
        if self.history_page > 1:
            self.history_page -= 1
            self._refresh_list()

    def next_page(self):
        """下一页"""
        self.history_page += 1
        self._refresh_list()

    def change_page_size(self, *args):
        """切换每页条数后回到第 1 页"""
        try:
            self.history_page_size = int(self.history_page_size_var.get())
        except (TypeError, ValueError):
            self.history_page_size = 100
        self.history_page = 1
        self._refresh_list()

    def reset_and_refresh(self):
        """切换筛选 / 时间范围时回到第 1 页再刷新"""
        self.history_page = 1
        self.refresh()

    def reset_page(self):
        """新任务置顶后回到第 1 页（由主窗口在新增记录时调用）"""
        self.history_page = 1
        self.refresh()

    # ---------- 时间格式化工具 ----------
    @staticmethod
    def _concise_time(time_str):
        """把 YYYY-MM-DD HH:MM:SS 转为紧凑展示：
        今天 -> HH:MM；今年 -> MM-DD HH:MM；跨年 -> YYYY-MM-DD"""
        try:
            dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        except Exception:
            return time_str
        now = datetime.now()
        if dt.date() == now.date():
            return dt.strftime("%H:%M")
        if dt.year == now.year:
            return dt.strftime("%m-%d %H:%M")
        return dt.strftime("%Y-%m-%d")

    @staticmethod
    def _relative_time(time_str):
        """相对时间：刚刚 / N分钟前 / N小时前 / N天前；跨月返回空串"""
        try:
            dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        except Exception:
            return ""
        delta = datetime.now() - dt
        sec = delta.total_seconds()
        if sec < 0:
            return ""
        if sec < 60:
            return "刚刚"
        if sec < 3600:
            return f"{int(sec // 60)}分钟前"
        if sec < 86400:
            return f"{int(sec // 3600)}小时前"
        if sec < 86400 * 30:
            return f"{int(sec // 86400)}天前"
        return ""

    @staticmethod
    def _is_today(time_str):
        """判断记录是否为今天"""
        try:
            dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        except Exception:
            return False
        return dt.date() == datetime.now().date()

    @staticmethod
    def _in_range(time_str, rng):
        """判断记录时间是否落在指定范围内（今天 / 近一周 / 近一月）"""
        try:
            dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        except Exception:
            return False
        now = datetime.now()
        if rng == "今天":
            return dt.date() == now.date()
        if rng == "近一周":
            return 0 <= (now - dt).total_seconds() < 7 * 86400
        if rng == "近一月":
            return 0 <= (now - dt).total_seconds() < 30 * 86400
        return True

    # ---------- 详情 / 清空 ----------
    def clear_history(self):
        """清空任务历史（面板内「清空记录」按钮调用）"""
        if not self.gui.history.has_any():
            return
        if ask_yes_no(self, "确认", "确定清空所有任务历史记录？"):
            self.gui.history.clear()
            self.refresh()
            self.gui._log("[历史] 已清空任务历史记录")

    def _show_history_detail(self, item=None):
        """双击列表查看任务详情"""
        row = item.row() if item is not None else self.history_tree.currentRow()
        if row < 0:
            return
        cell = self.history_tree.item(row, 0)
        if cell is None:
            return
        rec_id = cell.data(Qt.ItemDataRole.UserRole)
        if rec_id is None:
            return
        self.show_detail_by_id(int(rec_id))

    def show_detail_by_id(self, rec_id):
        """按记录 id 查看任务详情"""
        rec = self.gui.history.get(rec_id)
        if not rec:
            return
        detail = rec.get("detail", "")
        rel = self._relative_time(rec.get("time", ""))
        msg = (
            f"时间: {rec.get('time', '')}"
            + (f" ({rel})" if rel else "")
            + f"\n任务: {rec.get('task', '')}\n"
            f"分类: {rec.get('category', '')}\n"
            f"状态: {rec.get('status', '')}\n"
            f"耗时: {self.gui.history.format_elapsed(rec.get('elapsed', 0))}"
        )
        if detail:
            msg += f"\n\n详情: {detail}"
        show_info(self, "任务详情", msg)
