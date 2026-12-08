# -*- coding: utf-8 -*-
"""交易系统设置报告中心（PySide6 版）。"""

from __future__ import annotations

import json
from pathlib import Path
import subprocess

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QComboBox,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLayout,
    QPushButton,
    QTabWidget,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from config import get_client_name, get_scripts_config
from gui.recycle_bin import (
    move_directory_to_recycle_bin,
    validate_batch_directory,
)
from gui.shell_open import open_path
from gui.qt_compat import (
    StringVar,
    ask_yes_no,
    show_error,
    show_info,
    show_warning,
    ui_call,
)
from core.settings import (
    DEFAULT_BATCH_LIMIT,
    OVERALL_FAIL,
    OVERALL_PASS,
    OVERALL_REVIEW,
    OVERALL_RUNNING,
    discover_batches,
)

# 结论/状态语义色（与模块明细树、Excel 报告保持一致）
COLOR_PASS = "#067647"
COLOR_REVIEW = "#9a6700"
COLOR_FAIL = "#b42318"
COLOR_RUNNING = "#175cd3"
COLOR_NEUTRAL = "#333333"

_TAG_COLORS = {
    "fail": COLOR_FAIL,
    "review": COLOR_REVIEW,
    "pass": COLOR_PASS,
}


class SettingsReportPanel(QWidget):
    """展示设置检查批次，并发起完整的一键检查。"""

    def __init__(self, parent, controller):
        super().__init__(parent)
        layout = parent.layout() if parent is not None else None
        if layout is not None:
            layout.addWidget(self)
        self.controller = controller
        self._batch_lookup = {}
        self._history_batches = []
        self._current_summary = None
        self._running_batch = None
        self._running_run_id = ""
        self._card_labels = {}

        self.batch_var = StringVar()
        self.progress_var = StringVar(value="尚未运行完整检查")
        self.overall_var = StringVar(value="—")
        self.module_count_var = StringVar(value="0")
        self.pass_count_var = StringVar(value="0")
        self.diff_count_var = StringVar(value="0")
        self.review_count_var = StringVar(value="0")

        self._build_ui()
        self.refresh_batches()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(5)

        header = QLabel("交易系统设置 · 差异报告中心")
        header.setAlignment(Qt.AlignmentFlag.AlignCenter)
        header_font = QFont("Microsoft YaHei UI", 15, QFont.Weight.Bold)
        header.setFont(header_font)
        header.setStyleSheet(f"color:#1f2d3d;")
        root.addWidget(header)

        toolbar = QHBoxLayout()
        self.run_button = QPushButton("一键执行全部设置")
        self.run_button.clicked.connect(self.start_full_check)
        self.stop_button = QPushButton("停止")
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self.stop)
        refresh_button = QPushButton("刷新")
        refresh_button.clicked.connect(self.refresh_batches)
        toolbar.addWidget(self.run_button)
        toolbar.addWidget(self.stop_button)
        toolbar.addStretch(1)
        toolbar.addWidget(refresh_button)
        root.addLayout(toolbar)

        history = QHBoxLayout()
        history.addWidget(QLabel(f"历史批次（最近{DEFAULT_BATCH_LIMIT}批）:"))
        self.batch_combo = QComboBox()
        self.batch_combo.setEditable(False)
        history.addWidget(self.batch_combo, 1)
        root.addLayout(history)
        self.batch_combo.currentTextChanged.connect(self.batch_var.set)
        self.batch_var.changed.connect(self.batch_combo.setCurrentText)
        self.batch_combo.currentIndexChanged.connect(self._on_batch_selected)

        self.progress_label = QLabel("尚未运行完整检查")
        self.progress_label.setObjectName("hintLabel")
        self.progress_var.changed.connect(self.progress_label.setText)
        root.addWidget(self.progress_label)

        cards = QHBoxLayout()
        cards.setSpacing(3)
        self._make_card(cards, "总体结论", self.overall_var, 0)
        self._make_card(cards, "模块", self.module_count_var, 1)
        self._make_card(cards, "通过项", self.pass_count_var, 2)
        self._make_card(cards, "差异/失败", self.diff_count_var, 3)
        self._make_card(cards, "待复核", self.review_count_var, 4)
        root.addLayout(cards)

        self.detail_notebook = QTabWidget()
        module_frame = QWidget()
        problem_frame = QWidget()
        self.detail_notebook.addTab(module_frame, "模块汇总")
        self.detail_notebook.addTab(problem_frame, "问题明细")
        root.addWidget(self.detail_notebook, 1)

        self.module_tree = self._make_tree(
            module_frame,
            columns=(
                "module", "conclusion", "total", "passed",
                "differences", "unverified", "disabled", "elapsed",
            ),
            headings=(
                "模块", "结论", "检查项", "通过", "差异",
                "待复核", "未启用", "耗时(秒)",
            ),
            widths=(80, 60, 65, 55, 55, 65, 65, 70),
        )
        self.module_tree.itemDoubleClicked.connect(self._open_selected_module_report)

        self.problem_tree = self._make_tree(
            problem_frame,
            columns=("status", "module", "name", "expected", "actual", "detail"),
            headings=("状态", "模块", "检查项", "期望值", "实际值", "说明"),
            widths=(80, 110, 150, 160, 160, 230),
        )
        self.problem_tree.itemDoubleClicked.connect(self._open_selected_problem_report)

        footer = QHBoxLayout()
        self.open_dir_btn = QPushButton("打开批次目录")
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.clicked.connect(self.open_batch_dir)
        self.open_txt_btn = QPushButton("打开总TXT")
        self.open_txt_btn.setEnabled(False)
        self.open_txt_btn.clicked.connect(lambda: self._open_current_path("txt_path"))
        self.open_xlsx_btn = QPushButton("打开总Excel")
        self.open_xlsx_btn.setEnabled(False)
        self.open_xlsx_btn.clicked.connect(lambda: self._open_current_path("xlsx_path"))
        delete_button = QPushButton("删除选中批次")
        delete_button.clicked.connect(self.delete_selected_batch)
        footer.addWidget(self.open_dir_btn)
        footer.addWidget(self.open_txt_btn)
        footer.addWidget(self.open_xlsx_btn)
        footer.addStretch(1)
        footer.addWidget(delete_button)
        root.addLayout(footer)

    def _make_card(self, parent, title, variable, column):
        box = QGroupBox(title)
        inner = QHBoxLayout(box)
        inner.setContentsMargins(5, 3, 5, 3)
        label = QLabel("—")
        label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        label.setFont(QFont("Microsoft YaHei UI", 13, QFont.Weight.Bold))
        label.setStyleSheet(f"color:{COLOR_NEUTRAL};")
        inner.addWidget(label)
        variable.changed.connect(label.setText)
        if isinstance(parent, QLayout):
            parent.addWidget(box)
        elif parent.layout() is not None:
            parent.layout().addWidget(box)
        self._card_labels[title] = label

    @staticmethod
    def _make_tree(parent, columns, headings, widths):
        layout = QVBoxLayout(parent)
        layout.setContentsMargins(0, 0, 0, 0)
        tree = QTreeWidget(parent)
        tree.setColumnCount(len(columns))
        tree.setHeaderLabels(headings)
        tree.setRootIsDecorated(False)
        tree.setAlternatingRowColors(True)
        tree.setSelectionMode(QTreeWidget.SelectionMode.SingleSelection)
        tree.setSelectionBehavior(QTreeWidget.SelectionBehavior.SelectRows)
        tree.setEditTriggers(QTreeWidget.EditTrigger.NoEditTriggers)
        tree.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        for index, width in enumerate(widths):
            tree.setColumnWidth(index, width)
        tree.header().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        layout.addWidget(tree)
        return tree

    # ====================== 执行链 ======================
    def start_full_check(self):
        """按当前客户端支持清单，顺序执行全部交易系统设置模块。"""
        if self.controller.runner.is_running or self.controller.task_center.is_running:
            show_warning(self, "报告中心", "当前已有任务正在运行，请结束后再执行")
            return

        scripts = get_scripts_config(self.controller.client_id).get("交易系统设置", [])
        if not scripts:
            show_warning(self, "报告中心", "当前客户端没有可执行的交易系统设置模块")
            return

        output_dir = self.controller.settings_output_dir.get().strip()
        if not output_dir:
            show_warning(self, "报告中心", "请先设置交易系统设置的输出目录")
            return

        tasks = []
        base_params = self.controller.collect_params()
        for script in scripts:
            if script.get("exclude_from_batch"):
                continue  # 配置/工具类脚本不参与一键运行全部（如抓取自定义标准）
            tasks.append({
                "category": "交易系统设置",
                "script_name": script["name"],
                "script_path": script["path"],
                "query_key": script.get("query_key", ""),
                "params": dict(base_params),
                "status": self.controller.task_center.ST_PENDING,
            })

        try:
            batch = self.controller.begin_settings_batch(
                "报告中心一键运行", tasks
            )
        except OSError as exc:
            show_error(self, "报告中心", f"无法创建报告批次:\n{exc}")
            return

        self._running_batch = batch
        self._running_run_id = batch["run_id"]
        self.run_button.setEnabled(False)
        self.stop_button.setEnabled(True)
        self.progress_var.set(
            f"批次 {self._running_run_id}：准备执行 0/{len(tasks)}"
        )

        started = self.controller.task_center.start_transient(
            tasks,
            on_complete=self._on_batch_complete,
            on_progress=self._on_batch_progress,
            label="设置完整检查",
            settings_batch=batch,
        )
        if not started:
            # task_center.start_transient 已负责回滚批次，这里只恢复本面板 UI。
            self.run_button.setEnabled(True)
            self.stop_button.setEnabled(False)
            self.progress_var.set("启动失败：当前执行器正忙")
            show_warning(self, "报告中心", "当前执行器正忙，未启动完整检查")

    def stop(self):
        self.controller.task_center.stop()

    def _on_batch_progress(self, completed, total, task):
        ui_call(self._show_batch_progress, completed, total, task)

    def _show_batch_progress(self, completed, total, task):
        self.progress_var.set(
            f"批次 {self._running_run_id}：已完成 {completed}/{total}，"
            f"{task.get('script_name', '')} → {task.get('status', '')}"
        )

    def _on_batch_complete(self, task_records, stopped):
        ui_call(self._finish_batch, task_records, stopped)

    def _finish_batch(self, task_records, stopped):
        run_id = self._running_run_id
        self.run_button.setEnabled(True)
        self.stop_button.setEnabled(False)
        summary = (self._running_batch or {}).get("summary")
        if not summary:
            self.progress_var.set(f"批次 {run_id}：汇总报告生成失败")
            show_error(self, "报告中心", "汇总报告生成失败，请查看运行日志")
            return

        self.controller._log(
            f"[报告中心] 批次完成: {summary['overall_status']} | "
            f"{summary['batch_dir']}"
        )
        self.progress_var.set(
            f"批次 {run_id}：{summary['overall_status']}，"
            f"已生成总TXT、总Excel和批次汇总JSON | "
            f"{summary['batch_dir']}"
        )
        if summary["problems"]:
            self.detail_notebook.setCurrentIndex(1)
        self.controller.show_report_center(auto_clear=False)
        self._running_batch = None

    def on_batch_summary(self, summary, final=False):
        """直接接收本次批次结果，不重新扫描输出目录。"""
        ui_call(self._show_batch_summary, summary, final)

    def _show_batch_summary(self, summary, final=False):
        run_id = summary.get("run_id", "")
        batches = [summary]
        batches.extend(
            item
            for item in self._history_batches
            if item.get("run_id", "") != run_id
        )
        self._render_batch_choices(
            batches[:DEFAULT_BATCH_LIMIT],
            select_run_id=run_id,
        )
        if final:
            self.progress_var.set(
                f"{summary.get('source', '设置检查')}批次 {run_id}："
                f"{summary.get('overall_status', '')} | "
                f"{summary.get('batch_dir', '')}"
            )

    # ====================== 批次展示 ======================
    def refresh_batches(self, select_run_id=None):
        """仅扫描并读取当前输出目录中最新的 20 个批次。"""
        batches = discover_batches(
            self.controller.settings_output_dir.get().strip(),
            limit=DEFAULT_BATCH_LIMIT,
        )
        self._render_batch_choices(batches, select_run_id=select_run_id)

    def _render_batch_choices(self, batches, select_run_id=None):
        """用已取得的批次数据更新下拉框和当前报告。"""
        self._history_batches = list(batches[:DEFAULT_BATCH_LIMIT])
        self._batch_lookup = {}
        values = []
        for summary in self._history_batches:
            run_id = summary.get("run_id", "")
            client_name = get_client_name(summary.get("client_id", "")) or summary.get("client_id", "")
            source = summary.get("source", "未知来源")
            batch_status = summary.get("batch_status", "")
            display = (
                f"{run_id} | {source} | {batch_status} | "
                f"{summary.get('overall_status', '未知')} | {client_name}"
            )
            values.append(display)
            self._batch_lookup[display] = summary
        self.batch_combo.blockSignals(True)
        self.batch_combo.clear()
        self.batch_combo.addItems(values)
        self.batch_combo.blockSignals(False)

        if select_run_id:
            selected = next(
                (value for value in values if value.startswith(f"{select_run_id} |")),
                None,
            )
            if selected:
                self.batch_var.set(selected)
                self._load_summary(self._batch_lookup[selected])
                return

        # 普通刷新（打开报告中心、切换输出目录等）不自动展示历史批次，保持清空
        self.batch_var.set("")
        self._clear_summary()

    def _on_batch_selected(self, *_args):
        summary = self._batch_lookup.get(self.batch_var.get())
        if summary:
            self._load_summary(summary)

    def _update_footer_buttons(self):
        """根据当前是否有选中批次，启用或禁用底部打开按钮。"""
        enabled = bool(self._current_summary)
        if hasattr(self, "open_dir_btn"):
            self.open_dir_btn.setEnabled(enabled)
            self.open_txt_btn.setEnabled(enabled)
            self.open_xlsx_btn.setEnabled(enabled)

    def _load_summary(self, summary):
        self._current_summary = summary
        self._update_footer_buttons()
        totals = summary.get("totals", {})
        self.overall_var.set(summary.get("overall_status", "—"))
        self.module_count_var.set(str(totals.get("模块数", len(summary.get("modules", [])))))
        self.pass_count_var.set(str(totals.get("通过", 0)))
        diff_or_fail = int(totals.get("差异合计", 0) or 0) + int(
            totals.get("执行失败", 0) or 0
        )
        self.diff_count_var.set(str(diff_or_fail))
        review_count = int(totals.get("未验证", 0) or 0)
        self.review_count_var.set(str(review_count))

        self._color_cards(summary.get("overall_status", ""), diff_or_fail, review_count)

        self.module_tree.clear()
        for index, module in enumerate(summary.get("modules", [])):
            conclusion = module.get("conclusion", "")
            tag = self._status_tag(conclusion)
            item = QTreeWidgetItem([
                str(module.get("module", "")),
                str(conclusion),
                str(module.get("total", 0)),
                str(module.get("passed", 0)),
                str(module.get("differences", 0)),
                str(module.get("unverified", 0)),
                str(module.get("disabled", 0)),
                f"{float(module.get('elapsed', 0) or 0):.1f}",
            ])
            item.setData(0, Qt.ItemDataRole.UserRole, index)
            self._apply_tag(item, tag)
            self.module_tree.addTopLevelItem(item)

        self.problem_tree.clear()
        for index, problem in enumerate(summary.get("problems", [])):
            item = QTreeWidgetItem([
                str(problem.get("status", "")),
                str(problem.get("module", "")),
                str(problem.get("name", "")),
                self._display_value(problem.get("expected", "")),
                self._display_value(problem.get("actual", "")),
                str(problem.get("detail", "")),
            ])
            item.setData(0, Qt.ItemDataRole.UserRole, index)
            self._apply_tag(item, self._status_tag(problem.get("status", "")))
            self.problem_tree.addTopLevelItem(item)

    @staticmethod
    def _apply_tag(item, tag):
        color = _TAG_COLORS.get(tag)
        if not color:
            return
        brush = QBrush(QColor(color))
        for column in range(item.columnCount()):
            item.setForeground(column, brush)

    def clear_view(self):
        """清空当前展示的批次总结（保留历史下拉列表）。"""
        self._clear_summary()

    def _clear_summary(self):
        self._current_summary = None
        self._update_footer_buttons()
        for variable in (
            self.overall_var,
            self.module_count_var,
            self.pass_count_var,
            self.diff_count_var,
            self.review_count_var,
        ):
            variable.set("—" if variable is self.overall_var else "0")
        for label in self._card_labels.values():
            label.setStyleSheet(f"color:{COLOR_NEUTRAL};")
        self._card_labels["通过项"].setStyleSheet(f"color:{COLOR_PASS};")
        if getattr(self, "batch_combo", None) is not None:
            self.batch_var.set("")
        self.module_tree.clear()
        self.problem_tree.clear()

    def _color_cards(self, overall_status, diff_or_fail, review_count):
        """按结论与计数给卡片数值设置语义色。"""
        overall_color = {
            OVERALL_PASS: COLOR_PASS,
            OVERALL_REVIEW: COLOR_REVIEW,
            OVERALL_FAIL: COLOR_FAIL,
            OVERALL_RUNNING: COLOR_RUNNING,
        }.get(overall_status, COLOR_NEUTRAL)
        self._card_labels["总体结论"].setStyleSheet(f"color:{overall_color};")
        self._card_labels["通过项"].setStyleSheet(f"color:{COLOR_PASS};")
        self._card_labels["差异/失败"].setStyleSheet(
            f"color:{COLOR_FAIL if diff_or_fail else COLOR_PASS};"
        )
        self._card_labels["待复核"].setStyleSheet(
            f"color:{COLOR_REVIEW if review_count else COLOR_PASS};"
        )

    @staticmethod
    def _status_tag(status):
        if status in (OVERALL_FAIL, "差异", "新增", "冲突", "执行失败"):
            return "fail"
        if status in (OVERALL_REVIEW, "未验证"):
            return "review"
        return "pass"

    @staticmethod
    def _display_value(value):
        if isinstance(value, (dict, list, tuple)):
            return json.dumps(value, ensure_ascii=False, default=str)
        return str(value)

    # ====================== 文件/目录操作 ======================
    def open_batch_dir(self):
        if self._current_summary:
            batch_dir = self._current_summary.get("batch_dir", "")
            if batch_dir:
                target = Path(batch_dir)
                # 目录不存在时自动创建，避免用户看到"不存在"警告
                if not target.exists():
                    try:
                        target.mkdir(parents=True, exist_ok=True)
                    except OSError as exc:
                        show_error(self, "报告中心", f"无法创建目录:\n{exc}")
                        return
            self._open_path(batch_dir)

    def delete_selected_batch(self):
        """二次确认后，将当前批次目录整体移动到 Windows 回收站。"""
        summary = self._current_summary
        if not summary:
            show_warning(self, "报告中心", "请先选择一个历史批次")
            return
        if summary.get("batch_status") == "运行中":
            show_warning(self, "报告中心", "当前批次仍在运行，不能删除")
            return
        runner = getattr(self.controller, "runner", None)
        task_center = getattr(self.controller, "task_center", None)
        if (runner is not None and runner.is_running) or (task_center is not None and task_center.is_running):
            show_warning(self, "报告中心", "当前有任务正在运行，不能删除批次")
            return

        run_id = str(summary.get("run_id", ""))
        try:
            target = validate_batch_directory(
                summary.get("batch_dir", ""),
                self.controller.settings_output_dir.get().strip(),
                run_id,
            )
        except (OSError, ValueError) as exc:
            show_error(self, "报告中心", f"批次路径校验失败:\n{exc}")
            return

        confirmed = ask_yes_no(
            self,
            "删除选中批次",
            "确定要将以下批次移入 Windows 回收站吗？\n\n"
            f"批次号: {run_id}\n"
            f"运行来源: {summary.get('source', '未知')}\n"
            f"生成时间: {summary.get('generated_at', '')}\n"
            f"目录: {target}\n\n"
            "该操作会移动整个批次目录，可从回收站恢复。",
        )
        if not confirmed:
            return

        try:
            move_directory_to_recycle_bin(target)
        except (OSError, subprocess.SubprocessError) as exc:
            show_error(self, "报告中心", f"移入回收站失败:\n{exc}")
            return

        self.controller._log(f"[报告中心] 已移入回收站: {target}")
        self.progress_var.set(f"批次 {run_id} 已移入回收站")
        self._current_summary = None
        self._clear_summary()
        self.refresh_batches()
        show_info(self, "报告中心", f"批次 {run_id} 已移入回收站")

    def _open_current_path(self, key):
        if self._current_summary:
            self._open_path(self._current_summary.get(key, ""))

    def _open_selected_module_report(self, *_args):
        selection = self.module_tree.selectedItems()
        if not selection or not self._current_summary:
            return
        index = selection[0].data(0, Qt.ItemDataRole.UserRole)
        modules = self._current_summary.get("modules", [])
        try:
            index = int(index)
        except (TypeError, ValueError):
            return
        if 0 <= index < len(modules):
            self._open_path(modules[index].get("report_path", ""))

    def _open_selected_problem_report(self, *_args):
        selection = self.problem_tree.selectedItems()
        if not selection or not self._current_summary:
            return
        index = selection[0].data(0, Qt.ItemDataRole.UserRole)
        problems = self._current_summary.get("problems", [])
        try:
            index = int(index)
        except (TypeError, ValueError):
            return
        if 0 <= index < len(problems):
            self._open_path(problems[index].get("report_path", ""))

    @staticmethod
    def _open_path(path):
        if not path:
            return
        target = Path(path)
        if not target.exists():
            show_warning(None, "报告中心", f"文件或目录不存在:\n{path}")
            return
        try:
            open_path(target)
        except OSError as exc:
            show_error(None, "报告中心", f"无法打开:\n{exc}")
