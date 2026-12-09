# -*- coding: utf-8 -*-
"""
定时任务面板 - 添加/编辑定时任务对话框（PySide6 版）
"""
import os as _os
import json
import datetime

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSpinBox,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from config import get_scripts_config, get_client_name, CATEGORIES
from engine.scheduler import compute_next_run, format_schedule_desc
from gui.qt_compat import (
    BooleanVar,
    IntVar,
    StringVar,
    ChineseDialog,
    ask_yes_no,
    show_warning,
)

WEEKDAY_NAMES = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
SCHEDULE_TYPES = (("once", "一次"), ("daily", "每天"), ("weekly", "每周"), ("monthly", "每月"))


def _row_widget(layout):
    """把水平/垂直布局包成 Widget，方便作为子控件加入父布局。"""
    widget = QWidget()
    widget.setLayout(layout)
    return widget


class _ScriptCard(QFrame):
    """脚本卡片：点击整张卡片（含内部文字）即选中。"""

    clicked = Signal()

    def __init__(self, index, parent=None):
        super().__init__(parent)
        self.index = index
        self.setFrameShape(QFrame.Shape.Box)
        self.setLineWidth(1)
        self.setStyleSheet("background-color:#ffffff;")
        inner = QVBoxLayout(self)
        inner.setContentsMargins(4, 3, 4, 3)
        inner.setSpacing(1)

    def add_text(self, text, color=None, size=9, bold=False):
        label = QLabel(text)
        label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        font = QFont()
        font.setPointSize(size)
        font.setBold(bold)
        label.setFont(font)
        if color:
            label.setStyleSheet(f"color:{color};")
        self.layout().addWidget(label)
        return label

    def set_selected(self, selected):
        if selected:
            self.setStyleSheet("background-color:#dbeafe; border:2px solid #0078d4;")
        else:
            self.setStyleSheet("background-color:#ffffff; border:1px solid #cccccc;")

    def mousePressEvent(self, event):
        self.clicked.emit()
        super().mousePressEvent(event)


class AddSchedDialog(ChineseDialog):
    """添加/编辑定时任务对话框；existing_data 不为 None 时进入编辑模式并预填所有字段。"""

    def __init__(self, parent, groups, gui, client_id=None, title=None, existing_data=None):
        self.groups = groups or []
        self.gui = gui
        self.client_id = client_id
        self.existing_data = existing_data
        self.is_edit = existing_data is not None
        self.result_data = None
        self._wd_vars = {}
        self._card_frames = []
        self._all_scripts = []
        self._selected_idx = None
        self._group_current = ""
        self._group_previous = ""
        super().__init__(parent, title=title or ("编辑定时任务" if self.is_edit else "添加定时任务"))
        self._build_ui()
        self.resize(450, 320) if self.is_edit else self.resize(580, 600)
        self._center_on_parent()

    def _center_on_parent(self):
        """居中显示"""
        try:
            parent = self.parentWidget()
            if parent is None:
                return
            parent_center = parent.frameGeometry().center()
            frame = self.frameGeometry()
            frame.moveCenter(parent_center)
            self.move(frame.topLeft())
        except Exception:
            pass

    def _build_ui(self):
        content = QWidget(self)
        root = QVBoxLayout(content)
        root.setContentsMargins(12, 8, 12, 0)
        root.setSpacing(4)

        ed = self.existing_data or {}
        sched_type = ed.get("schedule_type", "daily")
        time_str = ed.get("time", "09:00")
        try:
            init_hour, init_min = time_str.split(":", 1)
        except ValueError:
            init_hour, init_min = "09", "00"
        init_cat = ed.get("category", "")
        init_name = ed.get("name", "")
        init_date = ed.get("scheduled_date", datetime.datetime.now().strftime("%Y-%m-%d"))
        init_weekdays = ed.get("weekdays", [0, 1, 2, 3, 4])
        init_month_day = ed.get("month_day", 1)

        # === 任务信息 ===
        info_box = QGroupBox("任务信息")
        info_layout = QVBoxLayout(info_box)
        info_layout.setContentsMargins(8, 6, 8, 6)
        info_layout.addWidget(QLabel("任务名称:"))
        self.name_var = StringVar(value=init_name)
        self.name_entry = QLineEdit(init_name)
        self.name_entry.textChanged.connect(self.name_var.set)
        info_layout.addWidget(self.name_entry)

        # 编辑模式：显示只读的当前目标信息
        if self.is_edit and ed.get("target_type") == "script":
            info = QLabel(f"目标脚本: {ed.get('script_name', '')}")
            info.setObjectName("hintLabel")
            info_layout.addWidget(info)
        elif self.is_edit and ed.get("target_type") == "group":
            info = QLabel(f"目标编队: {ed.get('group_name', '')}")
            info.setObjectName("hintLabel")
            info_layout.addWidget(info)
            _g = next((x for x in self.groups if x.get("name") == ed.get("group_name", "")), None)
            _gid = (_g or {}).get("client_id") or ""
            if _gid and _gid != self.client_id:
                warn = QLabel(
                    f"注意：该编队属于客户端「{get_client_name(_gid) or _gid}」，"
                    f"与当前客户端（{get_client_name(self.client_id) or self.client_id}）不同。"
                )
                warn.setWordWrap(True)
                warn.setObjectName("errorLabel")
                info_layout.addWidget(warn)
        root.addWidget(info_box)

        # === 目标设置（仅添加模式） ===
        if not self.is_edit:
            target_box = QGroupBox("目标设置")
            target_layout = QVBoxLayout(target_box)
            target_layout.setContentsMargins(8, 6, 8, 6)

            type_row = QHBoxLayout()
            type_row.addWidget(QLabel("目标类型:"))
            self.target_type = StringVar(value="script")
            self.script_radio = QRadioButton("单个脚本")
            self.group_radio = QRadioButton("任务编队")
            self.script_radio.setChecked(True)
            self.script_radio.toggled.connect(
                lambda checked: checked and self.target_type.set("script")
            )
            self.group_radio.toggled.connect(
                lambda checked: checked and self.target_type.set("group")
            )
            self.script_radio.toggled.connect(self._on_target_change)
            self.group_radio.toggled.connect(self._on_target_change)
            type_row.addWidget(self.script_radio)
            type_row.addWidget(self.group_radio)
            type_row.addStretch(1)
            target_layout.addWidget(_row_widget(type_row))

            cats = [c for c in CATEGORIES if get_scripts_config(self.client_id).get(c)]
            self.cat_var = StringVar(value=init_cat or (CATEGORIES[0] if CATEGORIES else ""))
            cat_row = QHBoxLayout()
            cat_row.addWidget(QLabel("分类:"))
            self.cat_combo = QComboBox()
            self.cat_combo.addItems(cats)
            if cats and not init_cat:
                self.cat_combo.setCurrentIndex(0)
                self.cat_var.set(cats[0])
            elif init_cat in cats:
                self.cat_combo.setCurrentText(init_cat)
            self.cat_combo.currentTextChanged.connect(self.cat_var.set)
            self.cat_combo.currentIndexChanged.connect(self._on_cat_change)
            cat_row.addWidget(self.cat_combo, 1)
            self.cat_row = _row_widget(cat_row)
            target_layout.addWidget(self.cat_row)

            # 编队选择：默认只显示当前客户端 + 通用编队，可勾选「全部」查看其它客户端
            grp_row = QHBoxLayout()
            grp_row.addWidget(QLabel("编队:"))
            self.group_show_all = BooleanVar(value=False)
            self.group_var = StringVar()
            self.group_combo = QComboBox()
            self.show_all_check = QCheckBox("全部")
            self.show_all_check.setChecked(False)
            self.show_all_check.toggled.connect(self.group_show_all.set)
            self.show_all_check.toggled.connect(self._on_group_show_all)
            self.group_combo.currentTextChanged.connect(self.group_var.set)
            self.group_combo.currentIndexChanged.connect(self._on_group_change)
            grp_row.addWidget(self.group_combo, 1)
            grp_row.addWidget(self.show_all_check)
            self.grp_row = _row_widget(grp_row)
            target_layout.addWidget(self.grp_row)
            self._refresh_group_options()
            self.grp_row.setVisible(False)
            root.addWidget(target_box)

            # === 脚本选择 ===
            self.sc_box = QGroupBox("选择脚本")
            sc_layout = QVBoxLayout(self.sc_box)
            sc_layout.setContentsMargins(8, 6, 8, 6)
            self.card_scroll = QScrollArea()
            self.card_scroll.setWidgetResizable(True)
            self.card_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            self.card_inner = QWidget()
            self.card_grid = QGridLayout(self.card_inner)
            self.card_grid.setAlignment(Qt.AlignmentFlag.AlignTop)
            self.card_scroll.setWidget(self.card_inner)
            sc_layout.addWidget(self.card_scroll)
            root.addWidget(self.sc_box)
            self.sched_type = StringVar(value="daily")
            self._fill_scripts()
        else:
            self.sched_type = StringVar(value=sched_type)

        # === 定时配置 ===
        sch_box = QGroupBox("定时配置")
        sch_layout = QVBoxLayout(sch_box)
        sch_layout.setContentsMargins(8, 6, 8, 6)

        sched_row = QHBoxLayout()
        sched_row.addWidget(QLabel("方式:"))
        self.sched_radios = {}
        for key, label in SCHEDULE_TYPES:
            radio = QRadioButton(label)
            radio.setChecked(key == sched_type)
            radio.toggled.connect(
                lambda checked, k=key: checked and self._set_sched_type(k)
            )
            self.sched_radios[key] = radio
            sched_row.addWidget(radio)
        sched_row.addStretch(1)
        sch_layout.addWidget(_row_widget(sched_row))

        time_row = QHBoxLayout()
        time_row.addWidget(QLabel("时间:"))
        self.hour_var = StringVar(value=init_hour)
        self.min_var = StringVar(value=init_min)
        self.hour_spin = QSpinBox()
        self.hour_spin.setRange(0, 23)
        try:
            self.hour_spin.setValue(int(init_hour))
        except (TypeError, ValueError):
            self.hour_spin.setValue(9)
        self.hour_spin.valueChanged.connect(
            lambda value: self.hour_var.set(str(value).zfill(2))
        )
        self.min_spin = QSpinBox()
        self.min_spin.setRange(0, 59)
        try:
            self.min_spin.setValue(int(init_min))
        except (TypeError, ValueError):
            self.min_spin.setValue(0)
        self.min_spin.valueChanged.connect(
            lambda value: self.min_var.set(str(value).zfill(2))
        )
        time_row.addWidget(self.hour_spin)
        time_row.addWidget(QLabel(":"))
        time_row.addWidget(self.min_spin)
        time_row.addStretch(1)
        sch_layout.addWidget(_row_widget(time_row))

        # 一次：执行日期
        date_row = QHBoxLayout()
        date_row.addWidget(QLabel("执行日期:"))
        self.date_var = StringVar(value=init_date)
        self.date_edit = QLineEdit(init_date)
        self.date_edit.setFixedWidth(120)
        self.date_edit.textChanged.connect(self.date_var.set)
        date_row.addWidget(self.date_edit)
        date_row.addStretch(1)
        self.df = _row_widget(date_row)
        sch_layout.addWidget(self.df)

        # 每周：星期多选
        week_row = QHBoxLayout()
        for index, name in enumerate(WEEKDAY_NAMES):
            var = BooleanVar(value=(index in init_weekdays))
            self._wd_vars[index] = var
            check = QCheckBox(name)
            check.setChecked(var.get())
            check.toggled.connect(var.set)
            week_row.addWidget(check)
        week_row.addStretch(1)
        self.wf = _row_widget(week_row)
        sch_layout.addWidget(self.wf)

        # 每月：第几天
        month_row = QHBoxLayout()
        month_row.addWidget(QLabel("每月第"))
        self.md_var = IntVar(value=init_month_day)
        self.md_spin = QSpinBox()
        self.md_spin.setRange(1, 28)
        self.md_spin.setValue(max(1, min(28, int(init_month_day or 1))))
        self.md_spin.valueChanged.connect(self.md_var.set)
        month_row.addWidget(self.md_spin)
        month_row.addWidget(QLabel("天"))
        month_row.addStretch(1)
        self.mf = _row_widget(month_row)
        sch_layout.addWidget(self.mf)

        root.addWidget(sch_box)
        root.addStretch(1)
        self.add_widget(content)
        self._on_sched_change()

    # ---------------- 对话框按钮 ----------------
    def accept(self):
        """只有校验通过才接受对话框，并写入 result_data。"""
        if not self.validate():
            return
        super().accept()

    # ---------------- 目标选择 ----------------
    def _on_target_change(self, *_args):
        if self.target_type.get() == "script":
            self.cat_row.setVisible(True)
            self.grp_row.setVisible(False)
            self.sc_box.setTitle("选择脚本")
            self._fill_scripts()
        else:
            self.cat_row.setVisible(False)
            self.grp_row.setVisible(True)
            self.sc_box.setTitle("")
            self._fill_group_scripts()

    def _on_cat_change(self, *_args):
        self._fill_scripts()

    def _on_group_change(self, *_args):
        new_name = self.group_combo.currentText()
        if new_name != self._group_current:
            self._group_previous = self._group_current
            self._group_current = new_name
        if self.target_type.get() == "group":
            self._fill_group_scripts()

    def _visible_groups(self):
        """按当前客户端过滤编队：client_id 为空（通用编队）或等于当前客户端；「全部」时返回全部。"""
        if self.group_show_all.get():
            return self.groups
        cid = self.client_id
        return [g for g in self.groups if not g.get("client_id") or g.get("client_id") == cid]

    def _on_group_show_all(self, *_args):
        self._refresh_group_options()

    def _refresh_group_options(self):
        """刷新编队下拉选项并同步卡片（保持当前选择；不可见时回退到第一项或清空）"""
        visible = self._visible_groups()
        gnames = [g["name"] for g in visible]
        cur = self.group_var.get()
        target = cur if cur in gnames else (gnames[0] if gnames else "")
        self.group_combo.blockSignals(True)
        self.group_combo.clear()
        self.group_combo.addItems(gnames)
        self.group_combo.setCurrentText(target)
        self.group_combo.blockSignals(False)
        self.group_var.set(target)
        self._group_current = target
        self._group_previous = target
        self._fill_group_scripts()

    def _restore_group_selection(self):
        """拒绝跨客户端编队后，恢复用户上一次的编队选择。"""
        target = self._group_previous or ""
        self.group_combo.blockSignals(True)
        self.group_combo.setCurrentText(target)
        self.group_combo.blockSignals(False)
        self.group_var.set(target)
        self._group_current = target
        self._fill_group_scripts()

    def _clear_cards(self):
        for card, _data in self._card_frames:
            try:
                card.hide()
                card.setParent(None)
                card.deleteLater()
            except Exception:
                pass
        self._card_frames = []
        self._all_scripts = []

    def _fill_group_scripts(self):
        """用选中编队的任务填充卡片网格"""
        if not hasattr(self, "card_inner"):
            return
        self._clear_cards()
        self._selected_idx = -1
        group_name = self.group_var.get()
        group = next((g for g in self.groups if g.get("name") == group_name), None) if group_name else None
        tasks = group.get("tasks", []) if group else []
        self._all_scripts = tasks
        for index, task in enumerate(tasks):
            card = _ScriptCard(index, self.card_inner)
            row, col = divmod(index, 2)
            self.card_grid.addWidget(card, row, col)
            self.card_grid.setColumnStretch(col, 1)
            card.add_text(f"#{index + 1}", color="#0078d4", size=8)
            card.add_text(task.get("script_name", "") or "未知脚本", size=9)
            if task.get("category", ""):
                card.add_text(task["category"], color="gray", size=7)
            self._card_frames.append((card, task))
        self._filter_scripts()

    def _filter_scripts(self):
        """显示全部卡片并调整组件高度"""
        visible = len(self._card_frames)
        self.card_scroll.setFixedHeight(min(180, max(80, max(2, (visible + 1) // 2) * 50)))

    def _fill_scripts(self):
        if not hasattr(self, "card_inner"):
            return
        self._clear_cards()
        self._selected_idx = None
        cat = self.cat_var.get()
        self._all_scripts = list(get_scripts_config(self.client_id).get(cat, []))
        for index, script in enumerate(self._all_scripts):
            card = _ScriptCard(index, self.card_inner)
            card.clicked.connect(lambda checked=False, i=index: self._on_card_click(i))
            row, col = divmod(index, 2)
            self.card_grid.addWidget(card, row, col)
            self.card_grid.setColumnStretch(col, 1)
            name = script["name"]
            num = name.split(".")[0] if "." in name else str(index + 1)
            card.add_text(f"#{num}", color="#1d3cc7", size=8)
            card.add_text(name.split(".", 1)[-1].strip() if "." in name else name, size=9)
            self._card_frames.append((card, script))
        self._apply_card_selection()

    def _on_card_click(self, index):
        """点击卡片时高亮选中状态（蓝色背景+加粗边框）"""
        self._selected_idx = index if index != self._selected_idx else None
        self._apply_card_selection()

    def _apply_card_selection(self):
        for index, (card, _data) in enumerate(self._card_frames):
            card.set_selected(index == self._selected_idx)

    # ---------------- 定时配置 ----------------
    def _set_sched_type(self, key):
        self.sched_type.set(key)
        self._on_sched_change()

    def _on_sched_change(self):
        st = self.sched_type.get()
        self.df.setVisible(st == "once")
        self.wf.setVisible(st == "weekly")
        self.mf.setVisible(st == "monthly")

    # ---------------- 校验 ----------------
    def validate(self):
        self.result_data = None
        name = self.name_var.get().strip()
        if not name:
            show_warning(self, "提示", "请输入任务名称")
            return False
        import datetime as _dt

        st = self.sched_type.get()
        if st == "once":
            try:
                _dt.datetime.strptime(self.date_var.get(), "%Y-%m-%d")
            except ValueError:
                show_warning(self, "提示", "日期格式错误")
                return False
        if st == "weekly" and not any(v.get() for v in self._wd_vars.values()):
            show_warning(self, "提示", "请至少选择一天")
            return False
        self.result_data = {
            "name": name,
            "time": str(max(0, min(23, int(self.hour_var.get() or 0)))).zfill(2)
            + ":"
            + str(max(0, min(59, int(self.min_var.get() or 0)))).zfill(2),
            "schedule_type": st,
            "scheduled_date": self.date_var.get() if st == "once" else "",
            "weekdays": sorted([k for k, v in self._wd_vars.items() if v.get()]) if st == "weekly" else [],
            "month_day": max(1, min(28, self.md_var.get())) if st == "monthly" else 1,
        }
        if self.is_edit:
            # 编辑模式：复用原有目标设置
            ed = self.existing_data
            self.result_data["target_type"] = ed.get("target_type", "script")
            if ed.get("target_type") == "script":
                self.result_data["script_name"] = ed.get("script_name", "")
                self.result_data["script_path"] = ed.get("script_path", "")
                self.result_data["query_key"] = ed.get("query_key", "")
                self.result_data["category"] = ed.get("category", "")
                self.result_data["params"] = ed.get("params", {})
            else:
                self.result_data["group_name"] = ed.get("group_name", "")
        elif self.target_type.get() == "script":
            if self._selected_idx is None:
                show_warning(self, "提示", "请选择一个脚本")
                return False
            if self._selected_idx >= len(self._all_scripts):
                show_warning(self, "提示", "脚本索引无效，请重新选择")
                return False
            script = self._all_scripts[self._selected_idx]
            self.result_data["target_type"] = "script"
            self.result_data["script_name"] = script["name"]
            self.result_data["script_path"] = script["path"]
            self.result_data["query_key"] = script.get("query_key", "")
            self.result_data["category"] = self.cat_var.get()
            self.result_data["params"] = self._snapshot_params()
        else:
            gn = self.group_var.get()
            if not gn:
                show_warning(self, "提示", "请选择一个任务编队")
                return False
            group = next((x for x in self.groups if x.get("name") == gn), None)
            gid = (group or {}).get("client_id") or ""
            if gid and gid != self.client_id:
                cur_name = get_client_name(self.client_id) or self.client_id or "未设置"
                confirmed = ask_yes_no(
                    self,
                    "提示",
                    f"编队「{gn}」属于客户端「{get_client_name(gid) or gid}」，\n"
                    f"而当前客户端是「{cur_name}」。\n\n"
                    f"定时执行将按当前客户端的运行环境启动脚本，部分脚本可能不适用或被跳过。\n仍要选择吗？",
                )
                if not confirmed:
                    self._restore_group_selection()
                    self.result_data = None
                    return False
            self.result_data["target_type"] = "group"
            self.result_data["group_name"] = gn
        return True

    def _snapshot_params(self):
        if hasattr(self, "gui") and hasattr(self.gui, "collect_params"):
            return self.gui.collect_params()
        return {}


class SchedulerPanel(QWidget):
    """定时任务标签页：任务列表 + 添加/编辑/删除/启停。"""

    def __init__(self, parent, controller):
        super().__init__(parent)
        layout = parent.layout() if parent is not None else None
        if layout is not None:
            layout.addWidget(self)
        self.controller = controller
        self.gui = controller.gui
        self.scheduler = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(4)

        tool_layout = QHBoxLayout()
        self.count_label = QLabel("共 0 个任务")
        self.count_label.setObjectName("hintLabel")
        tool_layout.addWidget(self.count_label)
        tool_layout.addStretch(1)
        self.refresh_button = QPushButton("刷新")
        self.refresh_button.setFixedWidth(64)
        self.refresh_button.clicked.connect(self._on_refresh)
        self.add_button = QPushButton("添加定时任务")
        self.add_button.setFixedWidth(100)
        self.add_button.clicked.connect(self._on_add)
        tool_layout.addWidget(self.refresh_button)
        tool_layout.addWidget(self.add_button)
        root.addLayout(tool_layout)

        self.tree = QTreeWidget()
        self.tree.setColumnCount(8)
        self.tree.setHeaderLabels(
            ["ID", "任务名称", "目标", "定时方式", "下次执行", "上次执行", "状态", "启用"]
        )
        self.tree.setRootIsDecorated(False)
        self.tree.setAlternatingRowColors(True)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        widths = (40, 90, 120, 120, 120, 120, 70, 50)
        for index, width in enumerate(widths):
            self.tree.setColumnWidth(index, width)
        self.tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        self.tree.header().setSectionResizeMode(6, QHeaderView.ResizeMode.Fixed)
        self.tree.header().setSectionResizeMode(7, QHeaderView.ResizeMode.Fixed)
        self.tree.itemDoubleClicked.connect(self._on_double_click)
        self.tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._on_context_menu)
        root.addWidget(self.tree, 1)

        self._context_menu = QMenu(self)
        self._menu_edit = self._context_menu.addAction("编辑")
        self._menu_toggle = self._context_menu.addAction("启用/停用")
        self._menu_delete = self._context_menu.addAction("删除")

        btn_layout = QHBoxLayout()
        self.toggle_button = QPushButton("启用/禁用")
        self.toggle_button.setFixedWidth(88)
        self.toggle_button.clicked.connect(self._on_toggle)
        self.edit_button = QPushButton("编辑")
        self.edit_button.setFixedWidth(64)
        self.edit_button.clicked.connect(self._on_edit)
        self.delete_button = QPushButton("删除")
        self.delete_button.setFixedWidth(64)
        self.delete_button.clicked.connect(self._on_delete)
        btn_layout.addWidget(self.toggle_button)
        btn_layout.addWidget(self.edit_button)
        btn_layout.addWidget(self.delete_button)
        btn_layout.addStretch(1)
        root.addLayout(btn_layout)

    def bind_scheduler(self, scheduler):
        self.scheduler = scheduler
        scheduler.bind_view(self)
        self._refresh()

    def _refresh(self):
        if not self.scheduler:
            return
        self.tree.clear()
        for index, task in enumerate(self.scheduler.tasks, 1):
            tid = task.get("id", 0)
            enabled = task.get("enabled", False)
            status = task.get("status", "")
            tag = (
                "running" if status == "运行中"
                else ("success" if status in ("已完成", "等待") and enabled
                      else ("disabled" if not enabled else ""))
            )
            target = task.get("script_name", "") or task.get("group_name", "")
            if task.get("target_type") == "group":
                target = "[编队] " + target
            schedule = format_schedule_desc(task)
            next_run = task.get("next_run", "")
            last_run = task.get("last_run", "") or "-"
            enabled_text = "是" if enabled else "否"
            values = (index, task.get("name", ""), target, schedule, next_run, last_run, status, enabled_text)
            item = QTreeWidgetItem([str(value) for value in values])
            item.setData(0, Qt.ItemDataRole.UserRole, tid)
            color = {"running": "#0000ff", "success": "#008000", "disabled": "#808080"}.get(tag)
            if color:
                for column in range(len(values)):
                    item.setForeground(column, QBrush(QColor(color)))
            self.tree.addTopLevelItem(item)
        self.count_label.setText(f"共 {len(self.scheduler.tasks)} 个任务")

    def _selected_task_id(self):
        item = self.tree.currentItem()
        if item is None:
            return None
        value = item.data(0, Qt.ItemDataRole.UserRole)
        if value is None:
            return None
        try:
            return int(value)
        except (TypeError, ValueError):
            return None

    def _on_add(self):
        if not self.scheduler:
            return
        groups = self._load_groups()
        dialog = AddSchedDialog(self, groups, gui=self.gui, client_id=self.gui.client_id, title="添加定时任务")
        dialog.exec()
        if dialog.result_data:
            self.scheduler.add_task(dialog.result_data)
            self._refresh()
            self.gui._log("[定时任务] 已添加: " + dialog.result_data["name"])

    def _load_groups(self):
        """加载任务编队列表"""
        groups = []
        path = _os.path.normpath(_os.path.join(self.gui.data_dir, "task_groups.json"))
        if _os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as handle:
                    data = json.load(handle)
                groups = data if isinstance(data, list) else data.get("groups", [])
            except Exception:
                groups = []
        return groups

    def _on_double_click(self, *_args):
        """双击行直接打开编辑对话框"""
        self._on_edit()

    def _on_context_menu(self, position):
        """右键弹出菜单"""
        item = self.tree.itemAt(position)
        if item is None:
            return
        self.tree.setCurrentItem(item)
        chosen = self._context_menu.exec(self.tree.viewport().mapToGlobal(position))
        if chosen == self._menu_edit:
            self._on_edit()
        elif chosen == self._menu_toggle:
            self._on_toggle()
        elif chosen == self._menu_delete:
            self._on_delete()

    def _on_edit(self):
        """打开完整编辑对话框，支持修改名称、定时方式、时间、星期/月日等"""
        task_id = self._selected_task_id()
        if task_id is None:
            show_warning(self, "提示", "请先选择一个定时任务")
            return
        task = self.scheduler.get_task(task_id)
        if not task or not task.get("id"):
            show_warning(self, "提示", "未找到该任务数据")
            return
        groups = self._load_groups()
        dialog = AddSchedDialog(
            self, groups, gui=self.gui, client_id=self.gui.client_id,
            title="编辑定时任务", existing_data=task,
        )
        dialog.exec()
        if dialog.result_data:
            updates = {
                "name": dialog.result_data["name"],
                "time": dialog.result_data["time"],
                "schedule_type": dialog.result_data["schedule_type"],
                "scheduled_date": dialog.result_data.get("scheduled_date", ""),
                "weekdays": dialog.result_data.get("weekdays", []),
                "month_day": dialog.result_data.get("month_day", 1),
            }
            self.scheduler.update_task(task_id, updates)
            self._refresh()
            self.gui._log("[定时任务] 已更新: " + dialog.result_data["name"])

    def _on_delete(self):
        task_id = self._selected_task_id()
        if task_id is None:
            show_warning(self, "提示", "请先选择一个定时任务")
            return
        task = self.scheduler.get_task(task_id)
        if not task or not ask_yes_no(self, "确认", "确定删除定时任务「" + task.get("name", "") + "」？"):
            return
        self.scheduler.delete_task(task_id)
        self._refresh()
        self.gui._log("[定时任务] 已删除: " + task.get("name", ""))

    def _on_toggle(self):
        task_id = self._selected_task_id()
        if task_id is None:
            show_warning(self, "提示", "请先选择一个定时任务")
            return
        enabled = self.scheduler.toggle_enabled(task_id)
        self._refresh()
        task = self.scheduler.get_task(task_id)
        self.gui._log("[定时任务] " + ("启用" if enabled else "禁用") + ": " + task.get("name", ""))

    def _on_refresh(self):
        self._refresh()
        self.gui._log("[定时任务] 已刷新")
