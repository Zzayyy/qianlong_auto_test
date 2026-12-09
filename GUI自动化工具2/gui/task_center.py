# -*- coding: utf-8 -*-
"""任务中心：可编排一组脚本按固定顺序自动执行（PySide6 版）

功能：
  - 把「当前分类」中已选中的脚本加入任务队列（带参数快照）
  - 任务队列支持上移 / 下移 / 删除 / 清空
  - 一键「开始顺序执行」，引擎逐个脚本串行执行
  - 执行中可「停止」（停止当前并中止后续任务）
  - 停止后可「继续执行」：从第一个未完成任务（已停止/等待）恢复执行
  - 队列持久化到 data/task_center.json，重启后保留
  - 编队（分组）功能：
      * 把当前队列保存为命名编队（保存为编队）
      * 选中编队即载入其脚本到下方队列，直接编辑（增/删/改/排序）
      * 「更新编队」把对队列的改动存回该编队
      * 「追加编队」把另一编队接在当前队列后（串联多个编队）
      * 「删除编队」删除选中的编队
  - 编队列表持久化到 data/task_groups.json

说明：
  TaskCenter 通过调用方注入的 controller 引用 AutomationGUI 的能力：
    - controller.collect_params(): 返回当前界面参数 dict
    - controller._get_selected_script(): 返回左侧列表当前选中的脚本
    - controller.gui:               用于调用 _log / _set_status / history
"""

import os
import json

from PySide6.QtCore import QEvent, QPoint, Qt
from PySide6.QtGui import QAction, QBrush, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QMenu,
    QPushButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from gui.icons import icon
from gui.qt_compat import (
    BooleanVar,
    ChineseDialog,
    ask_string,
    ask_yes_no,
    show_error,
    show_info,
    show_warning,
    ui_call,
)
from gui.history import (
    STATUS_SUCCESS,
    STATUS_FAILED,
    STATUS_ERROR,
    STATUS_STOPPED,
)
from config import (
    MODULE_GROUPS,
    get_scripts_config,
    get_client_name,
    script_needs_excel,
)

# 编队下拉中的占位项：表示当前队列是用户临时编排，未归入任何编队
GROUP_PLACEHOLDER = "（自定义队列）"

_INDICATOR_BLUE = "background-color: #0078d4;"


class GroupPicker(ChineseDialog):
    """模态选择框：从编队列表中挑选一个（用于「追加编队」）"""

    def __init__(self, parent, groups, title=None):
        super().__init__(parent, title=title or "选择编队")
        self.groups = groups
        self.result = None
        self.list_widget = QListWidget(self)
        self.list_widget.addItems([g["name"] for g in groups])
        if groups:
            self.list_widget.setCurrentRow(0)
        self.add_widget(self.list_widget)
        self.accepted.connect(self._on_accepted)
        self.resize(320, 240)

    def _on_accepted(self):
        item = self.list_widget.currentItem()
        if item is not None:
            self.result = item.text()


class SaveGroupDialog(ChineseDialog):
    """保存编队对话框：名称 + 可选「设为通用编队（所有客户端可见）」。

    result_name：去除首尾空格后的编队名（取消时为 None）
    result_universal：是否设为通用编队（True 时 client_id 存空，所有客户端可见）
    """

    def __init__(self, parent, title="保存为编队"):
        super().__init__(parent, title=title)
        self.result_name = None
        self.result_universal = False

        form = QWidget(self)
        form_layout = QHBoxLayout(form)
        form_layout.setContentsMargins(0, 0, 0, 0)
        form_layout.addWidget(QLabel("编队名称:", form))
        self.name_entry = QLineEdit(form)
        form_layout.addWidget(self.name_entry, 1)
        self.add_widget(form)

        self.universal_check = QCheckBox("设为通用编队（所有客户端可见）", self)
        self.add_widget(self.universal_check)

        self.name_entry.returnPressed.connect(self.accept)
        self.accepted.connect(self._on_accepted)
        self.resize(360, 130)

    def _on_accepted(self):
        self.result_name = self.name_entry.text().strip()
        self.result_universal = self.universal_check.isChecked()


class TaskCenter(QWidget):
    """任务中心面板（挂在主窗口右侧 QTabWidget 的「任务中心」标签页）"""

    # 任务状态
    ST_PENDING = "等待"       # 待执行
    ST_RUNNING = "执行中"      # 正在执行
    ST_SUCCESS = "成功"
    ST_FAILED = "失败"
    ST_ERROR = "异常"
    ST_STOPPED = "已停止"

    def __init__(self, parent, controller):
        """
        parent:    承载本面板的 QWidget（由 QTabWidget 以 insertTab 挂载）
        controller: 引用 AutomationGUI 实例（提供 collect_params / gui 等能力）
        """
        super().__init__(parent)
        self.parent_widget = parent
        self.controller = controller
        self.gui = controller.gui

        # 任务队列：list[dict]，每项 = {"category","script_name","script_path","params","status"}
        self.tasks = []

        # 编队（分组）：list[dict]，每项 = {"name","client_id","tasks":[任务快照...]}
        self.groups = []
        self._current_group = None   # 当前队列对应的编队名（None 表示自定义队列）
        self._dirty = False          # 当前队列相对所选编队是否有未保存修改
        # 编队下拉是否显示所有客户端的编队：以 show_all_var（UI 勾选框）为唯一状态源，
        # 默认只显示当前客户端 + 通用编队

        # 运行状态
        self.is_running = False
        self._current_index = -1       # 当前执行到的下标（用于状态着色与停止）
        self._record_id = None         # 当前任务的 history 记录 id
        self._stop = False             # 用户请求停止（中止后续任务）
        self._has_started = False      # 是否已开始过一次执行（用于决定是否显示「继续执行」）
        # 报告中心可临时借用同一套串行执行器，但不覆盖用户保存的任务队列。
        self._transient_tasks = None
        self._transient_on_complete = None
        self._transient_on_progress = None
        self._transient_label = ""
        self._settings_batch = None

        # 拖拽状态
        self._drag_index = None
        self._drag_motion = False
        self._drag_start_pos = QPoint()
        self._drag_start_y = 0

        # 持久化路径
        self.file_path = os.path.join(self.gui.data_dir, "task_center.json")
        self.groups_path = os.path.join(self.gui.data_dir, "task_groups.json")

        self._build_ui()
        self._load_groups()
        self._load()

    # ====================== UI 构建 ======================
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 5, 5)
        root.setSpacing(5)

        # —— 工具条 ——
        tool_frame = QWidget(self)
        tool_layout = QHBoxLayout(tool_frame)
        tool_layout.setContentsMargins(0, 0, 0, 0)
        self.summary_label = QLabel("队列: 0 项 | 等待执行", tool_frame)
        self.summary_label.setObjectName("hintLabel")
        tool_layout.addWidget(self.summary_label)
        tool_layout.addStretch(1)

        # 右侧按钮：从左到右依次为 开始顺序执行 / 继续执行 / 停止
        self.btn_start = QPushButton("开始顺序执行", tool_frame)
        self.btn_resume = QPushButton("继续执行", tool_frame)
        self.btn_stop = QPushButton("停止", tool_frame)
        self.btn_start.clicked.connect(self.start)
        self.btn_resume.clicked.connect(self.resume)
        self.btn_stop.clicked.connect(self._on_stop)
        for btn in (self.btn_start, self.btn_resume, self.btn_stop):
            btn.setMinimumWidth(80)
            tool_layout.addWidget(btn)
        root.addWidget(tool_frame)

        # —— 编队管理条 ——
        group_frame = QWidget(self)
        group_layout = QVBoxLayout(group_frame)
        group_layout.setContentsMargins(0, 0, 0, 0)
        group_layout.setSpacing(3)

        row1 = QWidget(group_frame)
        row1_layout = QHBoxLayout(row1)
        row1_layout.setContentsMargins(0, 0, 0, 0)
        row1_layout.addWidget(QLabel("编队:", row1))
        self.group_combo = QComboBox(row1)
        self.group_combo.setMinimumWidth(160)
        self.group_combo.currentTextChanged.connect(self._on_group_selected)
        row1_layout.addWidget(self.group_combo)
        self.group_hint = QLabel("", row1)
        self.group_hint.setObjectName("errorLabel")
        row1_layout.addWidget(self.group_hint)
        self.show_all_var = BooleanVar(False)
        self.show_all_check = QCheckBox("显示全部", row1)
        self.show_all_check.setChecked(False)
        self.show_all_check.toggled.connect(self._on_toggle_show_all)
        row1_layout.addWidget(self.show_all_check)
        row1_layout.addStretch(1)
        group_layout.addWidget(row1)

        row2 = QWidget(group_frame)
        row2_layout = QHBoxLayout(row2)
        row2_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_save_group = QPushButton("保存为编队", row2)
        self.btn_update_group = QPushButton("更新编队", row2)
        self.btn_rename_group = QPushButton("重命名", row2)
        self.btn_append_group = QPushButton("追加编队", row2)
        self.btn_del_group = QPushButton("删除编队", row2)
        self.btn_save_group.clicked.connect(self.save_group)
        self.btn_update_group.clicked.connect(self.update_group)
        self.btn_rename_group.clicked.connect(self.rename_group)
        self.btn_append_group.clicked.connect(self.append_group)
        self.btn_del_group.clicked.connect(self.delete_group)
        for btn in (
            self.btn_save_group, self.btn_update_group, self.btn_rename_group,
            self.btn_append_group, self.btn_del_group,
        ):
            btn.setMinimumWidth(78)
            row2_layout.addWidget(btn)
        row2_layout.addStretch(1)
        group_layout.addWidget(row2)
        root.addWidget(group_frame)

        # —— 队列列表 ——
        list_frame = QWidget(self)
        list_layout = QVBoxLayout(list_frame)
        list_layout.setContentsMargins(0, 0, 0, 0)
        self.tree = QTreeWidget(list_frame)
        self.tree.setObjectName("task_center_tree")
        self.tree.setColumnCount(4)
        self.tree.setHeaderLabels(["#", "任务", "分类", "状态"])
        self.tree.setRootIsDecorated(False)
        self.tree.setAlternatingRowColors(True)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        header = self.tree.header()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(0, 40)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(2, 90)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(3, 70)

        self.tree.viewport().setMouseTracking(True)
        self.tree.viewport().installEventFilter(self)

        # 右键菜单：先按选中项切换条目 enabled 状态，再 exec(globalPos)
        self.menu = QMenu(self)
        self.menu.setObjectName("taskContextMenu")
        self._selection_actions = []
        for label, slot, icon_name in (
            ("复制", self._ctx_copy, "copy"),
            ("上移", self._ctx_move_up, "up"),
            ("下移", self._ctx_move_down, "down"),
            ("删除", self._ctx_delete, "trash"),
        ):
            action = QAction(icon(icon_name, size=14), label, self.menu)
            action.triggered.connect(slot)
            self.menu.addAction(action)
            self._selection_actions.append(action)
        self.menu.addSeparator()
        clear_action = QAction(icon("clear", size=14), "清空", self.menu)
        clear_action.triggered.connect(self._ctx_clear)
        self.menu.addAction(clear_action)

        # 拖拽落点指示线：挂在 viewport 上，坐标与 visualRect 一致
        self.drop_indicator = QWidget(self.tree.viewport())
        self.drop_indicator.setObjectName("task_center_drop_indicator")
        self.drop_indicator.setStyleSheet(_INDICATOR_BLUE)
        self.drop_indicator.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self.drop_indicator.setFixedHeight(2)
        self.drop_indicator.hide()

        list_layout.addWidget(self.tree)
        root.addWidget(list_frame, 1)

        # —— 任务操作按钮 ——
        btn_frame = QWidget(self)
        btn_layout = QHBoxLayout(btn_frame)
        btn_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_add_selected = QPushButton("加入当前选中脚本", btn_frame)
        self.btn_move_up = QPushButton("上移", btn_frame)
        self.btn_move_down = QPushButton("下移", btn_frame)
        self.btn_delete = QPushButton("删除", btn_frame)
        self.btn_clear = QPushButton("清空", btn_frame)
        self.btn_add_selected.clicked.connect(self.add_selected)
        self.btn_move_up.clicked.connect(self._move_up)
        self.btn_move_down.clicked.connect(self._move_down)
        self.btn_delete.clicked.connect(self._delete)
        self.btn_clear.clicked.connect(self._clear)
        for btn in (
            self.btn_add_selected, self.btn_move_up, self.btn_move_down,
            self.btn_delete, self.btn_clear,
        ):
            btn_layout.addWidget(btn)
        btn_layout.addStretch(1)
        root.addWidget(btn_frame)

    # ====================== Qt 事件转发 ======================
    def eventFilter(self, obj, event):
        if obj is self.tree.viewport():
            event_type = event.type()
            if event_type == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.LeftButton:
                self._on_drag_start(event)
            elif event_type == QEvent.Type.MouseMove:
                self._on_drag_motion(event)
            elif event_type == QEvent.Type.MouseButtonRelease and event.button() == Qt.MouseButton.LeftButton:
                self._on_drag_end(event)
            elif event_type == QEvent.Type.ContextMenu:
                self._on_right_click(event)
                return True
        return super().eventFilter(obj, event)

    @staticmethod
    def _event_viewport_pos(event):
        """鼠标事件坐标：QTreeWidget viewport 相对坐标。"""
        try:
            return event.position().toPoint()
        except AttributeError:  # 兼容旧式 QPoint 事件
            return QPoint(event.pos().x(), event.pos().y())

    @staticmethod
    def _event_global_pos(event):
        """全局坐标：QMouseEvent 与 QContextMenuEvent 的接口不同。"""
        try:
            return event.globalPosition().toPoint()
        except AttributeError:  # QContextMenuEvent 使用 globalPos()
            return QPoint(event.globalPos().x(), event.globalPos().y())

    def _visual_rect(self, item):
        """QTreeWidget.visualRect 只接受 QModelIndex，不接受 QTreeWidgetItem。"""
        if item is None:
            return None
        return self.tree.visualRect(self.tree.indexFromItem(item))

    def _tree_relative_y(self, event):
        """把 viewport 相对 y 转成 tree 相对 y（含表头高度）。"""
        return self._event_viewport_pos(event).y() + self.tree.viewport().pos().y()

    def _viewport_y(self, tree_y):
        """把 tree 相对 y 转成 viewport 相对 y。"""
        if tree_y is None:
            tree_y = self.tree.viewport().height()
        return float(tree_y) - self.tree.viewport().pos().y()

    # ====================== 编队（分组）管理 ======================
    def _load_groups(self):
        """从 task_groups.json 载入编队列表"""
        self.groups = []
        if os.path.exists(self.groups_path):
            try:
                with open(self.groups_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    self.groups = data.get("groups", [])
                elif isinstance(data, list):
                    self.groups = data
            except Exception:
                self.groups = []
        self._refresh_group_combo()

    def _save_groups(self):
        """保存编队列表到 task_groups.json"""
        try:
            with open(self.groups_path, "w", encoding="utf-8") as f:
                json.dump({"groups": self.groups}, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.gui._log(f"编队保存失败: {e}")

    def _visible_groups(self):
        """按当前客户端过滤编队：client_id 为空（通用编队）或等于当前客户端；「显示全部」时返回全部。"""
        if self.show_all_var.get():
            return self.groups
        cid = self.controller.client_id
        return [g for g in self.groups if not g.get("client_id") or g.get("client_id") == cid]

    def _on_toggle_show_all(self, checked=None):
        """切换「显示全部」：刷新编队下拉，保持当前选择（不可见时复位到占位项）"""
        self.show_all_var.set(bool(self.show_all_check.isChecked()))
        self._refresh_group_combo(self._current_group or GROUP_PLACEHOLDER)

    def _refresh_group_combo(self, select=None):
        """刷新编队下拉框，并复位当前编队标记"""
        visible = self._visible_groups()
        names = [GROUP_PLACEHOLDER] + [g["name"] for g in visible]
        self.group_combo.blockSignals(True)
        try:
            self.group_combo.clear()
            self.group_combo.addItems(names)
            if select is None or select not in names:
                self.group_combo.setCurrentText(GROUP_PLACEHOLDER)
                self._current_group = None
            else:
                self.group_combo.setCurrentText(select)
                self._current_group = None if select == GROUP_PLACEHOLDER else select
        finally:
            self.group_combo.blockSignals(False)
        self._refresh_group_controls()
        self._update_group_hint()

    def _refresh_group_controls(self):
        """根据下拉选择启用/禁用「更新编队 / 删除编队」按钮"""
        name = self.group_combo.currentText()
        has_group = bool(name) and name != GROUP_PLACEHOLDER and any(g["name"] == name for g in self.groups)
        self.btn_del_group.setEnabled(has_group)
        self.btn_update_group.setEnabled(has_group)
        self.btn_rename_group.setEnabled(has_group)

    def _update_group_hint(self):
        """显示当前编队是否有未保存修改"""
        if self._current_group and self._dirty:
            self.group_hint.setText("● 有未保存修改")
        else:
            self.group_hint.setText("")

    def _on_group_selected(self, *args):
        """下拉选择编队：直接载入该编队组合好的脚本（覆盖当前队列）"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            self._refresh_group_combo(self._current_group or GROUP_PLACEHOLDER)
            return
        name = self.group_combo.currentText()
        if not name:
            return
        # 主动选「自定义队列」：脱离编队，但保留当前队列内容
        if name == GROUP_PLACEHOLDER:
            self._current_group = None
            self._dirty = False
            self._refresh_group_controls()
            self._update_group_hint()
            return
        group = next((g for g in self.groups if g["name"] == name), None)
        if not group:
            self._refresh_group_combo(GROUP_PLACEHOLDER)
            return
        # 跨客户端编队：确认后才载入（防止在错误客户端下运行导致脚本被跳过或误点窗口）
        gid = group.get("client_id") or ""
        if gid and gid != self.controller.client_id:
            cur_name = get_client_name(self.controller.client_id) or self.controller.client_id or "未设置"
            if not ask_yes_no(
                self,
                "提示",
                f"编队「{name}」属于客户端「{get_client_name(gid) or gid}」，\n"
                f"而当前客户端是「{cur_name}」。\n\n"
                f"载入后脚本将按当前客户端解析，部分脚本可能不适用或被跳过。\n仍要载入吗？",
            ):
                self._refresh_group_combo(self._current_group or GROUP_PLACEHOLDER)
                return
        self._load_group(group)
        self._current_group = name
        self._dirty = False
        self._refresh_group_controls()
        self._update_group_hint()
        self.gui._log(f"[任务中心] 已载入编队: {name}（{len(self.tasks)} 个脚本）")

    def _load_group(self, group):
        """把编队中的任务快照载入到当前队列"""
        self.tasks = []
        for row in group.get("tasks", []):
            script_path = self._resolve_script_path(row)
            if not script_path:
                continue  # 脚本已不存在则跳过
            self.tasks.append({
                "category": row["category"],
                "script_name": row["script_name"],
                "script_path": script_path,
                "query_key": row.get("query_key", ""),
                "params": row.get("params", {}),
                "status": self.ST_PENDING,
            })
        self._save()
        self._refresh()

    def _task_to_dict(self, t):
        """任务项 -> 可序列化 dict"""
        return {
            "category": t["category"],
            "script_name": t["script_name"],
            "script_path": t["script_path"],
            "query_key": t.get("query_key", ""),
            "params": t["params"],
        }

    @staticmethod
    def _snapshot(tasks):
        """执行收尾用的任务快照：params 深一层复制，避免后续修改影响报告。"""
        return [
            {**task, "params": dict(task.get("params", {}))}
            for task in tasks
        ]

    def _resolve_script_path(self, row):
        """解析持久化任务的当前脚本路径，兼容脚本在项目内移动。"""
        stored_path = row.get("script_path", "")
        if os.path.exists(stored_path):
            return stored_path

        category = row.get("category", "")
        script_name = row.get("script_name", "")
        query_key = row.get("query_key", "")
        scripts = get_scripts_config(self.controller.client_id).get(category, [])
        for script in scripts:
            same_script = (
                bool(query_key) and script.get("query_key", "") == query_key
            ) or script.get("name", "") == script_name
            if same_script and os.path.exists(script.get("path", "")):
                return script["path"]
        return ""

    def save_group(self):
        """把当前队列保存为命名编队（已存在则提示覆盖）"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return
        if not self.tasks:
            show_warning(self, "提示", "当前队列为空，无法保存编队")
            return

        dlg = SaveGroupDialog(self, title="保存为编队")
        dlg.exec()
        if dlg.result_name is None:  # 取消
            return
        name = dlg.result_name
        universal = dlg.result_universal
        if not name:
            return
        if name == GROUP_PLACEHOLDER:
            show_warning(self, "提示", f"名称「{GROUP_PLACEHOLDER}」为保留字，请换一个")
            return

        existing = next((g for g in self.groups if g["name"] == name), None)
        if existing:
            if not ask_yes_no(self, "确认", f"已存在编队「{name}」，是否覆盖？"):
                return
            # 覆盖时：勾选「通用」才改为通用（client_id 置空）；否则保留原 client_id
            existing["tasks"] = [self._task_to_dict(t) for t in self.tasks]
            if universal:
                existing["client_id"] = ""
        else:
            # 新建：勾选「通用」则 client_id 置空（所有客户端可见），否则绑定当前客户端
            self.groups.append({
                "name": name,
                "client_id": "" if universal else (self.controller.client_id or ""),
                "tasks": [self._task_to_dict(t) for t in self.tasks],
            })

        self._save_groups()
        self._dirty = False
        self._refresh_group_combo(select=name)
        self.gui._log(f"[任务中心] 已保存编队: {name}（{len(self.tasks)} 个脚本）")

    def update_group(self):
        """把当前队列（含增删改后的结果）存回当前选中的编队"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return
        name = self._current_group
        if not name:
            show_warning(self, "提示", "请先在「编队」下拉中选择一个编队，再对其脚本进行编辑并保存")
            return
        group = next((g for g in self.groups if g["name"] == name), None)
        if not group:
            show_warning(self, "提示", f"编队「{name}」不存在，请重新选择")
            self._refresh_group_combo(GROUP_PLACEHOLDER)
            return
        if not self.tasks:
            if not ask_yes_no(self, "确认", f"当前队列为空，保存后将清空编队「{name}」，是否继续？"):
                return
        group["tasks"] = [self._task_to_dict(t) for t in self.tasks]
        self._save_groups()
        self._dirty = False
        self._refresh_group_combo(select=name)
        self.gui._log(f"[任务中心] 已更新编队: {name}（{len(self.tasks)} 个脚本）")

    def append_group(self):
        """弹窗选择另一编队，将其脚本追加到当前队列末尾（串联多个编队）"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return
        visible = self._visible_groups()
        if not visible:
            show_info(self, "提示", "当前客户端下没有可用编队，请先「保存为编队」或勾选「显示全部」")
            return
        # 用独立弹窗选择要追加的编队，避免改动当前下拉选择（否则会被覆盖）
        picker = GroupPicker(self, visible, title="追加编队")
        picker.exec()
        name = picker.result
        if not name:
            return
        group = next((g for g in self.groups if g["name"] == name), None)
        if not group:
            return
        # 跨客户端编队：确认后才追加
        gid = group.get("client_id") or ""
        if gid and gid != self.controller.client_id:
            cur_name = get_client_name(self.controller.client_id) or self.controller.client_id or "未设置"
            if not ask_yes_no(
                self,
                "提示",
                f"编队「{name}」属于客户端「{get_client_name(gid) or gid}」，\n"
                f"而当前客户端是「{cur_name}」。\n\n"
                f"追加后脚本将按当前客户端解析，部分脚本可能不适用或被跳过。\n仍要追加吗？",
            ):
                return
        added = 0
        for row in group.get("tasks", []):
            script_path = self._resolve_script_path(row)
            if not script_path:
                continue
            self.tasks.append({
                "category": row["category"],
                "script_name": row["script_name"],
                "script_path": script_path,
                "query_key": row.get("query_key", ""),
                "params": row.get("params", {}),
                "status": self.ST_PENDING,
            })
            added += 1
        if added == 0:
            show_info(self, "提示", f"编队「{name}」中的脚本均已不存在，未追加")
            return
        self._save()
        self._refresh()
        # 追加后脱离原编队：下拉复位为「自定义队列」，避免「更新编队」误存回原编队
        self._dirty = False
        self._refresh_group_combo(GROUP_PLACEHOLDER)
        self.gui._log(f"[任务中心] 已追加编队: {name}（新增 {added} 个脚本，共 {len(self.tasks)} 项）")

    def delete_group(self):
        """删除下拉选中的编队"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return
        name = self.group_combo.currentText()
        if not name or name == GROUP_PLACEHOLDER:
            return
        group = next((g for g in self.groups if g["name"] == name), None)
        if not group:
            return
        if not ask_yes_no(self, "确认", f"确定删除编队「{name}」？（仅删除编队，不影响当前队列）"):
            return
        self.groups.remove(group)
        self._save_groups()
        self._refresh_group_combo(GROUP_PLACEHOLDER)
        self._dirty = False
        self.gui._log(f"[任务中心] 已删除编队: {name}")

    def rename_group(self):
        """重命名下拉选中的编队（保留 client_id 与任务，并同步更新引用它的定时任务）"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return
        name = self.group_combo.currentText()
        if not name or name == GROUP_PLACEHOLDER:
            show_warning(self, "提示", "请先在「编队」下拉中选择一个编队")
            return
        group = next((g for g in self.groups if g["name"] == name), None)
        if not group:
            return
        new_name = ask_string(
            self, "重命名编队", f"请输入编队「{name}」的新名称:"
        )
        if not new_name:
            return
        new_name = new_name.strip()
        if not new_name:
            return
        if new_name == name:
            return
        if new_name == GROUP_PLACEHOLDER:
            show_warning(self, "提示", f"名称「{GROUP_PLACEHOLDER}」为保留字，请换一个")
            return
        if any(g["name"] == new_name for g in self.groups):
            show_warning(self, "提示", f"已存在编队「{new_name}」，请换一个名称")
            return
        group["name"] = new_name
        self._save_groups()
        updated = self._rename_group_in_scheduler(name, new_name)
        self._current_group = new_name
        self._dirty = False
        self._refresh_group_combo(select=new_name)
        msg = f"[任务中心] 已重命名编队: {name} → {new_name}"
        if updated:
            msg += f"（同步更新 {updated} 个定时任务的目标）"
        self.gui._log(msg)

    def _rename_group_in_scheduler(self, old_name, new_name):
        """把定时任务中目标为 old_name 的编队引用改为 new_name；返回更新数。"""
        scheduler = getattr(self.controller, "scheduler", None)
        if scheduler is None or not hasattr(scheduler, "update_task"):
            return 0
        updated = 0
        for t in scheduler.tasks:
            if t.get("target_type") == "group" and t.get("group_name") == old_name:
                scheduler.update_task(t["id"], {"group_name": new_name})
                updated += 1
        return updated

    # ====================== 队列操作 ======================
    def add_selected(self):
        """把「当前分类」中选中的脚本加入队列（带参数快照）"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中，请先停止")
            return

        script = self.controller._get_selected_script()
        if not script:
            show_warning(self, "提示", "请先在左侧列表中选择一个脚本")
            return

        if not os.path.exists(script["path"]):
            show_error(self, "错误", f"脚本文件不存在:\n{script['path']}")
            return

        # 下单需 Excel，但全选撤单/一键导出不需要
        category = self.controller.current_category
        if script_needs_excel(category, script["name"]):
            if not self.controller.xlsx_file.get():
                show_warning(self, "提示", "该脚本需要先选择 Excel 配置文件")
                return

        params = self.controller.collect_params()
        self.tasks.append({
            "category": category,
            "script_name": script["name"],
            "script_path": script["path"],
            "query_key": script.get("query_key", ""),
            "params": params,
            "status": self.ST_PENDING,
        })
        self._save()
        self._refresh()
        # 手动修改后队列相对编队发生变化
        self._dirty = True
        self._update_group_hint()
        self.gui._log(f"[任务中心] 已加入队列: {script['name']}（{category}）")

    def _selected_index(self):
        item = self.tree.currentItem()
        if item is None:
            return -1
        return self.tree.indexOfTopLevelItem(item)

    def _select_row(self, index):
        item = self.tree.topLevelItem(index)
        if item is not None:
            self.tree.setCurrentItem(item)
            item.setSelected(True)

    def _move_up(self):
        if self.is_running:
            return
        i = self._selected_index()
        if i <= 0:
            return
        self.tasks[i - 1], self.tasks[i] = self.tasks[i], self.tasks[i - 1]
        self._save()
        self._refresh()
        self._select_row(i - 1)
        self._dirty = True
        self._update_group_hint()

    def _move_down(self):
        if self.is_running:
            return
        i = self._selected_index()
        if i < 0 or i >= len(self.tasks) - 1:
            return
        self.tasks[i + 1], self.tasks[i] = self.tasks[i], self.tasks[i + 1]
        self._save()
        self._refresh()
        self._select_row(i + 1)
        self._dirty = True
        self._update_group_hint()

    def _delete(self):
        if self.is_running:
            return
        i = self._selected_index()
        if i < 0:
            return
        removed = self.tasks.pop(i)
        self._save()
        self._refresh()
        self._dirty = True
        self._update_group_hint()
        self.gui._log(f"[任务中心] 已移除: {removed['script_name']}")

    def _clear(self):
        if self.is_running:
            return
        if not self.tasks:
            return
        if ask_yes_no(self, "确认", "确定清空任务队列？"):
            self.tasks = []
            self._save()
            self._refresh()
            self._dirty = True
            self._update_group_hint()
            self.gui._log("[任务中心] 已清空任务队列")

    # ====================== 拖拽排序 / 右键菜单 ======================
    def _on_drag_start(self, event):
        """记录拖拽起点（鼠标左键按下）"""
        if self.is_running:
            return
        # 重置来自脚本列表的拖入状态，避免误判
        self.controller._drag_script = None
        self.controller._drag_category = None
        self.controller._drag_module = None
        self.controller._drag_active = False
        pos = self._event_viewport_pos(event)
        index = self.tree.indexAt(pos).row()
        if index < 0 or index >= len(self.tasks):
            self._drag_index = None
            return
        self._drag_index = index
        self._drag_motion = False
        self._drag_start_pos = pos
        self._drag_start_y = pos.y()

    def _on_drag_motion(self, event):
        """移动超过阈值即视为拖拽（避免与单击选择冲突）"""
        ctrl = self.controller
        # 来自脚本列表的拖入：默认追加到队列末尾，指示线固定在末尾显示
        external_payload = any(
            getattr(ctrl, name, None) is not None
            for name in ("_drag_script", "_drag_category", "_drag_module")
        )
        if getattr(ctrl, "_drag_active", False) and external_payload:
            if not self.is_running:
                self._update_drop_indicator(self._tree_relative_y(event), at_end=True)
            return
        if self._drag_index is None or self.is_running:
            return
        pos = self._event_viewport_pos(event)
        if abs(pos.y() - self._drag_start_y) < 6:
            return
        self._drag_motion = True
        self._update_drop_indicator(self._tree_relative_y(event))

    def _on_drag_end(self, event):
        """松手时根据落点重排队列"""
        self._hide_drop_indicator()
        if self._drag_index is None:
            return
        src = self._drag_index
        self._drag_index = None
        if not self._drag_motion or self.is_running:
            return
        target = self._drop_target(self._tree_relative_y(event))
        if not target:
            return
        self._reorder(src, target[0], target[1])

    def _drop_target(self, y):
        """返回 (目标下标, 是否落在目标行下半部)；y 为 tree 相对坐标。"""
        count = self.tree.topLevelItemCount()
        if not count:
            return None
        viewport = self.tree.viewport()
        viewport_y = self._viewport_y(y)
        x = max(1, viewport.width() // 2)
        item = self.tree.itemAt(QPoint(x, int(viewport_y)))
        if item is None:
            first = self.tree.topLevelItem(0)
            last = self.tree.topLevelItem(count - 1)
            first_rect = self._visual_rect(first)
            last_rect = self._visual_rect(last)
            if not first_rect.isValid() or not last_rect.isValid():
                return None
            if viewport_y < first_rect.top():
                return (0, False)
            return (count - 1, True)
        row = self.tree.indexOfTopLevelItem(item)
        if row < 0:
            return None
        rect = self._visual_rect(item)
        after = viewport_y > rect.top() + rect.height() / 2
        return (row, after)

    def _update_drop_indicator(self, y=None, at_end=False, module_or_category=None):
        """在落点处显示一条插入指示线（y 为 tree 相对坐标）

        at_end=True 时固定显示在队列末尾（用于从脚本列表拖入：默认追加到末尾）。
        兼容以位置参数或关键字传入 module_or_category：来自分类/模块拖入固定显示在末尾。
        """
        if isinstance(y, str) and module_or_category is None:
            module_or_category = y
            y = None
        if module_or_category is not None:
            at_end = True

        viewport = self.tree.viewport()
        viewport_y = self._viewport_y(y)
        height = max(1, viewport.height())
        count = self.tree.topLevelItemCount()

        if not count:
            # 空队列也要给出明确的可放置反馈；此时释放会追加为第一项。
            line_y = max(0, min(int(viewport_y), height - 2))
        elif at_end:
            last_rect = self._visual_rect(self.tree.topLevelItem(count - 1))
            if not last_rect.isValid() or last_rect.bottom() >= height:
                line_y = height - 2
            else:
                line_y = max(0, last_rect.bottom() + 1)
        else:
            item = self.tree.itemAt(QPoint(max(1, viewport.width() // 2), int(viewport_y)))
            if item is None:
                first_rect = self._visual_rect(self.tree.topLevelItem(0))
                last_rect = self._visual_rect(self.tree.topLevelItem(count - 1))
                if not first_rect.isValid() or not last_rect.isValid():
                    self._hide_drop_indicator()
                    return
                line_y = first_rect.top() if viewport_y < first_rect.top() else last_rect.bottom() + 1
            else:
                rect = self._visual_rect(item)
                after = viewport_y > rect.top() + rect.height() / 2
                line_y = rect.bottom() + 1 if after else rect.top()
            line_y = max(0, min(int(line_y), height - 2))

        self.drop_indicator.setGeometry(0, int(line_y), max(1, viewport.width()), 2)
        self.drop_indicator.raise_()
        self.drop_indicator.show()

    def _hide_drop_indicator(self):
        indicator = getattr(self, "drop_indicator", None)
        if indicator is not None:
            indicator.hide()

    def _reorder(self, src, tgt, after):
        """将 src 移动到 tgt 位置（after 表示是否落在 tgt 行之后）"""
        if src < 0 or src >= len(self.tasks):
            return
        item = self.tasks[src]
        new_tasks = list(self.tasks)
        new_tasks.pop(src)
        if after:
            insert_at = tgt + 1 if src > tgt else tgt
        else:
            insert_at = tgt if src > tgt else tgt - 1
        insert_at = max(0, min(insert_at, len(new_tasks)))
        new_tasks.insert(insert_at, item)
        # 无实际变化则不处理。
        # 注意：不能用 script_path 列表比较——查询类脚本共用同一个驱动文件
        # （如 run_query.py），path 相同无法区分任务；只要队列里都是同路径脚本，
        # 重排前后 script_path 序列不变，会被误判为"无变化"导致拖不动。
        # 改用对象身份比较：item 是同一个任务对象，位置一变序列必然不同。
        if all(a is b for a, b in zip(new_tasks, self.tasks)):
            return
        self.tasks = new_tasks
        self._save()
        self._refresh()
        self._dirty = True
        self._update_group_hint()
        # 按对象身份定位（内容相同的重复项用 == 会命中第一个）
        for idx, t in enumerate(self.tasks):
            if t is item:
                self._select_row(idx)
                break

    # ====================== 从脚本列表拖入 ======================
    def add_script_from_drop(self, script, tree_y=None):
        """从脚本列表拖入：默认追加到队列末尾（tree_y 仅为兼容保留，不再按落点定位）"""
        self._hide_drop_indicator()
        if self.is_running:
            return
        self.add_script(script)

    def add_category_from_drop(self, category, tree_y=None):
        """从脚本列表拖入分类根节点：默认追加该分类下全部脚本到队列末尾（tree_y 仅为兼容保留）"""
        self._hide_drop_indicator()
        if self.is_running:
            return
        self.add_category(category)

    def add_module_from_drop(self, module, tree_y=None):
        """从脚本列表拖入一级模块：默认追加模块下全部可用分类到队列末尾（tree_y 仅为兼容保留）"""
        self._hide_drop_indicator()
        if self.is_running:
            return
        self.add_module(module)

    def add_category(self, category, index=None):
        """把指定分类下的全部脚本加入队列（index 为插入位置，None 则追加到末尾）"""
        if self.is_running:
            return 0
        scripts_config = get_scripts_config(self.controller.client_id)
        items, skipped = self._collect_category_items(category, scripts_config)
        return self._commit_batch_add(f"分类「{category}」", items, skipped, index)

    def add_module(self, module, index=None):
        """把一级模块下所有可用分类按界面顺序批量加入队列。"""
        if self.is_running:
            return 0
        categories = MODULE_GROUPS.get(module, ())
        scripts_config = get_scripts_config(self.controller.client_id)
        items = []
        skipped = []
        for category in categories:
            category_items, category_skipped = self._collect_category_items(
                category, scripts_config
            )
            items.extend(category_items)
            skipped.extend(category_skipped)
        return self._commit_batch_add(f"模块「{module}」", items, skipped, index)

    def _collect_category_items(self, category, scripts_config):
        """收集一个分类可批量加入的任务，同时保留所有跳过原因。"""
        items = []
        skipped = []
        for s in scripts_config.get(category, []):
            if s.get("exclude_from_batch"):
                skipped.append((s["name"], "批量排除"))
                continue
            if not os.path.exists(s["path"]):
                skipped.append((s["name"], "脚本文件不存在"))
                continue
            if script_needs_excel(category, s["name"]):
                if not self.controller.xlsx_file.get():
                    skipped.append((s["name"], "未选择 Excel 配置文件"))
                    continue
            # 每个脚本按其自身默认参数分别快照（路径按各自名称生成）
            params = self.controller.make_task_params(s, category)
            items.append({
                "category": category,
                "script_name": s["name"],
                "script_path": s["path"],
                "query_key": s.get("query_key", ""),
                "params": params,
                "status": self.ST_PENDING,
            })
        return items, skipped

    def _commit_batch_add(self, scope, items, skipped, index):
        """一次性插入批量任务并输出包含跳过原因的结果。"""
        if items:
            insert_at = len(self.tasks) if index is None else max(
                0, min(index, len(self.tasks))
            )
            self.tasks[insert_at:insert_at] = items
            self._save()
            self._refresh()
            self._dirty = True
            self._update_group_hint()

        message = f"[任务中心] {scope}已批量加入 {len(items)} 个脚本"
        if skipped:
            reason_counts = {}
            for _, reason in skipped:
                reason_counts[reason] = reason_counts.get(reason, 0) + 1
            details = "，".join(
                f"{reason} {count} 个" for reason, count in reason_counts.items()
            )
            message += f"；跳过 {len(skipped)} 个（{details}）"
        elif not items:
            message += "；当前客户端下没有可加入的脚本"
        self.gui._log(message)
        return len(items)

    def add_script(self, script, index=None):
        """把指定脚本加入队列（index 为插入位置，None 则追加）"""
        if self.is_running:
            return
        if not os.path.exists(script["path"]):
            show_error(self, "错误", f"脚本文件不存在:\n{script['path']}")
            return
        category = script.get("category") or self.controller.current_category
        if script_needs_excel(category, script["name"]):
            if not self.controller.xlsx_file.get():
                show_warning(self, "提示", "该脚本需要先选择 Excel 配置文件")
                return
        params = self.controller.collect_params()
        item = {
            "category": category,
            "script_name": script["name"],
            "script_path": script["path"],
            "query_key": script.get("query_key", ""),
            "params": params,
            "status": self.ST_PENDING,
        }
        if index is None or index >= len(self.tasks):
            self.tasks.append(item)
            new_pos = len(self.tasks) - 1
        else:
            index = max(0, index)
            self.tasks.insert(index, item)
            new_pos = index
        self._save()
        self._refresh()
        self._dirty = True
        self._update_group_hint()
        self._select_row(new_pos)
        self.gui._log(f"[任务中心] 已加入队列: {script['name']}（{category}）")

    def _on_right_click(self, event):
        """右键菜单：选中项切换条目 enabled 状态后，再 QMenu.exec(globalPos)"""
        if self.is_running:
            return
        pos = self._event_viewport_pos(event)
        item = self.tree.itemAt(pos)
        if item is not None:
            self.tree.setCurrentItem(item)
        has_sel = self._selected_index() >= 0
        for action in self._selection_actions:
            action.setEnabled(has_sel)
        globalPos = self._event_global_pos(event)
        self.menu.exec(globalPos)

    def _ctx_copy(self):
        """复制选中任务为一项新任务（参数一并复制），插入到其下方"""
        i = self._selected_index()
        if i < 0:
            return
        src = self.tasks[i]
        item = {
            "category": src["category"],
            "script_name": src["script_name"],
            "script_path": src["script_path"],
            "query_key": src.get("query_key", ""),
            "params": dict(src["params"]),
            "status": self.ST_PENDING,
        }
        self.tasks.insert(i + 1, item)
        self._save()
        self._refresh()
        self._dirty = True
        self._update_group_hint()
        self._select_row(i + 1)

    def _ctx_move_up(self):
        self._move_up()

    def _ctx_move_down(self):
        self._move_down()

    def _ctx_delete(self):
        self._delete()

    def _ctx_clear(self):
        self._clear()

    # ====================== 执行编排 ======================
    def _active_tasks(self):
        """返回当前正在展示/执行的队列。"""
        return self._transient_tasks if self._transient_tasks is not None else self.tasks

    def _confirm_client_mismatch(self):
        """队列绑定客户端与当前界面客户端不一致时弹确认；返回 True 表示可继续执行。

        队列任务 params 快照里存有加入时的 client_id（运行时经 GUI_CLIENT_ID 生效），
        切换客户端不会改写快照，故可能在界面已切换后仍按旧客户端环境执行。
        """
        bound = {}
        unspecified = 0
        for t in self.tasks:
            cid = (t.get("params") or {}).get("client_id", "") or ""
            if cid:
                bound.setdefault(cid, 0)
                bound[cid] += 1
            else:
                unspecified += 1
        if not bound:
            return True
        cur = self.controller.client_id
        if len(bound) <= 1 and all(c == cur for c in bound):
            return True
        parts = [
            f"「{get_client_name(c) or c}」×{n}"
            for c, n in sorted(bound.items())
        ]
        detail = "队列中任务绑定客户端: " + "、".join(parts)
        if unspecified:
            detail += f"；{unspecified} 项未指定客户端（将按默认客户端运行）"
        cur_name = get_client_name(cur) or cur or "默认"
        return ask_yes_no(
            self,
            "客户端不一致",
            f"{detail}\n"
            f"而当前界面客户端是「{cur_name}」。\n\n"
            f"执行时将按任务绑定的客户端环境启动脚本。\n仍要继续执行吗？",
        )

    def start(self):
        """开始顺序执行队列"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中")
            return
        if not self.tasks:
            show_warning(self, "提示", "任务队列为空，请先加入脚本")
            return

        # 客户端一致性检查：队列任务绑定的客户端与当前界面客户端不一致时提示。
        # 运行按任务 params 快照里的 client_id 走（GUI_CLIENT_ID），切换客户端不改变快照，
        # 因此可能在界面已切换后仍按旧客户端环境执行，需在执行前让用户知情确认。
        if not self._confirm_client_mismatch():
            return

        self.is_running = True
        self._stop = False
        self._has_started = True
        self._current_index = -1

        # 复位所有任务状态
        for t in self.tasks:
            t["status"] = self.ST_PENDING
            t.pop("_settings_runtime", None)
        try:
            self._settings_batch = self.controller.begin_settings_batch(
                "任务中心", self.tasks
            )
        except OSError as exc:
            self.is_running = False
            show_error(self, "报告中心", f"无法创建报告批次:\n{exc}")
            return

        self._set_running_ui(True)
        self._refresh()
        self.gui._log("\n" + "=" * 60)
        self.gui._log(f"[任务中心] 开始顺序执行，共 {len(self.tasks)} 个任务")
        self.gui._set_status(f"任务中心: 0/{len(self.tasks)} 准备就绪", running=True)

        # 通过主窗口的执行引擎驱动（复用其回调机制）
        self.controller.run_task_center(self)

    def start_transient(
        self,
        tasks,
        on_complete=None,
        on_progress=None,
        label="临时任务",
        settings_batch=None,
    ):
        """执行不落盘的临时队列，供报告中心运行完整设置检查。

        临时队列执行期间会显示在任务中心，但不会覆盖 task_center.json，
        收尾后自动恢复用户原来的队列。
        """
        if self.is_running or self.controller.runner.is_running:
            self._rollback_settings_batch_only(settings_batch, tasks or [])
            return False
        if not tasks:
            self._rollback_settings_batch_only(settings_batch, tasks or [])
            return False

        self._transient_tasks = []
        try:
            for task in tasks:
                item = dict(task)
                item["params"] = dict(task.get("params", {}))
                item["status"] = self.ST_PENDING
                item.pop("return_code", None)
                item.pop("elapsed", None)
                item.pop("error", None)
                self._transient_tasks.append(item)
            self._transient_on_complete = on_complete
            self._transient_on_progress = on_progress
            self._transient_label = label
            self._settings_batch = settings_batch

            self.is_running = True
            self._stop = False
            self._has_started = True
            self._current_index = -1

            active = self._active_tasks()
            self._set_running_ui(True)
            self._refresh()
            self.gui._log("\n" + "=" * 60)
            self.gui._log(f"[{label}] 开始顺序执行，共 {len(active)} 个任务")
            self.gui._set_status(f"{label}: 0/{len(active)} 准备就绪", running=True)
            self.controller.run_task_center(self)
        except Exception as exc:
            self._rollback_transient_start(
                settings_batch, self._active_tasks(), str(exc), label
            )
            return False
        return True

    def _rollback_settings_batch_only(self, batch, tasks):
        """启动失败但任务中心未进入运行状态时，仅按停止结果收尾外部批次。"""
        if batch is None:
            return
        try:
            self.controller.update_settings_batch(
                batch, self._snapshot(tasks), final=True, stopped=True
            )
        except Exception as exc:
            self.gui._log(f"[任务中心] 临时队列批次回滚失败: {exc}")

    def _rollback_transient_start(self, batch, active, reason, label):
        """临时队列启动异常：按停止结果收尾批次，恢复用户队列与按钮状态。"""
        if batch is not None:
            try:
                self.controller.update_settings_batch(
                    batch, self._snapshot(active), final=True, stopped=True
                )
            except Exception as exc:
                self.gui._log(f"[任务中心] 临时队列批次回滚失败: {exc}")
        self.is_running = False
        self._stop = False
        self._transient_tasks = None
        self._transient_on_complete = None
        self._transient_on_progress = None
        self._transient_label = ""
        self._settings_batch = None
        self._set_running_ui(False)
        self._refresh()
        self.gui._log(f"[{label}] 启动失败: {reason}")

    def _on_stop(self):
        ui_call(self._apply_stop)

    def _apply_stop(self):
        if not self.is_running:
            return
        self._stop = True
        self.gui._log("\n[任务中心] 收到停止指令，将在当前任务结束后中止后续任务...")
        self.gui._set_status("任务中心: 正在停止...")
        self.controller.stop_task_center()

    def stop(self):
        """供报告中心等外部面板停止当前队列。"""
        self._on_stop()

    def _has_remaining(self):
        """队列中是否还有未完成任务（等待 / 已停止）"""
        return any(
            t["status"] in (self.ST_PENDING, self.ST_STOPPED)
            for t in self._active_tasks()
        )

    def resume(self):
        """继续执行：从第一个未完成任务（已停止 / 等待）开始恢复执行"""
        if self.is_running:
            show_warning(self, "提示", "任务正在执行中")
            return
        if not self.tasks:
            show_warning(self, "提示", "任务队列为空，请先加入脚本")
            return

        # 找到第一个未完成的任务下标（已停止的任务会被重新执行）
        start_idx = None
        for i, t in enumerate(self.tasks):
            if t["status"] in (self.ST_PENDING, self.ST_STOPPED):
                start_idx = i
                break
        if start_idx is None:
            show_info(self, "提示", "所有任务均已完成，无需继续执行")
            return

        self.is_running = True
        self._stop = False
        self._has_started = True
        self._current_index = start_idx - 1   # 让 run_next() 从 start_idx 处开始

        # 把 start_idx 起的未完成任务复位为「等待」后继续
        for t in self.tasks[start_idx:]:
            t["status"] = self.ST_PENDING
        if self._settings_batch is None:
            try:
                self._settings_batch = self.controller.begin_settings_batch(
                    "任务中心", self.tasks
                )
            except OSError as exc:
                self.is_running = False
                show_error(self, "报告中心", f"无法创建报告批次:\n{exc}")
                return
        else:
            self.controller.resume_settings_batch(
                self._settings_batch, self.tasks
            )

        self._set_running_ui(True)
        self._refresh()
        self.gui._log("\n" + "=" * 60)
        self.gui._log(
            f"[任务中心] 继续执行，从任务 {start_idx + 1} 开始，剩余 {len(self.tasks) - start_idx} 个任务"
        )
        self.gui._set_status(
            f"任务中心: {start_idx + 1}/{len(self.tasks)} 准备就绪", running=True
        )
        self.controller.run_task_center(self)

    def run_next(self):
        """由 controller 回调：执行下一个未执行任务；无则收尾。

        统一经 ui_call 投递，确保 runner 后台线程触发时 UI 更新仍在主线程。
        """
        ui_call(self._run_next)

    def _run_next(self):
        tasks = self._active_tasks()
        if self._stop:
            self._finish_all("已停止（用户手动）")
            return

        self._current_index += 1
        if self._current_index >= len(tasks):
            self._finish_all("全部执行完成")
            return

        item = tasks[self._current_index]
        item["status"] = self.ST_RUNNING
        self._refresh()
        self.gui._set_status(
            f"任务中心: {self._current_index + 1}/{len(tasks)} 执行 {item['script_name']}",
            running=True
        )
        self.gui._log(f"\n{'='*60}")
        self.gui._log(f"[任务中心] ({self._current_index + 1}/{len(tasks)}) 开始: {item['script_name']}")

        # 写 history 记录
        self._record_id = self.gui.history.add_record(item["script_name"], item["category"])
        self.controller._refresh_history()

        # 计算下一个任务的分类（用于决定交易系统设置窗口是否保留）
        if self._current_index + 1 < len(tasks):
            next_category = tasks[self._current_index + 1].get("category", "")
        else:
            next_category = ""

        # 交给主窗口引擎执行（脚本路径 + 已快照的参数）
        self.controller.execute_task_item(item, self._record_id, next_category)

    def on_finish(self, return_code, elapsed, item):
        """单个任务结束回调：更新状态后执行下一个（统一切回 UI 线程）"""
        ui_call(self._on_finish, return_code, elapsed, item)

    def _on_finish(self, return_code, elapsed, item):
        tasks = self._active_tasks()
        if self._current_index < 0 or self._current_index >= len(tasks):
            return
        cur = tasks[self._current_index]

        if self._stop:
            cur["status"] = self.ST_STOPPED
        elif return_code == 0:
            cur["status"] = self.ST_SUCCESS
        else:
            cur["status"] = self.ST_FAILED
        cur["return_code"] = return_code
        cur["elapsed"] = elapsed
        cur["error"] = ""

        detail = f"退出码: {return_code}" if return_code != 0 else ""
        if self._record_id is not None:
            status_map = {
                self.ST_SUCCESS: STATUS_SUCCESS,
                self.ST_FAILED: STATUS_FAILED,
                self.ST_STOPPED: STATUS_STOPPED,
            }
            self.gui.history.update_record(
                self._record_id,
                status_map.get(cur["status"], STATUS_FAILED),
                elapsed, detail
            )
            self._record_id = None

        if self._transient_tasks is None:
            self._save()
        self.controller._refresh_history()
        self._refresh()
        if self._transient_on_progress:
            try:
                self._transient_on_progress(
                    self._current_index + 1, len(tasks), dict(cur)
                )
            except Exception as exc:
                self.gui._log(f"[任务中心] 临时队列进度回调异常: {exc}")
        self.run_next()

    def on_error(self, exc, item):
        """单个任务异常回调（统一切回 UI 线程）"""
        ui_call(self._on_error, exc, item)

    def _on_error(self, exc, item):
        tasks = self._active_tasks()
        if self._current_index < 0 or self._current_index >= len(tasks):
            return
        cur = tasks[self._current_index]
        cur["status"] = self.ST_ERROR if not self._stop else self.ST_STOPPED
        cur["return_code"] = None
        cur["elapsed"] = 0.0
        cur["error"] = str(exc)

        if self._record_id is not None:
            self.gui.history.update_record(
                self._record_id,
                STATUS_STOPPED if self._stop else STATUS_ERROR,
                detail=str(exc)
            )
            self._record_id = None

        if self._transient_tasks is None:
            self._save()
        self.controller._refresh_history()
        self._refresh()
        if self._transient_on_progress:
            try:
                self._transient_on_progress(
                    self._current_index + 1, len(tasks), dict(cur)
                )
            except Exception as callback_exc:
                self.gui._log(f"[任务中心] 临时队列进度回调异常: {callback_exc}")
        self.run_next()

    def _finish_all(self, msg):
        active = self._active_tasks()
        snapshot = self._snapshot(active)
        stopped = self._stop
        on_complete = self._transient_on_complete
        transient_label = self._transient_label

        # 批次完成必须先落报告，再复位 UI/状态，最后通知临时队列调用方
        self.controller.update_settings_batch(
            self._settings_batch,
            snapshot,
            final=True,
            stopped=stopped,
        )

        self.is_running = False
        if self._transient_tasks is not None:
            self._transient_tasks = None
            self._transient_on_complete = None
            self._transient_on_progress = None
            self._transient_label = ""
            self._settings_batch = None
        self._set_running_ui(False)
        self._refresh()
        self.gui._log(f"\n{'='*60}")
        self.gui._log(f"[{transient_label or '任务中心'}] {msg}")
        self.gui._log(f"{'='*60}")
        self.gui._set_status(f"{transient_label or '任务中心'}: {msg}")
        self.gui._reset_running_state_if_idle()
        if on_complete:
            try:
                on_complete(snapshot, stopped)
            except Exception as exc:
                self.gui._log(f"[任务中心] 临时队列完成回调异常: {exc}")

    # ====================== UI 辅助 ======================
    def _set_running_ui(self, running):
        """切换运行/非运行时的按钮可用状态（显式保存按钮引用，不遍历文案）"""
        self.btn_start.setEnabled(not running)
        self.btn_stop.setEnabled(running)
        if running or not self._has_started:
            self.btn_resume.setEnabled(False)
        else:
            self.btn_resume.setEnabled(self._has_remaining())

        for btn in (
            self.btn_add_selected, self.btn_move_up, self.btn_move_down,
            self.btn_delete, self.btn_clear,
        ):
            btn.setEnabled(not running)

        # 编队控件：运行中禁用，非运行恢复
        self.group_combo.setEnabled(not running)
        self.btn_save_group.setEnabled(not running)
        self.btn_append_group.setEnabled(not running)
        if running:
            self.btn_update_group.setEnabled(False)
            self.btn_del_group.setEnabled(False)
            self.btn_rename_group.setEnabled(False)
        else:
            self._refresh_group_controls()

    def _refresh(self):
        """刷新队列列表（主线程调用）"""
        tasks = self._active_tasks()
        self.tree.clear()
        status_tag = {
            self.ST_PENDING: "#808080",
            self.ST_RUNNING: "#0000FF",
            self.ST_SUCCESS: "#008000",
            self.ST_FAILED: "#f44747",
            self.ST_ERROR: "#f44747",
            self.ST_STOPPED: "#BDB76B",
        }
        done = 0
        for idx, t in enumerate(tasks):
            color = status_tag.get(t["status"])
            item = QTreeWidgetItem([
                str(idx + 1), t["script_name"], t["category"], t["status"]
            ])
            item.setTextAlignment(0, Qt.AlignmentFlag.AlignCenter)
            item.setTextAlignment(3, Qt.AlignmentFlag.AlignCenter)
            if color:
                brush = QBrush(QColor(color))
                for col in range(self.tree.columnCount()):
                    item.setForeground(col, brush)
            self.tree.addTopLevelItem(item)
            if t["status"] in (self.ST_SUCCESS, self.ST_FAILED, self.ST_ERROR, self.ST_STOPPED):
                done += 1

        if self.is_running:
            self.summary_label.setText(
                f"队列: {len(tasks)} 项 | 进度 {self._current_index + 1}/{len(tasks)}"
            )
        else:
            self.summary_label.setText(
                f"队列: {len(tasks)} 项 | 已完成 {done} 项"
            )

    # ====================== 持久化 ======================
    def _save(self):
        try:
            data = [{
                "category": t["category"],
                "script_name": t["script_name"],
                "script_path": t["script_path"],
                "query_key": t.get("query_key", ""),
                "params": t["params"],
            } for t in self.tasks]
            with open(self.file_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.gui._log(f"任务中心保存失败: {e}")

    def _load(self):
        if os.path.exists(self.file_path):
            try:
                with open(self.file_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                for row in data:
                    script_path = self._resolve_script_path(row)
                    if not script_path:
                        continue  # 脚本已不存在则跳过
                    self.tasks.append({
                        "category": row["category"],
                        "script_name": row["script_name"],
                        "script_path": script_path,
                        "query_key": row.get("query_key", ""),
                        "params": row.get("params", {}),
                        "status": self.ST_PENDING,
                    })
            except Exception:
                self.tasks = []
        # 载入的队列视为自定义队列
        self._current_group = None
        self._dirty = False
        self._refresh_group_combo(GROUP_PLACEHOLDER)
        self._refresh()
        # 初始化按钮状态（未开始执行时「停止」「继续执行」均禁用）
        self._set_running_ui(False)
