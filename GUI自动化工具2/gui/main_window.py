# -*- coding: utf-8 -*-
"""GUI自动化主窗口：界面构建、参数配置、日志展示与执行编排（PySide6 版）。"""

import os
import time
import shutil
import logging
from datetime import datetime

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

from PySide6.QtCore import QAbstractTableModel, QEvent, QModelIndex, QPoint, QSize, Qt, QTimer
from PySide6.QtGui import QAction, QActionGroup, QBrush, QColor, QFont, QIcon
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QFrame,
    QGroupBox,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QSizePolicy,
    QSplitter,
    QStatusBar,
    QTabWidget,
    QTableView,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from config import (
    get_scripts_config,
    CATEGORIES,
    MODULE_GROUPS,
    SUPER_STRATEGY_CATEGORIES,
    get_module_for_category,
    load_user_config,
    save_user_config,
    get_output_dir,
    set_output_dir,
    get_script_filename,
    EXCEL_REQUIRED_CATEGORIES,
    script_needs_excel,
    IS_FROZEN,
    PROJECT_ROOT,
    DATA_DIR,
    LOG_DIR,
    USER_DATA_DIR,
    get_client,
    get_client_ids,
    get_client_name,
    get_default_client_id,
    CAPTURE_STANDARD_PANELS,
    DEFAULT_SUPER_STRATEGY_UNDERLYING,
    SUPER_STRATEGY_UNDERLYINGS,
    SUPER_STRATEGY_COMBO_MARKETS,
    SUPER_STRATEGY_COMBO_STRATEGIES,
)
from engine.runner import ScriptRunner
from engine.task import Task
from engine.scheduler import TaskScheduler
from gui.qt_compat import (
    BooleanVar,
    ChineseDialog,
    IntVar,
    StringVar,
    ask_string,
    ask_yes_no,
    get_existing_directory,
    get_open_file,
    get_save_file,
    show_error,
    show_info,
    show_warning,
    ui_call,
)
from gui.pyside_log import LogPanel
from gui.icons import category_icon, icon, module_icon, tab_icon
from gui.theme import PALETTE
from gui.task_center import TaskCenter
from gui.scheduler_view import SchedulerPanel
from gui.history import (
    HistoryManager,
    STATUS_SUCCESS,
    STATUS_FAILED,
    STATUS_ERROR,
    STATUS_STOPPED,
    STATUS_RUNNING,
)
from gui.history_panel import HistoryPanel
from gui.compare import ComparePanel
from gui.settings_report import SettingsReportPanel
from gui.shell_open import open_path
from core.settings_standard import resolve_standard_path, STANDARD_ROOT
from core.settings import (
    BATCH_COMPLETED,
    BATCH_STOPPED,
    create_run_id,
    generate_batch_reports,
)

# ====================== 右侧面板标签页 ======================
# (key, 显示名, 默认可见)。key 用于 user_config["right_tabs"] 持久化与排序；
# 面板实例始终创建（保留内部状态），这里只控制挂载/顺序。
RIGHT_PANEL_DEFS = (
    ("运行日志", "运行日志", True),
    ("任务历史", "任务历史", True),
    ("任务中心", "任务中心", True),
    ("定时任务", "定时任务", True),
    ("结果比对", "结果比对", True),
    ("报告中心", "报告中心", True),
)
DEFAULT_RIGHT_TABS = [key for key, _name, _visible in RIGHT_PANEL_DEFS]


def normalize_right_tabs(saved, defs=RIGHT_PANEL_DEFS):
    """把用户配置的右侧标签页顺序规范化为有序可见 key 列表。

    - saved 缺失/非法时回退默认全量顺序；
    - 过滤未知 key（防止配置损坏）；
    - 新标签页自动追加（保证新增面板默认可见）。
    """
    valid = [key for key, _name, _visible in defs]
    if isinstance(saved, list):
        order = []
        seen = set()
        for k in saved:
            if k in valid and k not in seen:
                seen.add(k)
                order.append(k)
    else:
        order = list(DEFAULT_RIGHT_TABS)
    for key in valid:
        if key not in order:
            order.append(key)
    return order


def _clear_layout(layout):
    """清空布局中的所有控件（含嵌套布局），用于参数面板重建。"""
    if layout is None:
        return
    while layout.count():
        item = layout.takeAt(0)
        widget = item.widget()
        if widget is not None:
            # 先隐藏再脱离父级：可见控件 setParent(None) 会短暂变成顶层窗口，
            # 在 deleteLater 生效前闪出一个无标题小窗口。
            widget.hide()
            widget.setParent(None)
            widget.deleteLater()
            continue
        child = item.layout()
        if child is not None:
            _clear_layout(child)
            child.deleteLater()


def _wrap_nav_text(text, limit=14):
    """左侧导航长名称折行：优先在 _ / - 空格处断行，否则按长度断。"""
    text = str(text)
    if len(text) <= limit:
        return text
    break_at = -1
    for sep in ("_", "/", "-", " "):
        pos = text.rfind(sep, 0, limit)
        if pos > 0:
            break_at = pos + 1
            break
    if break_at <= 0:
        for sep in ("_", "/", "-", " "):
            pos = text.find(sep, 1)
            if pos > 0:
                break_at = pos + 1
                break
    if break_at <= 0 or break_at >= len(text):
        break_at = limit
    return text[:break_at] + "\n" + text[break_at:]


class ExcelPreviewModel(QAbstractTableModel):
    """Excel 前 50 行预览模型；只读，数据由 _preview_excel 灌入。"""

    def __init__(self, headers=None, rows=None):
        super().__init__()
        self._headers = list(headers or [])
        self._rows = [list(row) for row in (rows or [])]

    def set_data(self, headers, rows):
        self.beginResetModel()
        self._headers = list(headers or [])
        self._rows = [list(row) for row in (rows or [])]
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._rows)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._headers)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        if role in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.EditRole):
            if 0 <= index.row() < len(self._rows):
                col = index.column()
                if 0 <= col < len(self._rows[index.row()]):
                    return self._rows[index.row()][col]
        if role == Qt.ItemDataRole.TextAlignmentRole:
            return Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal:
            if 0 <= section < len(self._headers):
                return self._headers[section]
        elif 0 <= section < len(self._rows):
            return str(section + 1)
        return None


class RightTabsDialog(ChineseDialog):
    """右侧面板标签页设置对话框：真实复选框勾选显示/隐藏 + 独立排序列表。

    - 左侧「显示 / 隐藏」：每个标签页一行真实复选框，
      勾选 = 显示、取消勾选 = 隐藏，单击复选框或文字即可切换；
    - 右侧「显示顺序」：仅列示已勾选的标签页，支持多选 + 上移/下移整体调整；
    - 确认后结果保存在 self.vis_order（有序可见 key 列表），
      取消时 self.result 为 None。
    """

    def __init__(self, parent, vis_order, title="右侧标签页设置"):
        self.vis_order = list(vis_order)
        self._hidden = [k for k, _n, _v in RIGHT_PANEL_DEFS if k not in self.vis_order]
        self._name_map = {key: name for key, name, _v in RIGHT_PANEL_DEFS}
        self.result = None
        super().__init__(parent, title=title)
        self.resize(680, 470)
        self._build_body()

    def _build_body(self):
        body = QWidget(self)
        grid = QHBoxLayout(body)
        grid.setContentsMargins(12, 8, 12, 4)
        grid.setSpacing(10)

        # ===== 左侧：显示 / 隐藏（真实复选框） =====
        left = QGroupBox("显示 / 隐藏标签页", body)
        left_layout = QVBoxLayout(left)
        left_layout.addWidget(QLabel("勾选 = 显示，取消勾选 = 隐藏（单击复选框或文字即切换）", left))

        self.cb_vars = {
            key: BooleanVar(value=key in self.vis_order)
            for key, _n, _v in RIGHT_PANEL_DEFS
        }
        self.checkboxes = {}
        for key, name, _v in RIGHT_PANEL_DEFS:
            check = QCheckBox(name, left)
            check.setChecked(key in self.vis_order)
            check.toggled.connect(lambda _checked, k=key: self._on_check_toggle(k))
            self.checkboxes[key] = check
            left_layout.addWidget(check)

        all_row = QWidget(left)
        all_row_layout = QHBoxLayout(all_row)
        all_row_layout.setContentsMargins(0, 8, 0, 0)
        all_row_layout.addStretch(1)
        btn_all = QPushButton("全部显示", all_row)
        btn_hide = QPushButton("全部隐藏", all_row)
        btn_all.clicked.connect(self._show_all)
        btn_hide.clicked.connect(self._hide_all)
        all_row_layout.addWidget(btn_all)
        all_row_layout.addWidget(btn_hide)
        left_layout.addWidget(all_row)
        left_layout.addStretch(1)
        grid.addWidget(left, 3)

        # ===== 右侧：显示顺序（只含已勾选标签页，可多选后整体移动） =====
        right = QGroupBox("显示顺序", body)
        right_layout = QVBoxLayout(right)
        right_layout.addWidget(QLabel("仅列示已勾选的标签页，可多选后整体上移 / 下移", right))
        self.order_listbox = QListWidget(right)
        self.order_listbox.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        right_layout.addWidget(self.order_listbox, 1)

        btn_row = QWidget(right)
        btn_row_layout = QHBoxLayout(btn_row)
        btn_row_layout.setContentsMargins(0, 8, 0, 0)
        btn_up = QPushButton("上移", btn_row)
        btn_down = QPushButton("下移", btn_row)
        btn_up.clicked.connect(lambda: self._move(-1))
        btn_down.clicked.connect(lambda: self._move(1))
        btn_row_layout.addWidget(btn_up)
        btn_row_layout.addWidget(btn_down)
        btn_row_layout.addStretch(1)
        right_layout.addWidget(btn_row)
        grid.addWidget(right, 2)

        # ===== 底部：恢复默认 + 提示 =====
        bottom = QWidget(self)
        bottom_layout = QHBoxLayout(bottom)
        bottom_layout.setContentsMargins(0, 4, 0, 0)
        btn_default = QPushButton("恢复默认", bottom)
        btn_default.clicked.connect(self._reset_default)
        bottom_layout.addWidget(btn_default)
        bottom_layout.addWidget(QLabel("提示：右侧顺序列表随左侧勾选状态实时刷新", bottom))
        bottom_layout.addStretch(1)

        self.add_widget(body)
        self.add_widget(bottom)
        self._sync_order_list()

    # ====================== 显示 / 隐藏状态同步 ======================
    def _on_check_toggle(self, key):
        """复选框勾选变化：把标签页在「显示/隐藏」间移动并刷新排序列表。"""
        if key in self.vis_order:
            self.vis_order.remove(key)
            self._hidden.append(key)
        else:
            if key in self._hidden:
                self._hidden.remove(key)
            self.vis_order.append(key)  # 新勾选项追加到显示区末尾
        self.cb_vars[key].set(key in self.vis_order)
        self._sync_order_list()

    def _sync_check_states(self):
        """按当前 vis_order/_hidden 刷新左侧复选框勾选状态。"""
        for key, var in self.cb_vars.items():
            check = self.checkboxes.get(key)
            if check is None:
                continue
            check.blockSignals(True)
            check.setChecked(key in self.vis_order)
            check.blockSignals(False)
            var.set(key in self.vis_order)

    def _sync_order_list(self):
        """重建右侧排序列表（只含当前显示的标签页），尽量保留选中项。"""
        selected = self._selected_indices()
        self.order_listbox.clear()
        for key in self.vis_order:
            self.order_listbox.addItem(self._name_map[key])
        for row in selected:
            if 0 <= row < self.order_listbox.count():
                self.order_listbox.item(row).setSelected(True)

    def _selected_indices(self):
        return sorted({idx.row() for idx in self.order_listbox.selectedIndexes()})

    # ====================== 排序操作（仅对显示的标签页生效） ======================
    def _move(self, delta):
        """把选中的显示项作为整体块上移/下移一位。"""
        sel = self._selected_indices()
        if not sel:
            return
        order = self.vis_order
        n = len(order)
        sel = [i for i in sel if 0 <= i < n]
        if not sel:
            return
        sel_set = set(sel)
        sel_keys = [order[i] for i in sorted(sel)]

        if delta < 0:
            j = min(sel) - 1
            while j >= 0 and j in sel_set:
                j -= 1
            if j < 0:
                return  # 已在顶部
        else:
            j = max(sel) + 1
            while j < n and j in sel_set:
                j += 1
            if j >= n:
                return  # 已在底部

        remaining = [order[i] for i in range(n) if i not in sel_set]
        if delta < 0:
            insert_pos = remaining.index(order[j])
        else:
            insert_pos = remaining.index(order[j]) + 1
        self.vis_order = remaining[:insert_pos] + sel_keys + remaining[insert_pos:]
        self._sync_order_list()
        for key in sel_keys:
            row = self.vis_order.index(key)
            self.order_listbox.item(row).setSelected(True)

    def _show_all(self):
        """把全部隐藏项追加到显示区末尾。"""
        self.vis_order = self.vis_order + list(self._hidden)
        self._hidden = []
        self._sync_check_states()
        self._sync_order_list()

    def _hide_all(self):
        """把全部显示项移入隐藏区（点确定时 validate 会拦截全隐藏）。"""
        self._hidden = self._hidden + list(self.vis_order)
        self.vis_order = []
        self._sync_check_states()
        self._sync_order_list()

    def _reset_default(self):
        self.vis_order = list(DEFAULT_RIGHT_TABS)
        self._hidden = [k for k, _n, _v in RIGHT_PANEL_DEFS if k not in self.vis_order]
        self._sync_check_states()
        self._sync_order_list()

    def validate(self):
        if not self.vis_order:
            show_warning(self, "右侧标签页设置", "至少需要显示一个标签页")
            return False
        return True

    def accept(self):
        """确认前校验：至少保留一个标签页；result is True 表示确认应用。"""
        if not self.validate():
            return
        self.result = True
        super().accept()

    def apply(self):
        self.result = True


class AutomationGUI(QMainWindow):
    """GUI自动化主界面（PySide6）"""

    # 组合申报：全自动脚本只配置委托数量，查询类脚本配置导出参数
    COMBO_AUTO_SCRIPTS = ("1.组合申报_全自动", "2.拆分申报_全自动")

    # 超级策略分类下需要选择"市场/策略/组合数量"参数（但合约一/合约二不固定，
    # 由运行期按持仓派生）的脚本：组合申报填表申报。
    SUPER_STRATEGY_COMBO_SCRIPTS = ("组合申报",)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.resize(1440, 900)
        self.setMinimumSize(1200, 760)
        # 窗口图标：项目根 app.ico（dev 模式 BASE_DIR=项目根；frozen 时
        # `_internal/app.ico），缺失/异常时静默回退，避免开发期缺图就崩。
        try:
            ico_path = os.path.join(PROJECT_ROOT, "app.ico")
            if os.path.isfile(ico_path):
                self.setWindowIcon(QIcon(ico_path))
        except Exception:
            pass

        self.is_running = False
        self.current_category = "查询"
        self.current_script_name = None   # 当前选中的具体脚本（None 表示仅选中分类）

        # 自身引用（供任务中心等子模块访问主窗口能力）
        self.gui = self
        # 任务中心顺序执行模式开关
        self._task_mode = False
        self.task_center = None

        # 脚本树 -> 任务队列 的拖拽状态
        self._drag_script = None
        self._drag_category = None   # 拖拽分类根节点时记录分类名
        self._drag_module = None     # 拖拽一级模块节点时记录模块名
        self._drag_active = False
        self._drag_occurred = False  # 本次按下是否实际发生了拖拽（用于决定是否跳过展开/折叠）
        self._drag_start_y = 0
        self._drag_iid = None
        self._press_open_state = None
        self._suppress_next_release = False

        # 状态栏状态
        self._status_running = False
        self.task_start_time = 0.0

        # 加载用户配置
        self.user_config = load_user_config()

        # 右侧面板标签页配置（显示/隐藏 + 顺序），持久化到 user_config["right_tabs"]
        self._right_tabs = normalize_right_tabs(self.user_config.get("right_tabs"))

        # 当前客户端（多客户端支持）：优先读用户配置，否则取档案默认
        self.client_id = self.user_config.get("client") or get_default_client_id()
        if not get_client(self.client_id):
            self.client_id = get_default_client_id()
        self.client_var = StringVar(value=get_client_name(self.client_id))

        # 参数变量（使用配置中的默认值）
        self.export_format = StringVar(value=self.user_config.get("export_format", "txt"))
        self.auto_open = BooleanVar(value=self.user_config.get("auto_open", False))
        self.log_level = StringVar(value=self.user_config.get("log_level", "详细"))
        self.txt_path = StringVar(value="")
        self.xls_path = StringVar(value="")
        self.order_qty = IntVar(value=1)
        try:
            _countdown_default = int(self.user_config.get("countdown_sec", 3))
        except (TypeError, ValueError):
            _countdown_default = 3
        self.countdown_sec = IntVar(value=_countdown_default)
        self.xlsx_file = StringVar(value="")
        self.super_add_underlying = BooleanVar(
            value=self.user_config.get("super_add_underlying", False)
        )
        configured_underlying = self.user_config.get(
            "super_strategy_underlying", DEFAULT_SUPER_STRATEGY_UNDERLYING
        )
        if configured_underlying not in SUPER_STRATEGY_UNDERLYINGS:
            configured_underlying = DEFAULT_SUPER_STRATEGY_UNDERLYING
        self.super_strategy_underlying = StringVar(value=configured_underlying)

        # 超级策略 -> 组合申报 填表参数：市场 / 策略（均可多选打勾）/ 组合数量。
        self.super_combo_market_vars = {
            m: BooleanVar(value=(m == SUPER_STRATEGY_COMBO_MARKETS[0]))
            for m in SUPER_STRATEGY_COMBO_MARKETS
        }
        self.super_combo_strategy_vars = {
            s: BooleanVar(value=(s == SUPER_STRATEGY_COMBO_STRATEGIES[0]))
            for s in SUPER_STRATEGY_COMBO_STRATEGIES
        }
        self.super_combo_qty = IntVar(value=1)

        # 期权下单_一键导出 参数
        self.export_target_position = BooleanVar(value=True)
        self.export_target_order = BooleanVar(value=True)
        self.export_output_dir = StringVar(value=get_output_dir(self.user_config, "下单"))

        # 交易系统设置 参数（输出路径可自定义）
        self.settings_output_dir = StringVar(value=get_output_dir(self.user_config, "交易系统设置"))

        # 抓取自定义标准：勾选要抓取的面板（默认全选）
        self.capture_panels = {name: BooleanVar(value=True) for name in CAPTURE_STANDARD_PANELS}

        # 日志与数据目录：统一放在每用户的 %LOCALAPPDATA%\钱龙期权自动化工具
        self.log_dir = LOG_DIR
        self.data_dir = DATA_DIR
        os.makedirs(self.log_dir, exist_ok=True)
        os.makedirs(self.data_dir, exist_ok=True)

        self._setup_logging()
        self._setup_runner()

        # 任务历史管理器（持久化到数据目录）
        self.history = HistoryManager(self.data_dir)
        self._current_record_id = None  # 当前正在运行的记录 id
        self._single_settings_batch = None
        self._single_stop_requested = False

        self._build_ui()
        self._update_title()
        self.logger.info("GUI自动化工具启动")

    @property
    def right_tabs(self):
        """当前可见的右侧标签页 key 顺序（与内部 _right_tabs 同一状态）。"""
        return self._right_tabs

    @right_tabs.setter
    def right_tabs(self, value):
        self._right_tabs = value

    def _setup_runner(self):
        """创建脚本执行引擎，并注入回调"""
        self.runner = ScriptRunner(
            is_frozen=IS_FROZEN,
            project_root=PROJECT_ROOT,
            log_level_getter=lambda: self.log_level.get(),
            on_log=self._log,
            on_debug=self.logger.debug,
            on_finish=self._on_run_finish,
            on_error=self._on_run_error,
        )

    def _setup_logging(self):
        """配置日志系统"""
        self.logger = logging.getLogger("AutomationGUI")
        self.logger.setLevel(logging.DEBUG)
        log_file = os.path.join(
            self.log_dir,
            f"gui_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        )
        file_handler = logging.FileHandler(log_file, encoding='utf-8')
        file_handler.setLevel(logging.DEBUG)
        fmt = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
        file_handler.setFormatter(fmt)
        self.logger.addHandler(file_handler)

    # ====================== 通用控件绑定助手 ======================
    @staticmethod
    def _bind_line_edit(edit, var):
        """QLineEdit <-> StringVar 双向同步，控件销毁时断开变量回调。"""
        edit.setText(var.get())

        def _on_text(text):
            var.set(text)

        def _on_var(value):
            if edit.text() != value:
                edit.setText(value)

        def _disconnect(*_args):
            try:
                var.changed.disconnect(_on_var)
            except (RuntimeError, TypeError):
                pass

        edit.textChanged.connect(_on_text)
        var.changed.connect(_on_var)
        edit.destroyed.connect(_disconnect)
        return edit

    @staticmethod
    def _bind_checkbox(check, var):
        """QCheckBox <-> BooleanVar 双向同步。"""
        check.setChecked(var.get())
        check.toggled.connect(var.set)
        return check

    @staticmethod
    def _bind_spinbox(spin, var):
        """QSpinBox <-> IntVar 双向同步，控件销毁时断开变量回调。"""
        spin.setValue(var.get())

        def _on_var(value):
            if spin.value() != value:
                spin.setValue(value)

        def _disconnect(*_args):
            try:
                var.changed.disconnect(_on_var)
            except (RuntimeError, TypeError):
                pass

        spin.valueChanged.connect(var.set)
        var.changed.connect(_on_var)
        spin.destroyed.connect(_disconnect)
        return spin

    def _new_line_edit(self, parent, var, width=None):
        edit = QLineEdit(parent)
        if width:
            edit.setMaximumWidth(width)
        return self._bind_line_edit(edit, var)

    def _event_pos(self, event):
        try:
            return event.position().toPoint()
        except AttributeError:
            return QPoint(event.pos().x(), event.pos().y())

    def _event_global_pos(self, event):
        try:
            return event.globalPosition().toPoint()
        except AttributeError:
            return QPoint(event.globalX(), event.globalY())

    # ====================== 主界面构建 ======================
    def _build_ui(self):
        """构建界面：菜单栏 + 左右分栏 + 底部状态栏。"""
        # ---------- 菜单栏 ----------
        menubar = self.menuBar()

        tool_menu = menubar.addMenu("工具")
        act_log_dir = QAction("打开日志目录", self)
        act_data_dir = QAction("打开数据目录", self)
        act_clear_history = QAction("清空任务历史", self)
        act_right_tabs_tool = QAction("右侧标签页设置", self)
        act_quit = QAction("退出", self)
        act_log_dir.triggered.connect(self._open_log_dir)
        act_data_dir.triggered.connect(self._open_data_dir)
        act_clear_history.triggered.connect(self._clear_history)
        act_right_tabs_tool.triggered.connect(self._open_right_tabs_dialog)
        act_quit.triggered.connect(self.close)
        tool_menu.addAction(act_log_dir)
        tool_menu.addAction(act_data_dir)
        tool_menu.addSeparator()
        tool_menu.addAction(act_clear_history)
        tool_menu.addSeparator()
        tool_menu.addAction(act_right_tabs_tool)
        tool_menu.addSeparator()
        tool_menu.addAction(act_quit)

        settings_menu = menubar.addMenu("设置")
        level_group = QActionGroup(self)
        level_group.setExclusive(True)
        act_detailed = QAction("详细日志", self)
        act_simple = QAction("简洁日志", self)
        for act, level in ((act_detailed, "详细"), (act_simple, "简洁")):
            act.setCheckable(True)
            act.setChecked(self.log_level.get() == level)
            level_group.addAction(act)
            act.triggered.connect(lambda _checked=False, v=level: self._set_log_level(v))
        settings_menu.addAction(act_detailed)
        settings_menu.addAction(act_simple)
        self._level_actions = {"详细": act_detailed, "简洁": act_simple}
        settings_menu.addSeparator()
        act_right_tabs = QAction("右侧标签页设置", self)
        act_right_tabs.triggered.connect(self._open_right_tabs_dialog)
        settings_menu.addAction(act_right_tabs)
        settings_menu.addSeparator()
        act_countdown = QAction("操作倒计时（秒）…", self)
        act_countdown.triggered.connect(self._set_countdown_sec)
        settings_menu.addAction(act_countdown)

        # ---------- 中央区域 ----------
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(12, 8, 12, 6)
        root.setSpacing(6)

        # 顶部：仅保留客户端选择，避免重复品牌标识
        top_bar = QFrame(central)
        top_bar.setObjectName("topBar")
        top_layout = QHBoxLayout(top_bar)
        top_layout.setContentsMargins(8, 6, 8, 6)
        top_layout.setSpacing(10)
        top_layout.addStretch(1)
        top_layout.addWidget(QLabel("客户端", top_bar))
        self.client_combo = QComboBox(top_bar)
        self.client_combo.setObjectName("clientCombo")
        self.client_combo.setMinimumWidth(180)
        client_names = [get_client_name(cid) for cid in get_client_ids()]
        self.client_combo.addItems(client_names)
        self.client_combo.setCurrentText(self.client_var.get())
        top_layout.addWidget(self.client_combo)
        root.addWidget(top_bar)

        # 三栏：功能导航 | 参数工作区 | 任务与日志
        self.splitter = QSplitter(Qt.Orientation.Horizontal, central)
        self.pane_ratio = 0.38
        self._last_sash = None

        nav_widget = QFrame(self.splitter)
        nav_widget.setObjectName("navPane")
        nav_widget.setMinimumWidth(230)
        nav_widget.setMaximumWidth(320)
        nav_layout = QVBoxLayout(nav_widget)
        nav_layout.setContentsMargins(8, 8, 8, 8)
        nav_layout.setSpacing(4)
        nav_title = QLabel("功能导航", nav_widget)
        nav_title.setObjectName("navTitle")
        nav_layout.addWidget(nav_title)
        self.script_tree = QTreeWidget(nav_widget)
        self.script_tree.setObjectName("script_tree")
        self.script_tree.setHeaderHidden(True)
        self.script_tree.setFrameShape(QFrame.Shape.NoFrame)
        self.script_tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.script_tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.script_tree.setIndentation(14)
        self.script_tree.setAlternatingRowColors(False)
        self.script_tree.setWordWrap(True)
        self.script_tree.setTextElideMode(Qt.TextElideMode.ElideNone)
        # 迁移时遗漏的信号连接：选择脚本/分类后重建参数区，双击脚本直接执行。
        self.script_tree.currentItemChanged.connect(self._on_tree_select)
        self.script_tree.itemDoubleClicked.connect(self._on_tree_double_click)
        nav_layout.addWidget(self.script_tree, 1)
        # iid -> {"script": 脚本配置, "category": 分类}
        self.tree_script_map = {}
        self._tree_items = {}

        workspace_widget = QWidget(self.splitter)
        workspace_widget.setObjectName("workspacePane")
        work_layout = QVBoxLayout(workspace_widget)
        work_layout.setContentsMargins(10, 0, 0, 0)
        work_layout.setSpacing(6)

        self.category_label = QLabel("", workspace_widget)
        self.category_label.setObjectName("workspaceTitle")
        work_layout.addWidget(self.category_label)

        # 参数配置：params_host 承载「分类级输出目录」行 + params_frame。
        # 按内容收起，避免控件只有一两行却把整个区域拉得非常高。
        self.params_host = QWidget(workspace_widget)
        host_layout = QVBoxLayout(self.params_host)
        host_layout.setContentsMargins(0, 0, 0, 0)
        host_layout.setSpacing(6)
        self.params_frame = QGroupBox("参数配置", self.params_host)
        self.params_frame.setLayout(QGridLayout())
        self.params_frame.setSizePolicy(
            QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Maximum
        )
        host_layout.addWidget(self.params_frame)
        work_layout.addWidget(self.params_host, 0)

        # 执行说明：把参数区下方的留白变成有用的上下文信息。
        self.work_info_frame = QGroupBox("执行说明", workspace_widget)
        self.work_info_frame.setObjectName("workInfoPanel")
        self.work_info_frame.setSizePolicy(
            QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Maximum
        )
        info_layout = QVBoxLayout(self.work_info_frame)
        info_layout.setContentsMargins(8, 6, 8, 6)
        info_layout.setSpacing(4)
        self.work_info_label = QLabel("", self.work_info_frame)
        self.work_info_label.setObjectName("hintLabel")
        self.work_info_label.setWordWrap(True)
        info_layout.addWidget(self.work_info_label)
        self.work_info_meta = QLabel("", self.work_info_frame)
        self.work_info_meta.setObjectName("mutedLabel")
        self.work_info_meta.setWordWrap(True)
        info_layout.addWidget(self.work_info_meta)
        work_layout.addWidget(self.work_info_frame, 0)

        # 执行流程：无需 Excel 预览时占据工作区剩余空间，避免大片空白。
        self.work_flow_frame = QGroupBox("执行流程", workspace_widget)
        self.work_flow_frame.setObjectName("workFlowPanel")
        flow_layout = QVBoxLayout(self.work_flow_frame)
        flow_layout.setContentsMargins(8, 6, 8, 6)
        self.work_flow_label = QLabel("", self.work_flow_frame)
        self.work_flow_label.setObjectName("flowLabel")
        self.work_flow_label.setWordWrap(True)
        self.work_flow_label.setAlignment(Qt.AlignmentFlag.AlignTop)
        flow_layout.addWidget(self.work_flow_label, 1)
        work_layout.addWidget(self.work_flow_frame, 1)

        # 数据预览（QTableView + 只读模型）
        self.preview_frame = QGroupBox("数据预览", workspace_widget)
        preview_layout = QVBoxLayout(self.preview_frame)
        preview_layout.setContentsMargins(6, 6, 6, 6)
        self.preview_model = ExcelPreviewModel()
        self.preview_tree = QTableView(self.preview_frame)
        self.preview_tree.setObjectName("previewTable")
        self.preview_tree.setModel(self.preview_model)
        self.preview_tree.setAlternatingRowColors(True)
        self.preview_tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.preview_tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.preview_tree.verticalHeader().setVisible(False)
        self.preview_tree.horizontalHeader().setStretchLastSection(True)
        preview_layout.addWidget(self.preview_tree, 1)
        self.preview_info = QLabel("选择Excel文件后显示数据预览", self.preview_frame)
        self.preview_info.setObjectName("hintLabel")
        preview_layout.addWidget(self.preview_info)
        work_layout.addWidget(self.preview_frame, 1)

        # 操作按钮
        self.btn_frame = QWidget(workspace_widget)
        btn_layout = QHBoxLayout(self.btn_frame)
        btn_layout.setContentsMargins(0, 4, 0, 0)
        btn_layout.addStretch(1)
        self.execute_btn = QPushButton("执行", self.btn_frame)
        self.execute_btn.setObjectName("executeButton")
        self.execute_btn.setIcon(icon("play", "#ffffff", 16))
        self.execute_btn.setFixedWidth(120)
        self.execute_btn.clicked.connect(self._execute_script)
        self.stop_btn = QPushButton("停止", self.btn_frame)
        self.stop_btn.setObjectName("stopButton")
        self.stop_btn.setIcon(icon("stop", PALETTE["danger"], 16))
        self.stop_btn.setFixedWidth(100)
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self._stop_script)
        btn_layout.addWidget(self.execute_btn)
        btn_layout.addWidget(self.stop_btn)
        work_layout.addWidget(self.btn_frame)

        self.splitter.addWidget(nav_widget)
        self.splitter.addWidget(workspace_widget)
        self._build_right_notebook()
        root.addWidget(self.splitter, 1)

        # ---------- 底部状态栏 ----------
        self.status_bar = QStatusBar(self)
        self.setStatusBar(self.status_bar)
        self.status_label = QLabel("就绪", self.status_bar)
        self.status_bar.addWidget(self.status_label, 1)
        self.level_label = QLabel(f"日志: {self.log_level.get()}", self.status_bar)
        self.level_label.setMinimumWidth(100)
        self.status_bar.addPermanentWidget(self.level_label)
        self.time_label = QLabel("", self.status_bar)
        self.time_label.setMinimumWidth(140)
        self.status_bar.addPermanentWidget(self.time_label)

        # 构建左侧「分类 -> 脚本」树，默认选中「下单」
        self._build_script_tree()
        self._select_category("下单")

        # 运行时间刷新（QTimer 200ms）
        self._tick = QTimer(self)
        self._tick.setInterval(200)
        self._tick.timeout.connect(self._tick_timer)
        self._tick.start()

        # xlsx_file 变化仍触发 Excel 预览
        self.xlsx_file.changed.connect(self._preview_excel)
        # 客户端下拉：初始化后再连接，避免 addItems 时误触发
        self.client_combo.currentTextChanged.connect(self._on_client_change)

        # 全局捕获鼠标事件，用于「从脚本列表拖入任务队列」及树节点展开/折叠
        app = QApplication.instance()
        if app is not None:
            app.installEventFilter(self)

        # 首次显示后应用一次 5:5 分栏比例
        QTimer.singleShot(0, self._apply_pane_ratio)
        QTimer.singleShot(100, self._apply_pane_ratio)

    # ====================== 右侧面板标签页（显示/隐藏 + 顺序） ======================
    def _new_tab_holder(self):
        holder = QWidget(self.right_notebook)
        holder.setLayout(QVBoxLayout(holder))
        holder.layout().setContentsMargins(5, 5, 5, 5)
        return holder

    def _attach_panel(self, holder, panel):
        """把面板挂到标签页容器（部分面板会在构造时自行 addWidget）。"""
        layout = holder.layout()
        if layout.indexOf(panel) < 0:
            layout.addWidget(panel)

    def _build_right_notebook(self):
        """构建右侧 QTabWidget。

        面板实例始终创建并常驻（保留任务中心/报告中心等内部状态），
        挂载到 QTabWidget 与顺序由 self._right_tabs（用户配置）控制。
        """
        self.right_notebook = QTabWidget(self.splitter)
        self.right_notebook.setTabsClosable(False)
        self.right_notebook.setIconSize(QSize(14, 14))
        self.right_notebook.setUsesScrollButtons(True)
        self.right_notebook.setDocumentMode(True)
        self.right_notebook.setMinimumWidth(500)
        self._right_panels = {}

        # —— 运行日志标签页 ——
        log_holder = self._new_tab_holder()
        self.log_panel = LogPanel(log_holder)
        self._attach_panel(log_holder, self.log_panel)
        self._right_panels["运行日志"] = {"frame": log_holder, "name": "运行日志"}

        # —— 任务历史标签页 ——
        history_holder = self._new_tab_holder()
        self.history_panel = HistoryPanel(history_holder, self)
        self._attach_panel(history_holder, self.history_panel)
        self._right_panels["任务历史"] = {"frame": history_holder, "name": "任务历史"}

        # —— 任务中心标签页 ——
        task_holder = self._new_tab_holder()
        self.task_center = TaskCenter(task_holder, self)
        self._attach_panel(task_holder, self.task_center)
        self._right_panels["任务中心"] = {"frame": task_holder, "name": "任务中心"}

        # —— 定时任务标签页 ——
        sched_holder = self._new_tab_holder()
        self.scheduler_view = SchedulerPanel(sched_holder, self)
        self._attach_panel(sched_holder, self.scheduler_view)
        # 创建定时任务调度器（后台线程）
        self.scheduler = TaskScheduler(self)
        self.scheduler_view.bind_scheduler(self.scheduler)
        self._right_panels["定时任务"] = {"frame": sched_holder, "name": "定时任务"}

        # —— 结果比对标签页 ——
        compare_holder = self._new_tab_holder()
        self.compare_panel = ComparePanel(compare_holder, self)
        self._attach_panel(compare_holder, self.compare_panel)
        self._right_panels["结果比对"] = {"frame": compare_holder, "name": "结果比对"}

        # —— 交易系统设置报告中心 ——
        report_holder = self._new_tab_holder()
        self.report_center = SettingsReportPanel(report_holder, self)
        self._attach_panel(report_holder, self.report_center)
        self._right_panels["报告中心"] = {"frame": report_holder, "name": "报告中心"}
        self._report_frame = report_holder

        # 按用户配置挂载可见标签页
        self._apply_right_tabs()
        self.splitter.addWidget(self.right_notebook)

    def _apply_right_tabs(self):
        """按用户配置（显示 + 顺序）重建右侧 QTabWidget 的标签页挂载。"""
        if not hasattr(self, "right_notebook") or self.right_notebook is None:
            return
        # 先卸载全部已挂载标签页（面板实例保留，状态不丢）
        while self.right_notebook.count():
            self.right_notebook.removeTab(0)
        # 按配置顺序挂载可见标签页
        for key in self._right_tabs:
            panel = self._right_panels.get(key)
            if panel is None:
                continue
            index = self.right_notebook.insertTab(
                self.right_notebook.count(), panel["frame"], panel["name"]
            )
            self.right_notebook.setTabIcon(index, tab_icon(key, PALETTE["accent"]))

    def _open_right_tabs_dialog(self):
        """打开「设置 → 右侧标签页」对话框，确定后应用并持久化。"""
        dlg = RightTabsDialog(self, self._right_tabs)
        if dlg.exec() != RightTabsDialog.DialogCode.Accepted or dlg.result is not True:
            return  # 用户取消
        self._right_tabs = dlg.vis_order
        self.user_config["right_tabs"] = self._right_tabs
        save_user_config(self.user_config)
        self._apply_right_tabs()
        self._log(f"[设置] 已更新右侧标签页: {'、'.join(self._right_tabs)}")

    def _apply_pane_ratio(self):
        """设置三栏初始宽度：导航 230~320px，其余按 38:62 分配。"""
        total = self.splitter.width()
        if total <= 1:
            return  # 窗口尚未绘制，宽度无效，跳过
        nav = min(320, max(230, int(total * 0.18)))
        rest = total - nav
        work = int(rest * self.pane_ratio)
        sizes = (nav, work, rest - work)
        if getattr(self, "_last_sash", None) == sizes:
            return  # 位置未变则跳过，避免与拖动/自身触发形成死循环
        self._last_sash = sizes
        self.splitter.setSizes(list(sizes))

    # ====================== 脚本树 ======================
    def _build_script_tree(self):
        """重建左侧「一级模块 -> 分类 -> 脚本」树。"""
        self.script_tree.clear()
        self.tree_script_map.clear()
        self._tree_items.clear()
        scripts_config = get_scripts_config(self.client_id)
        module_font = QFont("Microsoft YaHei UI", 9)
        module_font.setBold(True)
        for module, categories in MODULE_GROUPS.items():
            available = [c for c in categories if scripts_config.get(c)]
            if not available:
                continue
            module_iid = f"module::{module}"
            module_item = QTreeWidgetItem([module])
            module_item.setData(0, Qt.ItemDataRole.UserRole, module_iid)
            module_item.setFont(0, module_font)
            module_item.setForeground(0, QBrush(QColor(PALETTE["text"])))
            module_item.setIcon(0, module_icon(module, PALETTE["accent"]))
            module_item.setExpanded(module == "行情交易")
            self.script_tree.addTopLevelItem(module_item)
            self._tree_items[module_iid] = module_item
            for category in available:
                scripts = scripts_config[category]
                # 超级策略和交易系统设置本身就是一级模块，避免显示同名中间节点。
                if len(categories) == 1 and category == module:
                    parent_item = module_item
                else:
                    parent_iid = f"cat::{category}"
                    parent_item = QTreeWidgetItem([category])
                    parent_item.setData(0, Qt.ItemDataRole.UserRole, parent_iid)
                    parent_item.setForeground(0, QBrush(QColor(PALETTE["text_secondary"])))
                    parent_item.setIcon(0, category_icon(category, PALETTE["text_secondary"]))
                    module_item.addChild(parent_item)
                    self._tree_items[parent_iid] = parent_item
                for s in scripts:
                    # iid 必须唯一：查询类脚本共用驱动文件，故用 query_key 区分；
                    # 中泰等客户端脚本重定向后 path 可能重复，故再拼上脚本名。
                    sid_iid = (
                        f"script::{category}::{s.get('query_key') or s['path']}"
                        f"::{s['name']}"
                    )
                    display_name = _wrap_nav_text(s["name"])
                    script_item = QTreeWidgetItem([display_name])
                    script_item.setData(0, Qt.ItemDataRole.UserRole, sid_iid)
                    script_item.setToolTip(0, s["name"])
                    script_item.setIcon(0, category_icon(category, PALETTE["text_muted"]))
                    if "\n" in display_name:
                        script_item.setSizeHint(0, QSize(-1, 34))
                    parent_item.addChild(script_item)
                    self.tree_script_map[sid_iid] = {"script": s, "category": category}
                    self._tree_items[sid_iid] = script_item

    def _find_tree_item(self, iid):
        return self._tree_items.get(iid)

    @staticmethod
    def _item_iid(item):
        if item is None:
            return ""
        return item.data(0, Qt.ItemDataRole.UserRole) or ""

    def _format_current_function(self, category, script_name=None):
        """拼出「当前功能」的完整面包屑：一级模块 / 分类 / 脚本（如选中具体脚本）"""
        module = get_module_for_category(category) or ""
        if module and module != category:
            parts = [module, category]
        else:
            parts = [category] if category else []
        if script_name:
            parts.append(script_name)
        return " / ".join(parts)

    def _select_category(self, category):
        """选中某个功能分类（来自树节点或功能菜单）"""
        self.current_category = category
        self.current_script_name = None
        self.category_label.setText(f"当前功能: {self._format_current_function(category)}")
        # 仅展开所属一级模块；分类节点保持折叠。
        module = get_module_for_category(category)
        module_item = self._find_tree_item(f"module::{module}")
        if module_item is not None:
            module_item.setExpanded(True)
            self.script_tree.scrollToItem(module_item)
            QTimer.singleShot(
                80, lambda i=module_item: self.script_tree.scrollToItem(i)
            )
        # 清空脚本选择（避免沿用上一次选中的具体脚本）
        self.script_tree.clearSelection()
        self._rebuild_params()
        self._update_work_info()
        self._update_preview_visibility(category in EXCEL_REQUIRED_CATEGORIES)
        self._log(f"切换分类: {category}")
        self.logger.info(f"切换分类: {category}")
        if not self.is_running:
            self._set_status(f"就绪 - 当前功能: {self._format_current_function(category)}")

    def _on_tree_select(self, *args):
        """树选择事件：脚本节点 -> 选中脚本；分类节点 -> 设为当前功能并展开"""
        item = self.script_tree.currentItem()
        if item is None:
            return
        iid = self._item_iid(item)
        tree_item = self.tree_script_map.get(iid)
        if tree_item:
            self.current_category = tree_item["category"]
            self.current_script_name = tree_item["script"]["name"]
            self.category_label.setText(
                f"当前功能: {self._format_current_function(tree_item['category'], tree_item['script']['name'])}"
            )
            self._rebuild_params()
            self._update_paths_for_selected_script()
            self._update_params_for_selected_script()
        elif iid.startswith("cat::"):
            category = iid.split("::", 1)[1]
            self.current_category = category
            self.current_script_name = None
            self.category_label.setText(f"当前功能: {self._format_current_function(category)}")
            self._rebuild_params()
            self._update_paths_for_selected_script()
            self._update_category_output_panel(category)
            self._update_preview_visibility(category == "下单")
        else:
            module = iid.split("::", 1)[1]
            self.category_label.setText(f"当前功能: {self._format_current_function(module)}")
            self._update_preview_visibility(False)
        self._update_work_info()
        self.script_tree.scrollToItem(item)
        QTimer.singleShot(80, lambda i=item: self.script_tree.scrollToItem(i))

    def _on_tree_double_click(self, item=None, column=0):
        """双击树：仅当双击具体脚本节点时才执行。"""
        if item is None:
            item = self.script_tree.currentItem()
        iid = self._item_iid(item)
        if not iid or iid not in self.tree_script_map:
            self._suppress_next_release = True
            return
        self._execute_script()

    # ====================== 任务历史标签页 ======================
    def _refresh_history(self):
        """刷新任务历史：转发给历史面板（任务中心/定时任务仍按此回调刷新）"""
        if hasattr(self, "history_panel"):
            self.history_panel.refresh()

    def _clear_history(self):
        """清空任务历史（菜单栏入口，转发给历史面板）"""
        if hasattr(self, "history_panel"):
            self.history_panel.clear_history()

    # ====================== 路径与输出目录 ======================
    def _update_paths_for_selected_script(self):
        """根据当前选中的脚本更新路径显示。"""
        script = self._get_selected_script()
        if not script:
            self.txt_path.set("")
            self.xls_path.set("")
            return
        output_dir = get_output_dir(self.user_config, self.current_category)
        filename = get_script_filename(script["name"])
        self.txt_path.set(os.path.join(output_dir, f"{filename}.txt"))
        self.xls_path.set(os.path.join(output_dir, f"{filename}.xls"))

    CATEGORY_SHARED_OUTPUT = ("查询", "通知查询", "结算单", "组合申报")

    def _category_output_info(self, category):
        """返回 (可显示的目录, 说明文字)；该分类不适用时返回 (None, None)。"""
        if category not in self.CATEGORY_SHARED_OUTPUT:
            return None, None
        directory = get_output_dir(self.user_config, category)
        if category == "组合申报":
            return directory, "查询类脚本共用此目录"
        return directory, "该分类下所有脚本共用此目录，文件名按脚本自动生成"

    def _update_category_output_panel(self, category):
        """在参数面板顶部插入「分类级输出目录」一行。"""
        directory, hint = self._category_output_info(category)
        if not directory:
            return

        host_layout = self.params_host.layout()
        holder = QWidget(self.params_host)
        holder_layout = QVBoxLayout(holder)
        holder_layout.setContentsMargins(0, 0, 0, 0)
        holder_layout.setSpacing(4)

        head = QWidget(holder)
        head_layout = QHBoxLayout(head)
        head_layout.setContentsMargins(0, 0, 0, 0)
        head_layout.addWidget(QLabel("输出目录:", head))
        path_var = StringVar(value=directory)
        path_edit = self._new_line_edit(head, path_var)
        head_layout.addWidget(path_edit, 1)
        btn_open = QPushButton("打开目录", head)
        btn_open.clicked.connect(lambda _checked=False, d=directory: self._open_output_dir(d))
        btn_change = QPushButton("更改…", head)
        btn_change.clicked.connect(
            lambda _checked=False, c=category, v=path_var: self._change_category_dir(c, v)
        )
        head_layout.addWidget(btn_open)
        head_layout.addWidget(btn_change)
        holder_layout.addWidget(head)

        hint_label = QLabel(hint, holder)
        hint_label.setObjectName("hintLabel")
        holder_layout.addWidget(hint_label)
        line = QFrame(holder)
        line.setFrameShape(QFrame.Shape.HLine)
        holder_layout.addWidget(line)

        host_layout.insertWidget(0, holder)

    def _open_output_dir(self, directory):
        """打开输出目录；不存在时先创建（默认桌面目录通常存在）。"""
        try:
            if directory and not os.path.isdir(directory):
                os.makedirs(directory, exist_ok=True)
            open_path(directory)
        except Exception as exc:
            show_warning(self, "提示", f"无法打开目录：{exc}")

    def _change_category_dir(self, category, path_var):
        """更改整个分类的输出目录，并同步刷新该分类下各脚本的路径显示。"""
        current = path_var.get() or get_output_dir(self.user_config, category)
        path = get_existing_directory(
            self,
            f"选择「{category}」分类的输出目录",
            current if os.path.isdir(current) else "",
        )
        if not path:
            return
        path = path.replace("/", "\\")
        set_output_dir(self.user_config, category, path)
        save_user_config(self.user_config)
        self._log(f"[配置] 已更新{category}输出目录: {path}")
        self._rebuild_params()
        self._update_paths_for_selected_script()
        if self.current_script_name is None:
            self._update_category_output_panel(category)

    # ====================== 参数面板 ======================
    def _clear_params(self):
        _clear_layout(self.params_frame.layout())

    def _rebuild_params(self):
        """根据分类重建参数配置面板"""
        self._clear_params()
        # 清掉上一次「分类级输出目录」行。该行由 insertWidget(0, ...) 插入，
        # 会把 params_frame 挤到索引 1；必须按对象身份排除，不能只按位置删。
        host_layout = self.params_host.layout()
        for index in reversed(range(host_layout.count())):
            item = host_layout.takeAt(index)
            widget = item.widget()
            if widget is self.params_frame:
                host_layout.insertWidget(index, self.params_frame)
                continue
            if widget is not None:
                widget.hide()
                widget.setParent(None)
                widget.deleteLater()
                continue
            child = item.layout()
            if child is not None:
                _clear_layout(child)
                child.deleteLater()

        if self.current_category == "查询":
            self._build_query_params()
        elif self.current_category == "通知查询":
            self._build_query_params()
        elif self.current_category == "结算单":
            self._build_query_params()
        elif self.current_category == "下单":
            self._build_order_params()
        elif self.current_category == "协议行权":
            self._build_order_params()
        elif self.current_category == "组合申报":
            self._build_combo_params()
        elif self.current_category == "交易系统设置":
            if self._is_capture_script_selected():
                self._build_capture_params()
            else:
                self._build_settings_params()
        elif self.current_category in SUPER_STRATEGY_CATEGORIES:
            self._build_super_strategy_params()

    def _update_params_for_selected_script(self):
        """根据选中的脚本更新参数面板"""
        if self.current_category not in ("下单", "组合申报", "协议行权"):
            self._update_preview_visibility(False)
            return
        script = self._get_selected_script()
        if not script:
            return

        self._clear_params()

        if self.current_category == "下单":
            order_script_name = get_script_filename(script["name"])
            if order_script_name in ("期权下单_一键导出", "全选撤单"):
                self._update_preview_visibility(False)
            else:
                self._update_preview_visibility(True)

            if order_script_name == "全选撤单":
                label = QLabel("该功能无需参数配置，点击执行即可。", self.params_frame)
                label.setObjectName("hintLabel")
                self.params_frame.layout().addWidget(label, 0, 0, 1, 3)
            elif order_script_name == "期权下单_一键导出":
                self._build_export_params()
            else:
                self._build_order_params()
        elif self.current_category == "组合申报":
            self._update_preview_visibility(False)
            self._build_combo_params()
        elif self.current_category == "协议行权":
            if script_needs_excel(self.current_category, script["name"]):
                self._update_preview_visibility(True)
                self._build_order_params()
            else:
                self._update_preview_visibility(False)
                self._build_query_params()

    def _add_export_format_radios(self, grid, row):
        grid.addWidget(QLabel("导出格式:", self.params_frame), row, 0)
        for col, (text, value) in enumerate((("TXT", "txt"), ("XLS", "xls")), start=1):
            radio = QRadioButton(text, self.params_frame)
            radio.setChecked(self.export_format.get() == value)
            radio.toggled.connect(
                lambda checked, v=value: self.export_format.set(v) if checked else None
            )
            grid.addWidget(radio, row, col)

    def _add_path_row(self, grid, row, label_text, var, ext):
        grid.addWidget(QLabel(label_text, self.params_frame), row, 0)
        edit = self._new_line_edit(self.params_frame, var)
        grid.addWidget(edit, row, 1)
        btn = QPushButton("浏览", self.params_frame)
        btn.clicked.connect(lambda _checked=False, v=var, e=ext: self._browse_path(v, e))
        grid.addWidget(btn, row, 2)

    def _add_auto_open_row(self, grid, row):
        grid.addWidget(QLabel("自动打开文件:", self.params_frame), row, 0)
        check = QCheckBox("导出后自动打开", self.params_frame)
        self._bind_checkbox(check, self.auto_open)
        grid.addWidget(check, row, 1, 1, 2)

    def _build_query_params(self):
        """查询类参数"""
        grid = self.params_frame.layout()
        self._add_export_format_radios(grid, 0)
        self._add_auto_open_row(grid, 1)
        self._add_path_row(grid, 2, "TXT输出路径:", self.txt_path, ".txt")
        self._add_path_row(grid, 3, "XLS输出路径:", self.xls_path, ".xls")
        grid.setColumnStretch(1, 1)

    def _build_order_params(self):
        """下单参数"""
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("Excel文件:", self.params_frame), 0, 0)
        edit = self._new_line_edit(self.params_frame, self.xlsx_file)
        grid.addWidget(edit, 0, 1)
        btn = QPushButton("选择文件", self.params_frame)
        btn.clicked.connect(self._browse_xlsx)
        grid.addWidget(btn, 0, 2)
        grid.setColumnStretch(1, 1)

    def _build_combo_params(self):
        """组合申报参数：根据选中的脚本显示不同参数"""
        script = self._get_selected_script()
        if script and script["name"] in self.COMBO_AUTO_SCRIPTS:
            self._build_combo_auto_params()
        else:
            self._build_combo_query_params()

    def _build_combo_auto_params(self):
        """组合申报/拆分申报全自动：委托数量。"""
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("委托数量:", self.params_frame), 0, 0)
        spin = QSpinBox(self.params_frame)
        spin.setRange(1, 999)
        self._bind_spinbox(spin, self.order_qty)
        grid.addWidget(spin, 0, 1)
        hint = QLabel("该脚本不导出文件，无需设置输出目录。", self.params_frame)
        hint.setObjectName("hintLabel")
        grid.addWidget(hint, 1, 0, 1, 2)
        grid.setColumnStretch(1, 1)

    def _build_combo_query_params(self):
        """组合策略查询类脚本：导出格式 / 路径 / 自动打开"""
        grid = self.params_frame.layout()
        self._add_export_format_radios(grid, 0)
        self._add_path_row(grid, 1, "TXT输出路径:", self.txt_path, ".txt")
        self._add_path_row(grid, 2, "XLS输出路径:", self.xls_path, ".xls")
        self._add_auto_open_row(grid, 3)
        grid.setColumnStretch(1, 1)

    def _build_settings_params(self):
        """交易系统设置参数 - 输出路径可自定义"""
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("输出路径:", self.params_frame), 0, 0)
        edit = self._new_line_edit(self.params_frame, self.settings_output_dir)
        grid.addWidget(edit, 0, 1)
        btn = QPushButton("浏览", self.params_frame)
        btn.clicked.connect(self._browse_settings_dir)
        grid.addWidget(btn, 0, 2)
        hint = QLabel(
            "测试报告与截图将保存到该目录下（reports / screenshots 子目录）",
            self.params_frame,
        )
        hint.setObjectName("hintLabel")
        grid.addWidget(hint, 1, 0, 1, 3)
        grid.setColumnStretch(1, 1)

    def _build_super_strategy_params(self):
        """超级策略参数：标的选择及是否在开仓前点击"加入标的"。"""
        script = self._get_selected_script() if getattr(self, "script_tree", None) else None
        if script and script["name"] in self.SUPER_STRATEGY_COMBO_SCRIPTS:
            self._build_combination_declare_params()
            return
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("超级策略标的:", self.params_frame), 0, 0)
        combo = QComboBox(self.params_frame)
        combo.addItems(SUPER_STRATEGY_UNDERLYINGS)
        combo.setCurrentText(self.super_strategy_underlying.get())
        combo.currentTextChanged.connect(self.super_strategy_underlying.set)
        grid.addWidget(combo, 0, 1)
        check = QCheckBox("加入标的（可选）", self.params_frame)
        self._bind_checkbox(check, self.super_add_underlying)
        grid.addWidget(check, 1, 0, 1, 2)
        hint = QLabel(
            "执行顺序：选择ETF标的 → 选择策略 → 可选加入标的 → 一键开仓。",
            self.params_frame,
        )
        hint.setObjectName("hintLabel")
        grid.addWidget(hint, 2, 0, 1, 2)
        warn = QLabel("注意：选择加入标的请先手动登录。", self.params_frame)
        warn.setObjectName("errorLabel")
        grid.addWidget(warn, 3, 0, 1, 2)
        grid.setColumnStretch(1, 1)

    def _build_combination_declare_params(self):
        """组合申报（超级策略分类）参数面板：市场 / 策略（复选）/ 组合数量。"""
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("市场（可多选）:", self.params_frame), 0, 0)

        market_row = QWidget(self.params_frame)
        market_layout = QHBoxLayout(market_row)
        market_layout.setContentsMargins(0, 0, 0, 0)
        for market in SUPER_STRATEGY_COMBO_MARKETS:
            check = QCheckBox(market, market_row)
            self._bind_checkbox(check, self.super_combo_market_vars[market])
            market_layout.addWidget(check)
        market_layout.addSpacing(6)
        btn_all = QPushButton("全选", market_row)
        btn_none = QPushButton("全不选", market_row)
        btn_all.clicked.connect(lambda: self._toggle_combo_checkboxes("market", True))
        btn_none.clicked.connect(lambda: self._toggle_combo_checkboxes("market", False))
        market_layout.addWidget(btn_all)
        market_layout.addWidget(btn_none)
        market_layout.addStretch(1)
        grid.addWidget(market_row, 0, 1)

        grid.addWidget(QLabel("策略（可多选，逐个组合）:", self.params_frame), 1, 0)
        strategy_box = QWidget(self.params_frame)
        strategy_layout = QVBoxLayout(strategy_box)
        strategy_layout.setContentsMargins(0, 0, 0, 0)
        strategy_layout.setSpacing(2)
        for strategy in SUPER_STRATEGY_COMBO_STRATEGIES:
            check = QCheckBox(strategy, strategy_box)
            self._bind_checkbox(check, self.super_combo_strategy_vars[strategy])
            strategy_layout.addWidget(check)
        strategy_actions = QWidget(strategy_box)
        strategy_actions_layout = QHBoxLayout(strategy_actions)
        strategy_actions_layout.setContentsMargins(0, 4, 0, 0)
        btn_all = QPushButton("全选", strategy_actions)
        btn_none = QPushButton("全不选", strategy_actions)
        btn_all.clicked.connect(lambda: self._toggle_combo_checkboxes("strategy", True))
        btn_none.clicked.connect(lambda: self._toggle_combo_checkboxes("strategy", False))
        strategy_actions_layout.addWidget(btn_all)
        strategy_actions_layout.addWidget(btn_none)
        strategy_actions_layout.addStretch(1)
        strategy_layout.addWidget(strategy_actions)
        grid.addWidget(strategy_box, 1, 1)

        grid.addWidget(QLabel("组合数量:", self.params_frame), 2, 0)
        spin = QSpinBox(self.params_frame)
        spin.setRange(1, 9999)
        self._bind_spinbox(spin, self.super_combo_qty)
        grid.addWidget(spin, 2, 1)

        hint = QLabel(
            "勾选多个市场/策略时，会按“市场 × 策略”逐个打开组合申报并组合；\n"
            "合约一 / 合约二 由运行期按持仓派生，无需在此选择。",
            self.params_frame,
        )
        hint.setObjectName("hintLabel")
        grid.addWidget(hint, 3, 0, 1, 2)
        grid.setColumnStretch(1, 1)

    def _toggle_combo_checkboxes(self, target: str, value: bool) -> None:
        """全选/全不选组合申报的复选框。"""
        vars_dict = (
            self.super_combo_market_vars
            if target == "market"
            else self.super_combo_strategy_vars
        )
        for var in vars_dict.values():
            var.set(value)

    # ====================== 抓取自定义标准 ======================
    def _is_capture_script_selected(self) -> bool:
        """当前选中的脚本是否为"抓取自定义标准"（按元数据标记判断）"""
        script = self._get_selected_script()
        if not script:
            return False
        return bool(script.get("capture_standard"))

    def _capturable_panels(self):
        """当前客户端下可抓取的交易系统设置面板（按 clients.json 的 unsupported 动态过滤）。"""
        client = get_client(self.client_id) if self.client_id else None
        unsupported = set((client or {}).get("unsupported", []) or [])
        out = []
        for name in CAPTURE_STANDARD_PANELS:
            if name in unsupported:
                continue
            if f"\\交易系统设置\\{name}" in unsupported:
                continue
            out.append(name)
        return out

    def _build_capture_params(self):
        """抓取自定义标准 - 勾选要抓取的面板（按当前客户端动态过滤不支持的面板）"""
        panels = self._capturable_panels()
        grid = self.params_frame.layout()

        head = QWidget(self.params_frame)
        head_layout = QHBoxLayout(head)
        head_layout.setContentsMargins(0, 2, 0, 8)
        head_layout.addWidget(QLabel("选择要抓取的面板:", head))
        head_layout.addStretch(1)
        btn_all = QPushButton("全选", head)
        btn_none = QPushButton("全不选", head)
        btn_all.clicked.connect(lambda: self._set_capture_all(True))
        btn_none.clicked.connect(lambda: self._set_capture_all(False))
        head_layout.addWidget(btn_all)
        head_layout.addWidget(btn_none)
        grid.addWidget(head, 0, 0, 1, 2)

        if not panels:
            hint = QLabel("当前客户端不支持任何可抓取的面板。", self.params_frame)
            hint.setObjectName("hintLabel")
            grid.addWidget(hint, 1, 0, 1, 2)
            return

        cols = 2
        for idx, name in enumerate(panels):
            var = self.capture_panels.get(name)
            if var is None:
                var = BooleanVar(value=True)
                self.capture_panels[name] = var
            check = QCheckBox(name, self.params_frame)
            self._bind_checkbox(check, var)
            row, col = divmod(idx, cols)
            grid.addWidget(check, 1 + row, col)

        checkbox_rows = (len(panels) + cols - 1) // cols
        act_row = QWidget(self.params_frame)
        act_layout = QHBoxLayout(act_row)
        act_layout.setContentsMargins(0, 12, 0, 0)
        btn_standard = QPushButton("打开标准文件夹", act_row)
        btn_restore = QPushButton("恢复默认(删除选中面板JSON)", act_row)
        btn_standard.clicked.connect(self._open_standard_folder)
        btn_restore.clicked.connect(self._restore_default_standards)
        act_layout.addWidget(btn_standard)
        act_layout.addWidget(btn_restore)
        act_layout.addStretch(1)
        grid.addWidget(act_row, 1 + checkbox_rows, 0, 1, 2)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)

    def _set_capture_all(self, value: bool):
        """全选 / 全不选（仅作用于当前客户端可见的面板）"""
        for name in self._capturable_panels():
            var = self.capture_panels.get(name)
            if var is not None:
                var.set(value)

    def _open_standard_folder(self):
        """打开当前客户端的标准目录，便于查看/手动删除 JSON。"""
        client_dir = STANDARD_ROOT / (self.client_id or "default")
        try:
            open_path(client_dir)
            return
        except FileNotFoundError:
            pass
        try:
            open_path(STANDARD_ROOT)
        except FileNotFoundError:
            show_info(self, "提示", "标准目录尚不存在（尚未抓取过任何自定义标准）。")

    def _restore_default_standards(self):
        """删除勾选面板在当前客户端的自定义标准 JSON，恢复到默认/兜底标准。"""
        selected = [
            n for n in self._capturable_panels()
            if self.capture_panels.get(n) and self.capture_panels[n].get()
        ]
        if not selected:
            show_warning(self, "提示", "请先勾选要恢复默认的面板")
            return
        client_name = get_client_name(self.client_id)
        detail = "\n".join(f"  · {n}" for n in selected)
        ans = ask_yes_no(
            self,
            "确认恢复默认",
            f"将删除以下 {len(selected)} 个面板在当前客户端（{client_name}）的\n"
            f"自定义标准 JSON，恢复到默认/兜底标准：\n\n{detail}\n\n"
            f"（删除前会自动备份为 .json.bak，可手动还原）",
        )
        if not ans:
            return
        deleted = []
        for name in selected:
            path = resolve_standard_path(name, self.client_id or "default")
            if path.is_file():
                try:
                    shutil.copy2(path, path.with_suffix(".json.bak"))
                    path.unlink()
                    deleted.append(name)
                except Exception as exc:  # noqa: BLE001
                    show_error(self, "错误", f"删除 {name} 标准失败: {exc}")
        if deleted:
            show_info(self, "完成", f"已恢复默认标准：{', '.join(deleted)}")
        else:
            show_info(self, "完成", "所选面板当前没有自定义标准，已是默认状态。")

    def _build_export_params(self):
        """期权下单_一键导出 参数配置"""
        self._clear_params()
        grid = self.params_frame.layout()
        grid.addWidget(QLabel("导出目标:", self.params_frame), 0, 0)
        check_pos = QCheckBox("持仓", self.params_frame)
        self._bind_checkbox(check_pos, self.export_target_position)
        grid.addWidget(check_pos, 0, 1)
        check_order = QCheckBox("委托", self.params_frame)
        self._bind_checkbox(check_order, self.export_target_order)
        grid.addWidget(check_order, 0, 2)

        grid.addWidget(QLabel("输出目录:", self.params_frame), 1, 0)
        edit = self._new_line_edit(self.params_frame, self.export_output_dir)
        grid.addWidget(edit, 1, 1)
        btn = QPushButton("浏览", self.params_frame)
        btn.clicked.connect(self._browse_export_dir)
        grid.addWidget(btn, 1, 2)

        hint = QLabel("文件名格式: 期权下单(新)-持仓-20260629.xls", self.params_frame)
        hint.setObjectName("hintLabel")
        grid.addWidget(hint, 2, 0, 1, 3)
        grid.setColumnStretch(1, 1)

    # ====================== 文件/目录选择与预览 ======================
    def _browse_path(self, var, ext):
        """浏览选择文件路径"""
        initial_dir = get_output_dir(self.user_config, self.current_category)
        current = var.get()
        if current and os.path.basename(current):
            initial_file = os.path.basename(current)
        else:
            script = self._get_selected_script()
            if script:
                initial_file = get_script_filename(script["name"]) + ext
            else:
                initial_file = "output" + ext

        path = get_save_file(
            self,
            "保存文件",
            initial_dir,
            initial_file,
            ext,
            [("所有文件", ["*.*"]), (f"{ext.upper()} 文件", [f"*{ext}"])],
        )
        if path:
            var.set(path)
            new_dir = os.path.dirname(path)
            if new_dir != get_output_dir(self.user_config, self.current_category):
                set_output_dir(self.user_config, self.current_category, new_dir)
                save_user_config(self.user_config)
                self._log(f"[配置] 已更新{self.current_category}输出目录: {new_dir}")

    def _browse_xlsx(self):
        """选择Excel文件"""
        path = get_open_file(
            self,
            "选择Excel配置文件",
            "",
            "Excel 文件 (*.xlsx *.xls);;所有文件 (*.*)",
        )
        if path:
            self.xlsx_file.set(path)
            self._log(f"已选择Excel文件: {path}")
            self._preview_excel(path)

    def _browse_export_dir(self):
        """选择导出目录"""
        path = get_existing_directory(self, "选择导出目录", self.export_output_dir.get())
        if path:
            self.export_output_dir.set(path)
            self._log(f"已设置导出目录: {path}")

    def _browse_settings_dir(self):
        """选择交易系统设置输出目录"""
        path = get_existing_directory(self, "选择输出目录", self.settings_output_dir.get())
        if path:
            self.settings_output_dir.set(path)
            set_output_dir(self.user_config, "交易系统设置", path)
            save_user_config(self.user_config)
            self._log(f"[配置] 已更新交易系统设置输出目录: {path}")
            if hasattr(self, "report_center"):
                self.report_center.refresh_batches()

    def _update_work_info(self):
        """根据当前分类/脚本更新「执行说明」，把工作区留白变成上下文信息。"""
        hints = {
            "查询": "选择查询脚本后设置导出格式与输出目录。执行前请确认客户端已登录，且输出目录可写。",
            "通知查询": "选择通知查询脚本后设置导出参数。执行前请确认客户端已登录，通知列表已加载。",
            "下单": "请先选择 Excel 模板并确认委托数量；执行前确认客户端已登录、行情与持仓已刷新。",
            "协议行权": "按脚本要求选择模板或查询条件；执行前确认客户端已登录且标的合约可用。",
            "组合申报": "按脚本要求填写目标合约与数量；执行前确认客户端已登录，组合持仓已刷新。",
            "交易系统设置": "选择检查或抓取脚本后设置输出目录；抓取自定义标准前会自动生成 .bak 备份。",
            "超级策略": "选择标的后按提示执行；加入标的前请手动登录客户端，避免开仓失败。",
            "结算单": "选择结算单查询脚本后设置导出目录；执行前请确认客户端已登录。",
        }
        name = self.current_script_name or ""
        if "撤单" in name:
            hint = "该功能无需 Excel 与参数，点击执行即可撤销当前全部委托。"
        elif "一键导出" in name:
            hint = "设置输出目录后执行，工具会把查询结果导出为 TXT/Excel，无需 Excel 模板。"
        else:
            hint = hints.get(
                self.current_category,
                "选择左侧功能与脚本后，在此查看参数并执行。执行前请确认客户端已登录。",
            )
        self.work_info_label.setText(hint)

        script = self._get_selected_script()
        if script:
            self.work_info_meta.setText(
                f"当前脚本: {script.get('name', '')}\n脚本路径: {script.get('path', '')}"
            )
        else:
            self.work_info_meta.setText("当前脚本: 未选择具体脚本（当前为分类视图）")
        self._update_work_flow()

    def _update_work_flow(self):
        """更新执行流程说明；不需要 Excel 预览的分类用它填充工作区。"""
        name = self.current_script_name or ""
        if "撤单" in name:
            steps = [
                "1. 确认客户端已登录且处于可交易时段",
                "2. 点击“执行”撤销当前全部委托",
                "3. 在右侧“运行日志”核对撤单结果",
            ]
        elif "一键导出" in name:
            steps = [
                "1. 勾选导出目标并设置输出目录",
                "2. 点击“执行”生成导出文件",
                "3. 在右侧“运行日志”确认文件路径",
            ]
        else:
            flows = {
                "查询": [
                    "1. 选择查询脚本并设置导出格式",
                    "2. 确认输出目录可写",
                    "3. 点击“执行”查询并导出结果",
                    "4. 在右侧“运行日志”查看进度",
                ],
                "通知查询": [
                    "1. 选择通知查询脚本",
                    "2. 确认客户端通知列表已加载",
                    "3. 点击“执行”导出通知",
                    "4. 在输出目录查看结果文件",
                ],
                "组合申报": [
                    "1. 选择组合申报脚本",
                    "2. 准备目标合约与数量",
                    "3. 点击“执行”提交申报",
                    "4. 在右侧日志核对结果",
                ],
                "交易系统设置": [
                    "1. 选择检查或抓取脚本",
                    "2. 设置报告输出目录",
                    "3. 点击“执行”运行检查",
                    "4. 在“报告中心”查看批次结果",
                ],
                "超级策略": [
                    "1. 选择标的与策略脚本",
                    "2. 如需加入标的，勾选“加入标的”",
                    "3. 点击“执行”运行策略",
                    "4. 在右侧日志查看开仓结果",
                ],
                "结算单": [
                    "1. 选择结算单查询脚本",
                    "2. 设置导出目录",
                    "3. 点击“执行”生成结算单",
                    "4. 在输出目录查看结果文件",
                ],
            }
            steps = flows.get(
                self.current_category,
                [
                    "1. 在左侧选择功能与脚本",
                    "2. 按提示填写必要参数",
                    "3. 点击“执行”运行脚本",
                    "4. 在右侧查看日志与结果",
                ],
            )
        self.work_flow_label.setText("\n".join(steps))

    def _set_preview_info(self, text, tone="hint"):
        """设置预览提示文字与语义色，避免零散 QSS。"""
        names = {"hint": "hintLabel", "error": "errorLabel", "success": "successLabel"}
        self.preview_info.setObjectName(names.get(tone, "hintLabel"))
        self.preview_info.setText(text)
        self.preview_info.style().unpolish(self.preview_info)
        self.preview_info.style().polish(self.preview_info)

    def _preview_excel(self, filepath: str):
        """读取Excel并显示到 QTableView 预览模型。"""
        if not filepath:
            self.preview_model.set_data([], [])
            self._set_preview_info("选择Excel文件后显示数据预览")
            return
        if not HAS_OPENPYXL:
            self._set_preview_info(
                "未安装 openpyxl，无法预览。请运行: pip install openpyxl", "error"
            )
            return

        self.preview_model.set_data([], [])
        try:
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
            try:
                first_row = next(rows_iter)
            except StopIteration:
                self._set_preview_info("Excel文件无任何数据", "error")
                wb.close()
                return

            if not first_row or all(v is None for v in first_row):
                self._set_preview_info("Excel文件无表头或为空", "error")
                wb.close()
                return

            headers = [str(v) if v is not None else "" for v in first_row]
            if all(h == "" for h in headers):
                self._set_preview_info("Excel文件无表头或为空", "error")
                wb.close()
                return

            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or all(v is None for v in row):
                    continue
                vals = [str(v) if v is not None else "" for v in row]
                while len(vals) < len(headers):
                    vals.append("")
                rows.append(vals[:len(headers)])
                if len(rows) >= 50:
                    break

            total_rows = sum(
                1 for r in ws.iter_rows(min_row=2, values_only=True)
                if r and any(v is not None for v in r)
            )
            self.preview_model.set_data(headers, rows)
            show_note = (
                f"（共{total_rows}行，仅显示前50行）"
                if total_rows > 50 else f"（共{total_rows}行）"
            )
            self._set_preview_info(
                f"字段: {len(headers)} 个 | 数据: {show_note}", "success"
            )
            wb.close()
        except Exception as e:
            self._set_preview_info(f"读取失败: {e}", "error")
            self._log(f"[预览] Excel读取失败: {e}")

    def _update_preview_visibility(self, show):
        """显示/隐藏数据预览面板；隐藏时改显执行流程并清空 Excel 选择。"""
        show = bool(show)
        self.preview_frame.setVisible(show)
        self.work_flow_frame.setVisible(not show)
        if show:
            return
        self.preview_model.set_data([], [])
        self._set_preview_info("选择Excel文件后显示数据预览")
        self.xlsx_file.set("")

    def _get_selected_script(self):
        """获取选中的脚本（仅当树中选中具体脚本节点时返回）"""
        item = self.script_tree.currentItem()
        if item is None:
            return None
        tree_item = self.tree_script_map.get(self._item_iid(item))
        return tree_item["script"] if tree_item else None

    # ====================== 脚本树 -> 任务队列 拖拽 ======================
    def _tree_hit_iid(self, pos):
        item = self.script_tree.itemAt(pos)
        return item, self._item_iid(item)

    def _on_list_drag_start(self, event):
        """从树中开始拖拽（记录待拖出的脚本、分类或一级模块）"""
        self._drag_script = None
        self._drag_category = None
        self._drag_module = None
        self._drag_active = False
        self._drag_occurred = False
        self._drag_iid = None
        self._press_open_state = None
        self._suppress_next_release = False
        if self.task_center is None or self.task_center.is_running:
            return
        pos = self._event_pos(event)
        item, iid = self._tree_hit_iid(pos)
        if not iid:
            return
        self._drag_iid = iid
        # 记录按下时的展开状态：点在展开指示器上时 Qt 默认已翻转，
        # 释放时据此判断是否已翻转过，避免展开/折叠被处理两次。
        self._press_open_state = item.isExpanded()
        if iid.startswith("module::"):
            module = iid.split("::", 1)[1]
            if module in MODULE_GROUPS:
                self._drag_module = module
                self._drag_start_y = pos.y()
            return
        if iid.startswith("cat::"):
            self._drag_category = iid.split("::", 1)[1]
            self._drag_start_y = pos.y()
            return
        tree_item = self.tree_script_map.get(iid)
        if tree_item is None:
            return
        self._drag_script = dict(tree_item["script"])
        self._drag_script["category"] = tree_item["category"]
        self._drag_start_y = pos.y()

    def _drop_viewport_pos(self, event):
        """把全局鼠标位置映射到任务中心树的 viewport 坐标系。"""
        tc = self.task_center
        if tc is None:
            return None, None
        viewport = tc.tree.viewport()
        local = viewport.mapFromGlobal(self._event_global_pos(event))
        return local, viewport.rect().contains(local)

    def _on_list_drag_motion(self, event):
        """拖动过程中：超过阈值视为拖拽；拖入默认追加到队列末尾。"""
        if (self._drag_script is None and self._drag_category is None
                and self._drag_module is None):
            return
        pos = self._event_pos(event)
        if abs(pos.y() - self._drag_start_y) < 6:
            return
        self._drag_active = True
        self._drag_occurred = True
        tc = self.task_center
        if tc is None:
            return
        local, inside = self._drop_viewport_pos(event)
        if inside:
            viewport = tc.tree.viewport()
            tc._update_drop_indicator(local.y() + viewport.pos().y(), at_end=True)
        else:
            tc._hide_drop_indicator()

    def _on_list_drag_end(self, event):
        """列表框内释放：若不在队列上方则取消拖拽状态"""
        tc = self.task_center
        _local, over_tree = self._drop_viewport_pos(event)
        if not over_tree:
            self._drag_script = None
            self._drag_category = None
            self._drag_module = None
            self._drag_active = False
            if tc is not None:
                tc._hide_drop_indicator()
        # 在队列上方释放时保留状态，交由 _on_global_drop 处理落点与清理

    def _on_global_drop(self, event):
        """全局捕获释放：处理从脚本列表拖入队列（默认追加到末尾）。"""
        script = self._drag_script
        category = self._drag_category
        module = self._drag_module
        active = self._drag_active
        self._drag_script = None
        self._drag_category = None
        self._drag_module = None
        self._drag_active = False
        tc = self.task_center
        if tc is not None:
            tc._hide_drop_indicator()
        if not active or tc is None:
            return
        if tc.is_running:
            return
        local, inside = self._drop_viewport_pos(event)
        if inside:
            tree_y = local.y()  # task_center.tree.viewport() 坐标系
            if module:
                tc.add_module_from_drop(module, tree_y)
            elif category:
                tc.add_category_from_drop(category, tree_y)
            elif script is not None:
                tc.add_script_from_drop(script, tree_y)

    def _on_tree_release(self, event):
        """鼠标抬起时展开/折叠分类节点；拖拽中不切换。"""
        if getattr(self, "_drag_occurred", False):
            self._drag_occurred = False
            return
        iid = getattr(self, "_drag_iid", None)
        if not iid or not iid.startswith(("cat::", "module::")):
            return
        item = self._find_tree_item(iid)
        if item is None:
            return
        press_open = getattr(self, "_press_open_state", None)
        if press_open is not None and item.isExpanded() != press_open:
            # Qt 默认绑定（点展开箭头）已经翻转过，不再重复切换
            self._press_open_state = None
            return
        self._press_open_state = None
        current_iid = self._item_iid(self.script_tree.currentItem())
        if current_iid != iid:
            return
        if getattr(self, "_suppress_next_release", False):
            self._suppress_next_release = False
            return
        item.setExpanded(not item.isExpanded())
        self.script_tree.scrollToItem(item)
        QTimer.singleShot(80, lambda i=item: self.script_tree.scrollToItem(i))

    def eventFilter(self, obj, event):
        """应用级事件过滤：脚本树拖拽 + 全局鼠标释放落点判定。"""
        try:
            script_viewport = self.script_tree.viewport()
        except AttributeError:
            script_viewport = None
        on_script_tree = obj is self.script_tree or (
            script_viewport is not None and obj is script_viewport
        )
        if on_script_tree:
            if event.type() == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.LeftButton:
                self._on_list_drag_start(event)
            elif event.type() == QEvent.Type.MouseMove and event.buttons() & Qt.MouseButton.LeftButton:
                self._on_list_drag_motion(event)
            elif event.type() == QEvent.Type.MouseButtonRelease and event.button() == Qt.MouseButton.LeftButton:
                self._on_list_drag_end(event)
                self._on_tree_release(event)
        if event.type() == QEvent.Type.MouseButtonRelease and event.button() == Qt.MouseButton.LeftButton:
            self._on_global_drop(event)
        return False

    # ====================== 执行编排 ======================
    def _execute_script(self):
        """执行脚本"""
        if self.is_running:
            show_warning(self, "提示", "有脚本正在运行中，请先停止")
            return
        if self._task_mode:
            show_warning(self, "提示", "任务中心正在顺序执行中，请先停止")
            return

        script = self._get_selected_script()
        if not script:
            show_warning(self, "提示", "请先选择一个脚本")
            return

        if not os.path.exists(script["path"]):
            show_error(self, "错误", f"脚本文件不存在:\n{script['path']}")
            return

        order_script_name = get_script_filename(script["name"])
        if script_needs_excel(self.current_category, script["name"]) and not self.xlsx_file.get():
            show_warning(self, "提示", "请先选择Excel配置文件")
            return

        if self.current_category == "交易系统设置" and self._is_capture_script_selected():
            selected_panels = [n for n in self._capturable_panels()
                               if self.capture_panels.get(n) and self.capture_panels[n].get()]
            if not selected_panels:
                show_warning(self, "提示", "请至少勾选一个要抓取的面板")
                return

        export_targets = []
        if order_script_name == "期权下单_一键导出":
            if self.export_target_position.get():
                export_targets.append("持仓")
            if self.export_target_order.get():
                export_targets.append("委托")
            if not export_targets:
                show_warning(self, "提示", "请至少选择一个导出目标（持仓或委托）")
                return

        # 保存当前配置
        self.user_config["export_format"] = self.export_format.get()
        self.user_config["auto_open"] = self.auto_open.get()
        self.user_config["super_add_underlying"] = self.super_add_underlying.get()
        self.user_config["super_strategy_underlying"] = self.super_strategy_underlying.get()
        if self.current_category == "交易系统设置":
            set_output_dir(self.user_config, "交易系统设置", self.settings_output_dir.get())
        save_user_config(self.user_config)

        if self.current_category in ("查询", "通知查询", "结算单") and not self.txt_path.get():
            self._update_paths_for_selected_script()

        params = self.collect_params(export_targets)
        if self.current_category == "交易系统设置":
            if self._is_capture_script_selected():
                self._single_settings_batch = None
            else:
                batch_item = {
                    "category": "交易系统设置",
                    "script_name": script["name"],
                    "script_path": script["path"],
                    "params": params,
                    "status": TaskCenter.ST_PENDING,
                }
                try:
                    self._single_settings_batch = self.begin_settings_batch(
                        "单独运行", [batch_item]
                    )
                except OSError as exc:
                    show_error(self, "报告中心", f"无法创建报告批次:\n{exc}")
                    return
                params.update(batch_item.get("_settings_runtime", {}))
                self._single_stop_requested = False
        task = Task(script, self.current_category, params)

        self.is_running = True
        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)

        self._set_status(f"正在运行: {script['name']}", running=True)

        self._log(f"\n{'='*60}")
        self._log(f"开始执行: {script['name']}")
        self._log(f"脚本路径: {script['path']}")

        if self.current_category in ("查询", "通知查询", "结算单"):
            self._log(f"导出格式: {self.export_format.get().upper()}")
            self._log(f"自动打开: {'是' if self.auto_open.get() else '否'}")
            self._log(f"TXT路径: {self.txt_path.get()}")
            self._log(f"XLS路径: {self.xls_path.get()}")
        elif self.current_category in ("下单", "协议行权"):
            if order_script_name == "期权下单_一键导出":
                self._log(f"导出目标: {', '.join(export_targets)}")
                self._log(f"输出目录: {self.export_output_dir.get()}")
                self._log(f"文件名格式: 期权下单(新)-持仓-20260629.xls")
            elif script_needs_excel(self.current_category, script["name"]):
                self._log(f"Excel文件: {self.xlsx_file.get()}")
        elif self.current_category == "组合申报":
            if script["name"] in self.COMBO_AUTO_SCRIPTS:
                self._log(f"委托数量: {self.order_qty.get()}")
                self._log("运行模式: 正式申报（全量遍历）")
            else:
                self._log(f"导出格式: {self.export_format.get().upper()}")
                self._log(f"自动打开: {'是' if self.auto_open.get() else '否'}")
                self._log(f"TXT路径: {self.txt_path.get()}")
                self._log(f"XLS路径: {self.xls_path.get()}")
        elif self.current_category == "交易系统设置":
            if self._is_capture_script_selected():
                self._log(f"抓取面板: {', '.join(n for n in self._capturable_panels() if self.capture_panels.get(n) and self.capture_panels[n].get())}")
            else:
                self._log(f"输出路径: {self.settings_output_dir.get()}")
        elif self.current_category in SUPER_STRATEGY_CATEGORIES:
            if script["name"] in self.SUPER_STRATEGY_COMBO_SCRIPTS:
                markets = [m for m, v in self.super_combo_market_vars.items() if v.get()]
                strategies = [s for s, v in self.super_combo_strategy_vars.items() if v.get()]
                self._log(f"市场: {', '.join(markets) or '(未选)'}")
                self._log(f"策略: {', '.join(strategies) or '(未选)'}")
                self._log(f"组合数量: {self.super_combo_qty.get()}")
                self._log(f"将依次组合 {len(markets) * len(strategies)} 个组合")
                self._log("合约一/合约二: 运行期按持仓派生")
            else:
                self._log(f"超级策略标的: {self.super_strategy_underlying.get()}")
                self._log(f"加入标的: {'是' if self.super_add_underlying.get() else '否'}")
                self._log("下单动作: 一键开仓")

        self._log(f"{'='*60}")
        self.logger.info(f"开始执行: {script['name']}")

        # 交给执行引擎在后台线程运行
        self._current_record_id = self.history.add_record(script["name"], self.current_category)
        self.history_panel.reset_page()
        self.runner.run(task)

    def collect_params(self, export_targets=None):
        """收集当前界面参数，返回 dict（供执行/任务中心使用）"""
        return {
            "export_format": self.export_format.get(),
            "auto_open": self.auto_open.get(),
            "txt_path": self.txt_path.get(),
            "xls_path": self.xls_path.get(),
            "order_qty": self.order_qty.get(),
            "countdown_sec": self.countdown_sec.get(),
            "xlsx_file": self.xlsx_file.get(),
            "export_targets": export_targets or [],
            "export_output_dir": self.export_output_dir.get(),
            "settings_output_dir": self.settings_output_dir.get(),
            "super_add_underlying": self.super_add_underlying.get(),
            "super_strategy_underlying": self.super_strategy_underlying.get(),
            "super_combo_markets": [
                m for m, v in self.super_combo_market_vars.items() if v.get()
            ],
            "super_combo_strategies": [
                s for s, v in self.super_combo_strategy_vars.items() if v.get()
            ],
            "super_combo_qty": self.super_combo_qty.get(),
            "client_id": self.client_id,
            "capture_panels": [n for n in self._capturable_panels()
                               if self.capture_panels.get(n) and self.capture_panels[n].get()],
        }

    def make_task_params(self, script, category):
        """为指定脚本生成任务参数快照（路径按脚本自身名称分别生成默认路径）"""
        params = self.collect_params()
        if category in ("查询", "通知查询", "结算单"):
            output_dir = get_output_dir(self.user_config, category)
            filename = get_script_filename(script["name"])
            params["txt_path"] = os.path.join(output_dir, f"{filename}.txt")
            params["xls_path"] = os.path.join(output_dir, f"{filename}.xls")
        elif category == "组合申报" and script["name"] not in self.COMBO_AUTO_SCRIPTS:
            output_dir = get_output_dir(self.user_config, category)
            filename = get_script_filename(script["name"])
            params["txt_path"] = os.path.join(output_dir, f"{filename}.txt")
            params["xls_path"] = os.path.join(output_dir, f"{filename}.xls")
        return params

    # ====================== 客户端切换 ======================
    def _update_title(self):
        """根据当前客户端更新窗口标题"""
        self.setWindowTitle(f"{get_client_name(self.client_id)} - 钱龙期权自动化工具")

    def _on_client_change(self, name=None):
        """下拉切换客户端：持久化配置并刷新当前分类脚本列表"""
        if name is None:
            name = self.client_var.get()
        if not name:
            return
        self.client_var.set(name)
        cid = next((c for c in get_client_ids() if get_client_name(c) == name), None)
        if not cid or cid == self.client_id:
            return
        self.client_id = cid
        self.user_config["client"] = cid
        save_user_config(self.user_config)
        self._update_title()
        self._log(f"[配置] 已切换客户端: {name}")
        self.logger.info(f"切换客户端: {cid}")
        self._build_script_tree()
        supported = [c for c in CATEGORIES if get_scripts_config(self.client_id).get(c)]
        if self.current_category not in supported:
            self.current_category = supported[0] if supported else ""
        if self.current_category:
            self._select_category(self.current_category)
        if hasattr(self, "report_center"):
            self.report_center.refresh_batches()
        if self.task_center is not None:
            self.task_center._refresh_group_combo()

    def show_report_center(self, auto_clear=True):
        """切换到交易系统设置报告中心标签页。

        auto_clear 仅保留作兼容参数，已无实际清空作用。
        """
        if not hasattr(self, "_report_frame"):
            return
        if "报告中心" in self._right_tabs:
            index = self.right_notebook.indexOf(self._report_frame)
            if index >= 0:
                self.right_notebook.setCurrentIndex(index)
        else:
            self._log("[提示] 报告中心标签页已在「设置 → 右侧标签页」中隐藏，本次不跳转")

    # ====================== 交易系统设置：统一批次报告 ======================
    def begin_settings_batch(self, source, task_items):
        """为一次运行创建批次，并给其中的设置任务附加运行上下文。"""
        settings_tasks = [
            item for item in task_items
            if item.get("category") == "交易系统设置"
        ]
        if not settings_tasks:
            return None

        output_dir = self.settings_output_dir.get().strip()
        if not output_dir:
            raise OSError("交易系统设置输出目录为空")
        run_id = create_run_id()
        batch_dir = os.path.abspath(os.path.join(output_dir, "批次", run_id))
        os.makedirs(batch_dir, exist_ok=False)
        context = {
            "run_id": run_id,
            "batch_dir": batch_dir,
            "output_dir": output_dir,
            "client_id": self.client_id,
            "source": source,
            "summary": None,
        }
        runtime = {
            "settings_output_dir": output_dir,
            "settings_run_id": run_id,
            "settings_run_dir": batch_dir,
            "client_id": self.client_id,
        }
        for item in settings_tasks:
            item["_settings_runtime"] = dict(runtime)

        self._log(
            f"[报告中心] 已创建{source}批次: {run_id} | "
            f"设置模块 {len(settings_tasks)} 个"
        )
        return context

    def update_settings_batch(self, context, task_records, final=False, stopped=False):
        """任务结束时生成一次总报告，并把完整批次信息直接交给报告中心。"""
        if not context:
            return None
        if not final:
            return None
        records = [
            {**item, "params": dict(item.get("params", {}))}
            for item in task_records
            if item.get("category") == "交易系统设置"
        ]
        batch_status = BATCH_STOPPED if stopped else BATCH_COMPLETED
        try:
            summary = generate_batch_reports(
                run_id=context["run_id"],
                batch_dir=context["batch_dir"],
                client_id=context["client_id"],
                task_records=records,
                stopped=stopped,
                source=context["source"],
                batch_status=batch_status,
            )
        except Exception as exc:
            self._log(f"[报告中心] 批次报告更新失败: {exc}")
            self.logger.exception("交易系统设置批次报告更新失败")
            return None

        context["summary"] = summary
        if hasattr(self, "report_center"):
            self.report_center.on_batch_summary(summary, final=final)
        return summary

    def resume_settings_batch(self, context, task_records):
        """停止后继续执行时，沿用原批次并恢复为运行中。"""
        runtime = {
            "settings_output_dir": context["output_dir"],
            "settings_run_id": context["run_id"],
            "settings_run_dir": context["batch_dir"],
            "client_id": context["client_id"],
        }
        for item in task_records:
            if item.get("category") == "交易系统设置":
                item["_settings_runtime"] = dict(runtime)
        return None

    # ====================== 任务中心：顺序执行驱动 ======================
    def run_task_center(self, task_center):
        """由任务中心调用：进入顺序执行模式并启动首个任务"""
        self._task_mode = True
        self.task_center = task_center
        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(False)
        task_center.run_next()

    def stop_task_center(self):
        """由任务中心调用：停止当前正在执行的子进程"""
        if self.runner.is_running:
            self._log("\n[任务中心] 正在终止当前子进程...")
            self.logger.info("任务中心 - 用户手动停止")
            self.runner.stop()

    def execute_task_item(self, item, record_id, next_category=""):
        """由任务中心调用：执行队列中的单个任务项（带参数快照）"""
        script = {"name": item["script_name"], "path": item["script_path"],
                  "query_key": item.get("query_key", "")}
        params = dict(item["params"])
        params.update(item.get("_settings_runtime", {}))
        params["countdown_sec"] = int(self.countdown_sec.get())
        task = Task(script, item["category"], params, next_category=next_category)
        self.runner.run(task)

    def _reset_running_state_if_idle(self):
        """任务中心收尾时复位主窗口运行状态（若非普通执行占用）"""
        self._task_mode = False
        self._reset_running_state()

    def _stop_script(self):
        """停止脚本"""
        if self.runner.is_running:
            if not self._task_mode:
                self._single_stop_requested = True
            self._log("\n[停止] 用户手动停止...")
            self.logger.info("用户手动停止")
            self._set_status("已停止（用户手动）")

            if self._current_record_id is not None:
                self.history.update_record(self._current_record_id, STATUS_STOPPED)
                self._current_record_id = None
                self._refresh_history()

            self.runner.stop()

    # ====================== 运行日志搜索 ======================
    def _log_search_find(self, forward=True):
        """在运行日志中搜索/定位关键字；搜索时自动暂停跟随滚动"""
        self.log_panel.find_log(forward=forward)

    def _log_search_clear(self, restore_scroll=True):
        """清除搜索：清空输入与高亮，计数归零。"""
        self.log_panel._clear_search(restore_scroll=restore_scroll)

    def _on_log_search_key_release(self, event=None):
        """搜索框文字删空时自动清除搜索状态。"""
        if not self.log_panel.search_edit.text():
            self._log_search_clear(restore_scroll=False)

    def _on_log_autoscroll_toggle(self):
        """跟随滚动开关"""
        self.log_panel.log_edit.set_auto_scroll(
            self.log_panel.auto_scroll_check.isChecked()
        )

    def _clear_log(self):
        """清空日志"""
        self.log_panel.clear_log()

    def _open_log_dir(self):
        """打开日志目录"""
        try:
            open_path(self.log_dir)
        except OSError as exc:
            show_error(self, "打开失败", str(exc))

    def _open_data_dir(self):
        """打开数据目录"""
        try:
            open_path(self.data_dir)
        except OSError as exc:
            show_error(self, "打开失败", str(exc))

    # ====================== 执行结果回调（runner 线程，统一切回 UI 线程） ======================
    def _on_run_finish(self, return_code, elapsed, task):
        login_message = getattr(task, "login_required_message", "")
        trading_time_message = getattr(task, "trading_time_message", "")
        if self._task_mode:
            def _tc_finish():
                self.task_center.on_finish(return_code, elapsed, task)
            ui_call(_tc_finish)
            return

        def _apply():
            if return_code == 0:
                status = STATUS_SUCCESS
                detail = ""
                self._log(f"\n[成功] {task.name} 执行完成")
                self.logger.info(f"执行成功: {task.name}")
                self._set_status(f"完成: {task.name} (用时 {elapsed:.1f}s)")
            else:
                status = STATUS_FAILED
                detail = login_message or trading_time_message or f"退出码: {return_code}"
                self._log(f"\n[错误] {task.name} 执行失败，退出码: {return_code}")
                self.logger.error(f"执行失败: {task.name}, 退出码: {return_code}")
                self._set_status(f"失败: {task.name} (用时 {elapsed:.1f}s)")

            if self._current_record_id is not None:
                self.history.update_record(self._current_record_id, status, elapsed, detail)
                self._current_record_id = None
                self._refresh_history()

            if task.category == "交易系统设置" and self._single_settings_batch:
                task_status = (
                    TaskCenter.ST_STOPPED
                    if self._single_stop_requested
                    else TaskCenter.ST_SUCCESS if return_code == 0
                    else TaskCenter.ST_FAILED
                )
                self.update_settings_batch(
                    self._single_settings_batch,
                    [{
                        "category": "交易系统设置",
                        "script_name": task.name,
                        "script_path": task.path,
                        "params": task.params,
                        "status": task_status,
                        "return_code": return_code,
                        "elapsed": elapsed,
                        "error": detail,
                    }],
                    final=True,
                    stopped=self._single_stop_requested,
                )
                self._single_settings_batch = None
                self._single_stop_requested = False

            self._reset_running_state()
        ui_call(_apply)

    def _on_run_error(self, exc, task):
        if self._task_mode:
            def _tc_error():
                self.task_center.on_error(exc, task)
            ui_call(_tc_error)
            return

        def _apply():
            self._log(f"\n[异常] 执行出错: {exc}")
            self.logger.error(f"执行异常: {exc}")
            self._set_status(f"异常: {task.name}")

            if self._current_record_id is not None:
                self.history.update_record(self._current_record_id, STATUS_ERROR, detail=str(exc))
                self._current_record_id = None
                self._refresh_history()

            if task.category == "交易系统设置" and self._single_settings_batch:
                self.update_settings_batch(
                    self._single_settings_batch,
                    [{
                        "category": "交易系统设置",
                        "script_name": task.name,
                        "script_path": task.path,
                        "params": task.params,
                        "status": (
                            TaskCenter.ST_STOPPED
                            if self._single_stop_requested
                            else TaskCenter.ST_ERROR
                        ),
                        "return_code": None,
                        "elapsed": 0.0,
                        "error": str(exc),
                    }],
                    final=True,
                    stopped=self._single_stop_requested,
                )
                self._single_settings_batch = None
                self._single_stop_requested = False

            self._reset_running_state()
        ui_call(_apply)

    def _reset_running_state(self):
        """执行结束后复位运行状态与按钮"""
        self.is_running = False
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)

    # ====================== 状态栏 ======================
    def _set_status(self, text, running=False):
        """设置状态栏（线程安全，可在子线程调用）"""
        ui_call(self._apply_status, text, running)

    def _apply_status(self, text, running):
        """在主线程更新状态栏"""
        self.status_label.setText(text)
        if running:
            self._status_running = True
            self.task_start_time = time.time()
            self._tick_timer()
        else:
            self._status_running = False
            self.time_label.setText("")

    def _tick_timer(self):
        """定时刷新运行时间（QTimer 200ms）"""
        if not self._status_running:
            return
        elapsed = time.time() - self.task_start_time
        self.time_label.setText(f"运行时间: {elapsed:.1f}s")

    # ====================== 设置项 ======================
    def _set_log_level(self, value):
        self.log_level.set(value)
        self._on_log_level_change()

    def _on_log_level_change(self):
        """切换日志级别并持久化"""
        self.user_config["log_level"] = self.log_level.get()
        save_user_config(self.user_config)
        self.level_label.setText(f"日志: {self.log_level.get()}")
        for level, action in getattr(self, "_level_actions", {}).items():
            action.setChecked(level == self.log_level.get())
        self._log(f"日志级别已切换为: {self.log_level.get()}")
        self.logger.info(f"日志级别切换为: {self.log_level.get()}")

    def _set_countdown_sec(self):
        """设置脚本开头的操作倒计时秒数（0=不等待），持久化到用户配置。"""
        current = int(self.countdown_sec.get())
        s = ask_string(
            self,
            "操作倒计时",
            "每个脚本开始前的等待秒数（0 表示不等待，默认 3）:",
            initialvalue=str(current),
        )
        if s is None:  # 取消
            return
        s = s.strip()
        if not s.isdigit():
            show_warning(self, "操作倒计时", "请输入非负整数秒数（如 0、1、3）")
            return
        val = int(s)
        self.countdown_sec.set(val)
        self.user_config["countdown_sec"] = val
        save_user_config(self.user_config)
        self._log(f"[配置] 操作倒计时已设为 {val} 秒（0=不等待）")
        self.logger.info(f"设置操作倒计时: {val}")

    def _log(self, message):
        """输出日志（带颜色区分，线程安全）"""
        ui_call(self.log_panel.append, message)
