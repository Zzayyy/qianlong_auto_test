# -*- coding: utf-8 -*-
"""
钱龙期权交易 - GUI自动化工具 v2 — 启动入口
=========================================
职责:
  - PyInstaller 打包环境检测与「脚本运行器模式」引导
  - 默认启动完整 PySide6 工具（不再提供 --tk 回退）

运行环境:
    pip install -r requirements.txt

使用方法:
    python GUI自动化工具2/main.py           # 启动完整 PySide6 工具
"""

import sys
import os
import ctypes
import subprocess

from config import (
    IS_FROZEN,
    BASE_DIR,
    USER_DATA_DIR,
    get_client,
    load_user_config,
    migrate_legacy_user_data,
)


def _is_admin() -> bool:
    """Whether this process can cross the integrity boundary of the client."""
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _relaunch_as_admin_if_required() -> bool:
    """Relaunch GUI with UAC consent for clients that run elevated.

    Child script-runner processes inherit the GUI token, so elevation is done
    once at GUI startup instead of once per task.
    """
    user_config = load_user_config()
    client = get_client(user_config.get("client")) or {}
    if not client.get("requires_elevation") or _is_admin():
        return False

    if IS_FROZEN:
        executable = sys.executable
        arguments = subprocess.list2cmdline(sys.argv[1:])
    else:
        executable = sys.executable
        arguments = subprocess.list2cmdline(
            [os.path.abspath(__file__), *sys.argv[1:]]
        )

    shell_execute = ctypes.windll.shell32.ShellExecuteW
    shell_execute.restype = ctypes.c_ssize_t
    result = shell_execute(
        None,
        "runas",
        executable,
        arguments,
        os.getcwd(),
        1,  # SW_SHOWNORMAL
    )
    if result <= 32:
        ctypes.windll.user32.MessageBoxW(
            None,
            f"管理员权限启动失败（错误码 {result}）。\n"
            "请右键自动化工具，选择“以管理员身份运行”。",
            "无法启动自动化工具",
            0x00000010,  # MB_ICONERROR
        )
    return True


# ====================== 脚本运行器模式 ======================
# 打包后exe自身充当Python解释器，用于在无Python环境的电脑上执行子脚本
# 用法: main.exe --_run_script <脚本路径>
def _run_script_mode():
    """
    脚本运行器模式：
    当exe收到 --_run_script 参数时，不启动GUI，而是直接执行指定的Python脚本。
    这样子脚本就能复用exe自带的Python环境和所有打包进去的依赖包。
    """
    if '--_run_script' not in sys.argv:
        return

    # 强制设置 stdout/stderr 编码为 UTF-8，避免特殊字符编码错误
    # 同时设置 line_buffering=True，确保 print 输出实时传递到父进程管道
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace', line_buffering=True)
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace', line_buffering=True)

    # 打包环境下，统一添加 pywin32 DLL 搜索路径
    # 这样所有子脚本（包括不导入 core.window 的脚本）都能正常加载 pywinauto
    if IS_FROZEN:
        dll_dir = os.path.join(os.path.dirname(sys.executable), "_internal", "pywin32_system32")
        if os.path.exists(dll_dir):
            os.environ['PATH'] = dll_dir + os.pathsep + os.environ.get('PATH', '')
            try:
                os.add_dll_directory(dll_dir)
            except AttributeError:
                pass

    idx = sys.argv.index('--_run_script')
    if idx + 1 >= len(sys.argv):
        print("错误: --_run_script 后需要指定脚本路径")
        sys.exit(1)

    script_path = sys.argv[idx + 1]

    if not os.path.exists(script_path):
        print(f"错误: 脚本文件不存在: {script_path}")
        sys.exit(1)

    # 设置子脚本环境
    sys.argv = sys.argv[idx + 1:]  # 子脚本看到的 argv[0] 是脚本路径

    # 确保子脚本所在目录在 sys.path 中
    script_dir = os.path.dirname(os.path.abspath(script_path))
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)

    # 确保 _internal 目录也在 sys.path 中（打包后依赖包在这里）
    if IS_FROZEN and BASE_DIR not in sys.path:
        sys.path.insert(0, BASE_DIR)

    try:
        import runpy
        runpy.run_path(script_path, run_name='__main__')
    except SystemExit:
        raise
    except Exception as e:
        print(f"执行脚本失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

    sys.exit(0)


def _migrate_user_data_once() -> None:
    """把老版本程序目录里的用户数据搬到 %LOCALAPPDATA%（幂等）。

    必须在**任何** load_user_config() 之前执行：下面的管理员提权重启判断就要
    读配置，若等到启动 GUI 才迁移，提权那次会按空配置误判。
    """
    try:
        moved = migrate_legacy_user_data()
        if moved:
            print(f"[INFO] 已迁移历史用户数据到 {USER_DATA_DIR}: "
                  f"{', '.join(moved)}")
    except Exception as exc:
        print(f"[WARN] 用户数据迁移失败（不影响启动）: {exc}")


def main():
    """启动完整 PySide6 主窗口。"""
    # PySide6 的签名加载器会在导入时检查新增模块；若先加载 Qt，再让 pandas
    # 经 dateutil/six.moves 进入，会触发 six 元路径导入器检查异常。
    # 这里在 Qt 之前预加载 pandas；未安装时按可选依赖静默跳过。
    try:
        import pandas as _pandas  # noqa: F401
    except ImportError:
        pass

    from PySide6.QtWidgets import QApplication
    from gui.main_window import AutomationGUI
    from gui.theme import apply_theme

    app = QApplication.instance() or QApplication(sys.argv)
    apply_theme(app)
    window = AutomationGUI()
    window.show()
    return app.exec()


if __name__ == "__main__":
    # 脚本运行器模式优先：若收到 --_run_script 参数则执行子脚本后直接退出
    _run_script_mode()
    # 迁移必须在提权判断（会读配置）之前完成
    _migrate_user_data_once()
    if _relaunch_as_admin_if_required():
        sys.exit(0)
    sys.exit(main())
