"""独立工具窗口的启动入口。"""

import os
import subprocess
import sys
from tkinter import messagebox

from ui.services.config_service import read_main_config


def _windowed_python_executable():
    """返回优先使用 pythonw 的解释器路径。"""
    python_exe = sys.executable
    exe_name = os.path.basename(python_exe).lower()
    if not exe_name.startswith("pythonw"):
        python_exe = os.path.join(
            os.path.dirname(python_exe),
            exe_name.replace("python", "pythonw", 1),
        )
    return python_exe


def open_screenxy_tool(app):
    """打开坐标拾取工具。"""
    try:
        if os.path.exists(app.SCREENXY_PATH):
            if sys.platform == "win32":
                subprocess.Popen([_windowed_python_executable(), app.SCREENXY_PATH])
            # [跨平台预留] 如需支持 macOS / Linux，取消以下注释：
            # elif sys.platform == "darwin":
            #     subprocess.run(["open", app.SCREENXY_PATH])
            # else:
            #     subprocess.run(["xdg-open", app.SCREENXY_PATH])
            app.log(f"✅ 已打开坐标拾取工具：{app.SCREENXY_PATH}")
        else:
            app.log(f"❌ 未找到坐标拾取工具：{app.SCREENXY_PATH}")
            messagebox.showerror("错误", f"未找到脚本文件：{app.SCREENXY_PATH}")
    except Exception as e:
        app.log(f"❌ 打开坐标拾取工具失败：{str(e)}")
        messagebox.showerror("错误", f"打开脚本失败：{str(e)}")


def open_sync_file_tool(app):
    """打开 Alas 配置同步工具。"""
    try:
        if not os.path.exists(app.SYNC_FILE_PATH):
            app.log(f"❌ 未找到配置同步工具：{app.SYNC_FILE_PATH}")
            messagebox.showerror("错误", f"未找到脚本文件：{app.SYNC_FILE_PATH}")
            return

        main_config = read_main_config()
        where_alas = (
            main_config["GENERAL"].get("where_alas", "").strip()
            if "GENERAL" in main_config
            else ""
        )
        if not where_alas or not os.path.exists(where_alas):
            app.log("❌ 未配置有效的Alas路径，无法确定同步目标目录")
            messagebox.showerror(
                "错误",
                "请先在「Alas配置」中配置有效的Alas路径，\n"
                "同步工具将打开Alas同目录下的 config 文件夹。",
            )
            return

        alas_dir = os.path.dirname(where_alas)
        target_config_dir = os.path.join(alas_dir, "config")
        if not os.path.isdir(target_config_dir):
            app.log(f"❌ 目标配置目录不存在：{target_config_dir}")
            messagebox.showerror(
                "错误",
                f"目标配置目录不存在：\n{target_config_dir}",
            )
            return

        python_exe = sys.executable
        if sys.platform == "win32":
            exe_name = os.path.basename(python_exe).lower()
            if exe_name.startswith("pythonw"):
                python_exe = os.path.join(
                    os.path.dirname(python_exe),
                    exe_name.replace("pythonw", "python", 1),
                )
        subprocess.Popen(
            [python_exe, app.SYNC_FILE_PATH, target_config_dir],
            creationflags=subprocess.CREATE_NEW_CONSOLE if sys.platform == "win32" else 0,
        )
        app.log(f"✅ 已打开配置同步工具，目标目录：{target_config_dir}")
    except Exception as e:
        app.log(f"❌ 打开配置同步工具失败：{str(e)}")
        messagebox.showerror("错误", f"打开脚本失败：{str(e)}")


def open_adb_screenshot_tool(app):
    """打开 ADB 截图工具。"""
    try:
        if os.path.exists(app.adb_screenshot_path):
            if sys.platform == "win32":
                subprocess.Popen([_windowed_python_executable(), app.adb_screenshot_path])
            # [跨平台预留] 如需支持 macOS / Linux，取消以下注释：
            # elif sys.platform == "darwin":
            #     subprocess.run(["open", app.adb_screenshot_path])
            # else:
            #     subprocess.run(["xdg-open", app.adb_screenshot_path])
            app.log(f"✅ 已打开ADB截图工具：{app.adb_screenshot_path}")
        else:
            app.log(f"❌ 未找到ADB截图工具：{app.adb_screenshot_path}")
            messagebox.showerror("错误", f"未找到脚本文件：{app.adb_screenshot_path}")
    except Exception as e:
        app.log(f"❌ 打开ADB截图工具失败：{str(e)}")
        messagebox.showerror("错误", f"打开脚本失败：{str(e)}")
