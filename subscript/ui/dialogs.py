"""主界面使用的弹窗。"""

import json
import os
import tkinter as tk
from tkinter import messagebox, ttk
import webbrowser

from config_manager import init_task_config
from project_paths import TASKS_DIR
from theme.theme_manager import apply_theme_to_window, get_current_colors
from ui.services.config_service import read_main_config, write_main_config


def show_window_match_config_dialog(app):
    """打开窗口模糊匹配配置弹窗。"""
    config = read_main_config()

    top = tk.Toplevel(app.root)
    top.title("模糊匹配配置")
    top.geometry(app._scale_geometry("300x270"))
    top.transient(app.root)
    top.grab_set()

    ttk.Label(top, text="进程名关键词（模糊匹配）：").grid(
        row=0, column=0, padx=10, pady=10, sticky=tk.W)
    prog_var = tk.StringVar(value=config["GENERAL"]["target_program_name"])
    prog_entry = ttk.Entry(top, textvariable=prog_var, width=30)
    prog_entry.grid(row=1, column=0, padx=10, pady=10)

    ttk.Label(top, text="窗口标题关键词（模糊匹配）：").grid(
        row=2, column=0, padx=10, pady=10, sticky=tk.W)
    title_var = tk.StringVar(value=config["GENERAL"]["target_window_title"])
    title_entry = ttk.Entry(top, textvariable=title_var, width=30)
    title_entry.grid(row=3, column=0, padx=10, pady=10)

    def save():
        config["GENERAL"]["target_program_name"] = prog_var.get().strip()
        config["GENERAL"]["target_window_title"] = title_var.get().strip()
        config["GENERAL"]["target_window_hwnd"] = ""
        write_main_config(config)
        app.log(f"✅ 保存模糊匹配配置：进程名={prog_var.get()}, 标题={title_var.get()}")
        top.destroy()

    ttk.Button(top, text="保存", command=save).grid(row=4, column=0, padx=10, pady=10)

    # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
    apply_theme_to_window(top)


def show_new_task_group_dialog(app):
    """打开新建模板匹配任务组弹窗。"""
    new_win = tk.Toplevel(app.root)
    new_win.title("新建任务组")

    win_w = app._px(350)
    win_h = app._px(180)
    new_win.geometry(f"{win_w}x{win_h}")
    new_win.minsize(app._px(300), app._px(150))
    new_win.resizable(True, True)

    new_win.update_idletasks()
    screen_width = new_win.winfo_screenwidth()
    screen_height = new_win.winfo_screenheight()
    x = (screen_width - win_w) // 2
    y = (screen_height - win_h) // 2
    new_win.geometry(f"{win_w}x{win_h}+{x}+{y}")

    new_win.columnconfigure(0, weight=1)

    ttk.Label(new_win, text="请输入任务组名称：", font=("Arial", 10)).grid(
        row=0, column=0,
        padx=20, pady=20,
        sticky="ew"
    )
    name_var = tk.StringVar()
    name_entry = ttk.Entry(new_win, textvariable=name_var, width=25, font=("Arial", 10))
    name_entry.grid(row=1, column=0,
                    padx=20, pady=5,
                    sticky="ew")
    name_entry.focus()

    def save_group():
        name = name_var.get().strip()
        if not name:
            messagebox.showwarning("提示", "任务组名称不能为空！")
            return

        config_path = os.path.join(TASKS_DIR, f"{name}.json")
        if os.path.exists(config_path):
            messagebox.showerror("错误", "任务组已存在！")
            return

        init_task_config(name)
        app._load_task_groups()
        app.task_var.set(name)
        app.log(f"✅ 新建任务组：{name}")

        new_win.destroy()

    save_btn = ttk.Button(new_win, text="保存", command=save_group)
    save_btn.grid(row=2, column=0,
                  padx=20, pady=15,
                  sticky="ew")

    # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
    apply_theme_to_window(new_win)

    new_win.grab_set()


def show_new_ocr_task_dialog(app):
    """打开新建 OCR 任务组弹窗。"""
    new_win = tk.Toplevel(app.root)
    new_win.title("新建OCR任务组")

    win_w = app._px(350)
    win_h = app._px(180)
    new_win.geometry(f"{win_w}x{win_h}")
    new_win.minsize(app._px(300), app._px(150))
    new_win.resizable(True, True)

    new_win.update_idletasks()
    screen_width = new_win.winfo_screenwidth()
    screen_height = new_win.winfo_screenheight()
    x = (screen_width - win_w) // 2
    y = (screen_height - win_h) // 2
    new_win.geometry(f"{win_w}x{win_h}+{x}+{y}")

    new_win.columnconfigure(0, weight=1)

    ttk.Label(new_win, text="请输入OCR任务组名称：", font=("Arial", 10)).grid(
        row=0, column=0,
        padx=20, pady=20,
        sticky="ew"
    )
    name_var = tk.StringVar()
    name_entry = ttk.Entry(new_win, textvariable=name_var, width=25, font=("Arial", 10))
    name_entry.grid(row=1, column=0,
                    padx=20, pady=5,
                    sticky="ew")
    name_entry.focus()

    def save_ocr_group():
        name = name_var.get().strip()
        if not name:
            messagebox.showwarning("提示", "OCR任务组名称不能为空！")
            return

        config_path = os.path.join(app.ocr_task_dir, f"{name}.json")
        if os.path.exists(config_path):
            messagebox.showerror("错误", "OCR任务组已存在！")
            return

        default_task = {
            "_schema": "ocr_task_v1",
            "_description": "OCR文字识别任务组 - {}".format(name),
            "ocr_settings": {
                "language": ["ch_sim", "en"],
                "confidence_threshold": 0.7,
                "preprocess": {
                    "grayscale": False,
                    "threshold_enabled": False,
                    "threshold_value": 127,
                    "scale": 1.0,
                },
            },
            "TASK1": {
                "desc": "",
                "targets": [],
            },
        }
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(default_task, f, ensure_ascii=False, indent=2)

        tasks = app.ocr_engine.list_ocr_tasks(app.ocr_task_dir)
        app.ocr_task_combo["values"] = tasks
        app.ocr_task_var.set(name)
        app.log(f"✅ 新建OCR任务组：{name}")

        new_win.destroy()

    save_btn = ttk.Button(new_win, text="保存", command=save_ocr_group)
    save_btn.grid(row=2, column=0,
                  padx=20, pady=15,
                  sticky="ew")

    # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
    apply_theme_to_window(new_win)

    new_win.grab_set()


def show_about_dialog(app):
    """打开关于弹窗。"""
    colors = get_current_colors()
    about_window = tk.Toplevel(app.root)
    about_window.title("关于")
    about_window.geometry(app._scale_geometry("500x400"))
    about_window.resizable(False, False)
    about_window.configure(bg=colors["window_bg"])

    window_width = app._px(480)
    window_height = app._px(390)
    screen_width = about_window.winfo_screenwidth()
    screen_height = about_window.winfo_screenheight()
    x = (screen_width // 2) - (window_width // 2)
    y = (screen_height // 2) - (window_height // 2)
    about_window.geometry(f"{window_width}x{window_height}+{x}+{y}")

    content_frame = ttk.Frame(about_window, padding=app._px(20))
    content_frame.pack(fill=tk.BOTH, expand=True)

    ttk.Label(content_frame, text="OCR自动点击工具", font=("微软雅黑", 16, "bold")).pack(pady=10)

    ttk.Label(content_frame, text=f"版本: {app.version}").pack(pady=5)

    description = "OCR自动点击工具 - 基于图像识别的自动化操作工具\n\n"
    description += " Copyright (C) 2026 XDista\n\n"
    description += "本程序绝对无任何保证；详情见GNU GPL V3 许可证。\n\n"

    ttk.Label(content_frame, text=description, justify=tk.CENTER).pack(pady=10)

    github_frame = ttk.Frame(content_frame)
    github_frame.pack(pady=(0, 10), anchor="center")

    ttk.Label(github_frame, text="项目GitHub主页：").pack(side="left", anchor="center")

    link_label = ttk.Label(
        github_frame,
        text="https://github.com/XDista/OCR_AutoClick",
        foreground=colors["link_fg"],
        cursor="hand2",
        font=("TkDefaultFont", 9, "underline"),
    )
    link_label.pack(side="left", anchor="center")

    def open_link(event):
        webbrowser.open_new("https://github.com/XDista/OCR_AutoClick")

    link_label.bind("<Button-1>", open_link)

    ttk.Label(
        content_frame,
        text="本软件为开源免费项目，如果你以任何付费方式获得此软件，请立即尝试退款！",
        justify=tk.CENTER,
    ).pack(pady=(5, 10))

    ttk.Button(content_frame, text="关闭", command=about_window.destroy).pack(pady=10)

    # 应用当前主题（标题栏 + 原生绘制的按钮），与主窗口保持一致
    apply_theme_to_window(about_window)
