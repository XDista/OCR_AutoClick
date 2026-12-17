"""“ADB配置”标签页构建器。"""

import os
import tkinter as tk
from tkinter import filedialog, ttk

from project_paths import BASE_DIR
from screenshot_capture import validate_adb_environment
from ui.services.config_service import (
    ensure_section,
    read_main_config,
    write_main_config,
)


def build_adb_tab(app, notebook):
    """构建并注册“ADB配置”标签页。"""
    adb_frame = ttk.Frame(notebook.content)
    notebook.add(adb_frame, text="ADB配置")

    main_config = read_main_config()
    ensure_section(main_config, "ADBConfig")

    adb_enabled = main_config["ADBConfig"].get("adb_enabled", "1")
    adb_usage_mode = main_config["ADBConfig"].get("adb_usage_mode", "1")
    adb_position = main_config["ADBConfig"].get("adb_position", "")

    enabled_map = {"是": "1", "否": "0"}
    mode_map = {"内置": "1", "自定义": "2", "系统环境变量": "3", "Alas附带": "4"}

    style = ttk.Style()
    style.configure("Gray.TEntry", foreground="#888888")
    style.configure("Normal.TEntry", foreground="#000000")
    style.configure("Gray.TLabel", foreground="#888888")
    style.configure("Normal.TLabel", foreground="#000000")

    adb_basic_frame = ttk.LabelFrame(adb_frame, text="ADB基本设置", padding=app._px(5))
    adb_basic_frame.pack(fill=tk.X, padx=10, pady=2)

    current_enabled_text = "是" if adb_enabled == "1" else "否"
    adb_enabled_var = tk.StringVar(value=current_enabled_text)

    ttk.Label(adb_basic_frame, text="ADB启用控制：").grid(
        row=0, column=0, padx=5, pady=3, sticky="w"
    )
    adb_enabled_combobox = ttk.Combobox(
        adb_basic_frame, textvariable=adb_enabled_var, values=["是", "否"], width=12, state="readonly"
    )
    adb_enabled_combobox.grid(row=0, column=1, padx=2, pady=3, sticky="w")
    adb_enabled_combobox.bind("<FocusOut>", lambda e: adb_enabled_combobox.selection_clear())

    current_mode_text = {v: k for k, v in mode_map.items()}.get(adb_usage_mode, "内置")
    adb_mode_var = tk.StringVar(value=current_mode_text)

    ttk.Label(adb_basic_frame, text="ADB使用模式：").grid(
        row=0, column=2, padx=10, pady=3, sticky="w"
    )
    adb_mode_combobox = ttk.Combobox(
        adb_basic_frame, textvariable=adb_mode_var, values=["内置", "自定义", "系统环境变量", "Alas附带"], width=12, state="readonly"
    )
    adb_mode_combobox.grid(row=0, column=3, padx=2, pady=3, sticky="w")
    adb_mode_combobox.bind("<FocusOut>", lambda e: adb_mode_combobox.selection_clear())
    ttk.Button(adb_basic_frame, text="ADB截图工具", command=app._open_adb_screenshot).grid(
        row=0, column=4, padx=15, pady=3, sticky="w")

    adb_path_frame = ttk.LabelFrame(adb_frame, text="自定义ADB路径", padding=app._px(5))
    adb_path_frame.pack(fill=tk.X, padx=10, pady=2)

    adb_path_label = ttk.Label(adb_path_frame, text="路径：")
    adb_path_label.grid(row=0, column=0, padx=5, pady=3, sticky="w")

    adb_position_var = tk.StringVar(value=adb_position)
    adb_position_entry = ttk.Entry(adb_path_frame, textvariable=adb_position_var, width=35)
    adb_position_entry.grid(row=0, column=1, padx=2, pady=3, sticky="w")

    def select_adb_path():
        adb_file = filedialog.askopenfilename(
            title="选择ADB可执行文件",
            initialdir=os.path.dirname(adb_position) if adb_position else BASE_DIR,
            filetypes=[("ADB执行文件", "adb.exe"), ("所有文件", "*.*")]
        )
        if adb_file:
            adb_position_var.set(adb_file)
    adb_browse_btn = ttk.Button(adb_path_frame, text="浏览", command=select_adb_path)
    adb_browse_btn.grid(row=0, column=2, padx=5, pady=3, sticky="w")

    def validate_adb_env():
        is_valid, msg = validate_adb_environment()
        if is_valid:
            app.log(f"ADB验证成功：{msg}")
        else:
            app.log(f"ADB验证失败：{msg}")

    ttk.Button(
        adb_path_frame, text="验证ADB环境", command=validate_adb_env, width=12
    ).grid(row=0, column=3, padx=5, pady=3, sticky="w")

    tip_label = ttk.Label(
        adb_path_frame,
        text="仅在\"是+自定义\"模式下生效",
        foreground="#666666",
        font=(None, 10)
    )
    tip_label.grid(row=1, column=0, columnspan=4, padx=5, pady=2, sticky="w")

    adb_cmd_frame = ttk.LabelFrame(adb_frame, text="ADB命令执行", padding=app._px(8))
    adb_cmd_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(adb_cmd_frame, text="命令：").grid(
        row=0, column=0, padx=5, pady=3, sticky="w"
    )
    app.adb_cmd_var = tk.StringVar(value="")
    adb_cmd_entry = ttk.Entry(
        adb_cmd_frame, textvariable=app.adb_cmd_var, width=45
    )
    adb_cmd_entry.grid(row=0, column=1, padx=2, pady=3, sticky="w")

    def execute_adb_cmd():
        app._run_adb_command()
    ttk.Button(
        adb_cmd_frame, text="执行命令", command=execute_adb_cmd, width=10
    ).grid(row=0, column=2, padx=5, pady=8, sticky="w")

    adb_cmd_entry.bind("<Return>", lambda event: app._run_adb_command())

    cmd_tip_label = ttk.Label(
        adb_cmd_frame,
        text="输入完整ADB命令（需带'adb '前缀，如'adb devices'、'adb shell getprop'）",
        foreground="#666666"
    )
    cmd_tip_label.grid(row=1, column=0, columnspan=3, padx=10, pady=5, sticky="w")

    def update_adb_config(*args):
        old_config = read_main_config()
        ensure_section(old_config, "ADBConfig")

        old_enabled = old_config["ADBConfig"].get("adb_enabled", "1")
        old_mode = old_config["ADBConfig"].get("adb_usage_mode", "1")
        old_position = old_config["ADBConfig"].get("adb_position", "")

        new_enabled_text = adb_enabled_var.get()
        new_mode_text = adb_mode_var.get()
        new_position = adb_position_var.get()

        new_enabled = enabled_map[new_enabled_text]
        new_mode = mode_map[new_mode_text]

        changed_items = []
        if old_enabled != new_enabled:
            old_enabled_text = "是" if old_enabled == "1" else "否"
            changed_items.append(f"ADB启用状态：{old_enabled_text} → {new_enabled_text}")
        if old_mode != new_mode:
            old_mode_text = {v: k for k, v in mode_map.items()}.get(old_mode, "内置")
            changed_items.append(f"ADB使用模式：{old_mode_text} → {new_mode_text}")
        if old_position != new_position:
            old_pos_show = old_position if old_position else "空"
            new_pos_show = new_position if new_position else "空"
            changed_items.append(f"自定义ADB路径：{old_pos_show} → {new_pos_show}")

        if not changed_items:
            return

        try:
            main_config = read_main_config()
            ensure_section(main_config, "ADBConfig")

            main_config["ADBConfig"]["adb_enabled"] = new_enabled
            main_config["ADBConfig"]["adb_usage_mode"] = new_mode
            main_config["ADBConfig"]["adb_position"] = new_position

            write_main_config(main_config)

            changed_detail = "；".join(changed_items)
            app.log(f"ADB配置更新：{changed_detail}")

        except Exception as e:
            app.log(f"ADB配置更新失败：{str(e)}")

    adb_enabled_var.trace_add("write", update_adb_config)
    adb_mode_var.trace_add("write", update_adb_config)
    adb_position_var.trace_add("write", update_adb_config)

    return adb_frame
