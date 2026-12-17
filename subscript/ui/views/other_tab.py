"""“其他”标签页构建器。"""

import os
import tkinter as tk
from tkinter import filedialog, ttk

from project_paths import BASE_DIR, MAIN_CONFIG_PATH
from theme.theme_manager import (
    apply_theme,
    apply_theme_to_log,
    apply_theme_to_log_scrollbar,
    get_theme_id_by_name,
    get_theme_name,
    get_theme_names,
    load_theme_config,
)
from ui.services.config_service import (
    ensure_section,
    read_main_config,
    write_main_config,
)


def build_other_tab(app, notebook):
    """构建并注册“其他”标签页。"""
    other_frame = ttk.Frame(notebook.content)
    notebook.add(other_frame, text="其他")

    main_config = read_main_config()
    ensure_section(main_config, "GENERAL")

    theme_frame = ttk.LabelFrame(other_frame, text="主题配置", padding=app._px(5))
    theme_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(theme_frame, text="选择主题：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    app.theme_var = tk.StringVar()
    theme_display_names = get_theme_names()
    app.theme_combobox = ttk.Combobox(
        theme_frame,
        textvariable=app.theme_var,
        values=theme_display_names,
        state="readonly",
        width=25
    )
    app.theme_combobox.grid(row=0, column=1, padx=5, pady=3, sticky="w")
    app.theme_combobox.bind("<FocusOut>", lambda e: app.theme_combobox.selection_clear())

    saved_theme_id = load_theme_config(MAIN_CONFIG_PATH)
    if saved_theme_id:
        app.theme_var.set(get_theme_name(saved_theme_id))
    else:
        app.theme_var.set(get_theme_name("light"))

    def apply_selected_theme():
        selected_display = app.theme_var.get()
        selected_id = get_theme_id_by_name(selected_display)
        if selected_id:
            apply_theme(app.root, selected_id)
            config = read_main_config()
            ensure_section(config, "Theme")["current_theme"] = selected_id
            write_main_config(config)
            apply_theme_to_log(app.log_text, selected_id)
            apply_theme_to_log_scrollbar(app.log_scrollbar, selected_id)
            app.log(f"✅ 主题已切换为：{selected_display}")
            app.root.after_idle(app._prepare_tab_page_layout)
        else:
            app.log(f"⚠️ 主题切换失败：{selected_display}")

    ttk.Button(theme_frame, text="应用主题", command=apply_selected_theme).grid(row=0, column=2, padx=5, pady=3, sticky="w")
    ttk.Label(theme_frame, text="（切换后自动保存，重启后生效）", foreground="#666666").grid(row=0, column=3, padx=5, pady=3, sticky="w")

    empty_frame = ttk.LabelFrame(other_frame, text="Alas配置", padding=app._px(5))
    empty_frame.pack(fill=tk.X, padx=10, pady=2)

    where_alas = main_config["GENERAL"].get("where_alas", "")
    where_alas_var = tk.StringVar(value=where_alas)

    ttk.Label(empty_frame, text="Alas路径：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    where_alas_entry = ttk.Entry(empty_frame, textvariable=where_alas_var, width=35)
    where_alas_entry.grid(row=0, column=1, padx=2, pady=3, sticky="w")

    def select_alas_path():
        alas_file = filedialog.askopenfilename(
            title="选择Alas可执行文件",
            initialdir=os.path.dirname(where_alas) if where_alas else BASE_DIR,
            filetypes=[("可执行文件", "*.exe"), ("所有文件", "*.*")]
        )
        if alas_file:
            where_alas_var.set(alas_file)
    ttk.Button(empty_frame, text="浏览", command=select_alas_path).grid(row=0, column=2, padx=5, pady=3, sticky="w")
    ttk.Button(empty_frame, text="同步配置", command=app._open_sync_file).grid(row=0, column=3, padx=5, pady=3, sticky="w")

    def update_alas_config(*args):
        new_alas_path = where_alas_var.get()
        if new_alas_path != where_alas:
            try:
                main_config = read_main_config()
                ensure_section(main_config, "GENERAL")
                main_config["GENERAL"]["where_alas"] = new_alas_path
                write_main_config(main_config)
                app.log(f"Alas路径更新：{where_alas if where_alas else '空'} → {new_alas_path if new_alas_path else '空'}")
            except Exception as e:
                app.log(f"Alas路径更新失败：{str(e)}")

    where_alas_var.trace_add("write", update_alas_config)

    main_config = read_main_config()

    config_frame = ttk.LabelFrame(other_frame, text="点击配置", padding=app._px(10))
    config_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(config_frame, text="点击模式：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    app.click_mode_var = tk.StringVar()
    app.click_mode_combobox = ttk.Combobox(
        config_frame,
        textvariable=app.click_mode_var,
        values=["SendMessage消息点击", "PyAutoGUI硬件点击"],
        state="readonly",
        width=35
    )
    app.click_mode_combobox.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)
    app.click_mode_combobox.bind("<<ComboboxSelected>>", app._on_click_mode_change)
    app.click_mode_combobox.bind("<FocusOut>", lambda e: app.click_mode_combobox.selection_clear())

    ttk.Label(config_frame, text="截图模式：").grid(row=1, column=0, padx=5, pady=2, sticky="w")
    app.screenshot_mode_var = tk.StringVar(value=main_config["GENERAL"]["screenshot_mode"])
    screenshot_mode_combo = ttk.Combobox(config_frame, textvariable=app.screenshot_mode_var,
        values=["Win32GUI", "PrintWindow", "Win32Memory", "ADB"], state="readonly", width=35)
    screenshot_mode_combo.grid(row=1, column=1, padx=5, pady=3, sticky="w")
    screenshot_mode_combo.bind("<<ComboboxSelected>>", app.on_screenshot_mode_change)
    screenshot_mode_combo.bind("<FocusOut>", lambda e: screenshot_mode_combo.selection_clear())

    ttk.Label(config_frame, text="ADB设备Serial：").grid(row=2, column=0, padx=5, pady=3, sticky="w")
    app.adb_device_serial_var = tk.StringVar(value=main_config["ADBConfig"]["adb_device_serial"])
    adb_device_serial_entry = ttk.Entry(config_frame, textvariable=app.adb_device_serial_var, width=38)
    adb_device_serial_entry.grid(row=2, column=1, padx=5, pady=3, sticky="w")
    adb_device_serial_entry.bind("<FocusOut>", app.on_adb_device_serial_change)

    def comfort_confirm():
        app.log("✅ 设备Serial已更新")

    comfort_btn = ttk.Button(config_frame, text="确认", command=comfort_confirm)
    comfort_btn.grid(row=2, column=2, padx=(0, 5), pady=3, sticky="w")

    return other_frame
