"""“目标窗口”标签页构建器。"""

import tkinter as tk
from tkinter import ttk


def build_window_tab(app, notebook):
    """构建并注册“目标窗口”标签页。"""
    window_frame = ttk.Frame(notebook.content)
    notebook.add(window_frame, text="目标窗口")

    select_frame = ttk.LabelFrame(window_frame, text="窗口选择", padding=app._px(5))
    select_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(select_frame, text="选择目标窗口：").grid(row=0, column=0, padx=5, pady=3, sticky=tk.W)

    app.window_var = tk.StringVar()
    app.window_combobox = ttk.Combobox(
        select_frame,
        textvariable=app.window_var,
        state="readonly",
        width=60
    )
    app.window_combobox.bind("<<ComboboxSelected>>", app._on_window_change)
    app.window_combobox.bind("<FocusOut>", lambda e: app.window_combobox.selection_clear())
    app.window_combobox.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)

    ttk.Button(select_frame, text="刷新列表", command=app._load_window_combobox).grid(row=0, column=2, padx=5, pady=3)
    ttk.Button(select_frame, text="模糊匹配配置", command=app._edit_window_match_config).grid(row=0, column=3, padx=5, pady=3)

    info_frame = ttk.LabelFrame(window_frame, text="窗口信息", padding=app._px(5))
    info_frame.pack(fill=tk.X, padx=10, pady=2)

    app.window_info_var = tk.StringVar(value="未选择窗口 | 标题：- | 进程：- | 句柄：-")
    ttk.Label(info_frame, textvariable=app.window_info_var).pack(side=tk.LEFT, padx=5, pady=2)

    schedule_frame = ttk.LabelFrame(window_frame, text="定时运行配置", padding=app._px(5))
    schedule_frame.pack(fill=tk.X, padx=10, pady=2)

    schedule_inner = ttk.Frame(schedule_frame)
    schedule_inner.pack(fill=tk.X, padx=5, pady=3)

    app.enable_schedule_var = tk.BooleanVar()
    schedule_check = ttk.Checkbutton(
        schedule_inner,
        text="启用定时运行",
        variable=app.enable_schedule_var,
        command=app._toggle_schedule_widgets
    )
    schedule_check.pack(side=tk.LEFT, padx=5, pady=3)

    ttk.Label(schedule_inner, text="定时时间：").pack(side=tk.LEFT, padx=5, pady=3)
    app.schedule_time_var = tk.StringVar(value="00:00:00")
    app.schedule_time_entry = ttk.Entry(
        schedule_inner,
        textvariable=app.schedule_time_var,
        width=12
    )
    app.schedule_time_entry.pack(side=tk.LEFT, padx=5, pady=3)
    ttk.Label(schedule_inner, text="（HH:MM:SS）").pack(side=tk.LEFT, padx=5, pady=3)

    ttk.Label(schedule_inner, text="运行模式：").pack(side=tk.LEFT, padx=5, pady=3)
    app.schedule_mode_var = tk.StringVar()
    app.schedule_mode_combobox = ttk.Combobox(
        schedule_inner,
        textvariable=app.schedule_mode_var,
        values=["仅一次", "始终"],
        state="readonly",
        width=8
    )
    app.schedule_mode_combobox.pack(side=tk.LEFT, padx=5, pady=3)
    app.schedule_mode_combobox.bind("<FocusOut>", lambda e: app.schedule_mode_combobox.selection_clear())
    app.schedule_mode_combobox.current(0)

    ttk.Button(
        schedule_inner,
        text="保存配置",
        command=app._save_schedule_config
    ).pack(side=tk.LEFT, padx=10, pady=3)

    placeholder_frame = ttk.LabelFrame(window_frame, text="功能", padding=app._px(5))
    placeholder_frame.pack(fill=tk.X, padx=10, pady=2)

    restart_btn = ttk.Button(
        placeholder_frame,
        text="重启脚本",
        command=app._restart_script
    )
    restart_btn.pack(side=tk.LEFT, padx=5, pady=3)

    ttk.Label(placeholder_frame, text="任务模式：").pack(side=tk.LEFT, padx=(15, 2), pady=3)
    app.task_mode_display = {"template": "模板匹配", "ocr": "OCR任务"}
    app.task_mode_rev = {v: k for k, v in app.task_mode_display.items()}
    app.task_mode_var = tk.StringVar(value=app.task_mode_display.get(app.task_mode, "模板匹配"))
    app.task_mode_combo = ttk.Combobox(
        placeholder_frame,
        textvariable=app.task_mode_var,
        values=["模板匹配", "OCR任务"],
        state="readonly",
        width=10
    )
    app.task_mode_combo.pack(side=tk.LEFT, padx=2, pady=3)
    app.task_mode_combo.bind("<FocusOut>", lambda e: app.task_mode_combo.selection_clear())

    def _on_task_mode_change(*args):
        display_name = app.task_mode_var.get()
        mode = app.task_mode_rev.get(display_name, "template")
        if mode != app.task_mode:
            app.task_mode = mode
            app._save_task_mode_to_config(mode)
            app.log(f"✅ 任务模式已切换为：{display_name}")
    app.task_mode_var.trace_add("write", _on_task_mode_change)

    about_btn = ttk.Button(
        placeholder_frame,
        text="关于",
        command=app._show_about_dialog
    )
    about_btn.pack(side=tk.RIGHT, padx=5, pady=3)

    return window_frame
