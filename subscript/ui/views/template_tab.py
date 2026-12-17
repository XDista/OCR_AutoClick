"""“图像模板匹配”标签页构建器。"""

import tkinter as tk
from tkinter import ttk


def build_template_tab(app, notebook):
    """构建并注册“图像模板匹配”标签页。"""
    task_frame = ttk.Frame(notebook.content)
    notebook.add(task_frame, text="图像模板匹配")

    task_group_frame = ttk.LabelFrame(task_frame, text="模板匹配任务组", padding=app._px(5))
    task_group_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(task_group_frame, text="选择任务组：").pack(side=tk.LEFT, padx=5, pady=3)
    app.task_var = tk.StringVar()
    app.task_combobox = ttk.Combobox(task_group_frame, textvariable=app.task_var, state="readonly", width=25)
    app.task_combobox.pack(side=tk.LEFT, padx=2, pady=3)
    app.task_combobox.bind("<<ComboboxSelected>>", app._on_task_group_change)
    app.task_combobox.bind("<FocusOut>", lambda e: app.task_combobox.selection_clear())
    ttk.Button(task_group_frame, text="刷新", command=app._load_task_groups).pack(side=tk.LEFT, padx=2, pady=3)
    ttk.Button(task_group_frame, text="新建", command=app._new_task_group).pack(side=tk.LEFT, padx=2, pady=3)
    ttk.Button(task_group_frame, text="编辑", command=app._edit_task_config).pack(side=tk.LEFT, padx=2, pady=3)
    ttk.Button(task_group_frame, text="坐标拾取", command=app._open_screenxy).pack(side=tk.LEFT, padx=2, pady=3)

    match_step_frame = ttk.LabelFrame(task_frame, text="模板匹配配置", padding=app._px(15))
    match_step_frame.pack(fill=tk.X, padx=10, pady=2)

    app.match_step_var = tk.StringVar()
    app._load_match_step_from_config()

    ttk.Label(match_step_frame, text="匹配缩略图步长：").grid(row=0, column=0, padx=5, pady=3, sticky=tk.W)
    step_entry = ttk.Entry(
        match_step_frame,
        textvariable=app.match_step_var,
        width=20
    )
    step_entry.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)

    ttk.Button(
        match_step_frame,
        text="保存步长",
        command=app._save_match_step_to_config
    ).grid(row=0, column=2, padx=5, pady=3)

    ttk.Label(
        match_step_frame,
        text="（步长范围：0.001~0.2，默认0.05）",
        foreground="#666666"
    ).grid(row=0, column=3, padx=5, pady=3, sticky=tk.W)

    match_threshold_frame = ttk.LabelFrame(task_frame, text="相似度阈值", padding=app._px(10))
    match_threshold_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(match_threshold_frame, text="匹配相似度：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    app.match_threshold_var = tk.DoubleVar(value=app.match_threshold)
    match_threshold_scale = ttk.Scale(
        match_threshold_frame,
        from_=0.5, to=1.0,
        variable=app.match_threshold_var,
        orient=tk.HORIZONTAL,
        length=app._px(150)
    )
    match_threshold_scale.grid(row=0, column=1, padx=2, pady=3, sticky="w")
    app.match_threshold_label = ttk.Label(match_threshold_frame, text=f"{app.match_threshold:.2f}", width=4)
    app.match_threshold_label.grid(row=0, column=2, padx=2, pady=3, sticky="w")

    def _on_match_threshold_drag(value):
        val = round(float(value), 2)
        app.match_threshold_label.config(text=f"{val:.2f}")

    def _on_match_threshold_release(event):
        val = round(app.match_threshold_var.get(), 2)
        app._save_template_match_config_key("match_threshold", str(val))
        app.log(f"✅ 模板匹配相似度阈值已更新为：{val:.2f}")

    match_threshold_scale.config(command=_on_match_threshold_drag)
    match_threshold_scale.bind("<ButtonRelease-1>", _on_match_threshold_release)

    app.match_test_btn = ttk.Button(match_threshold_frame, text="开始测试", command=app._start_match_test)
    app.match_test_btn.grid(row=1, column=0, padx=5, pady=(9, 3))
    app.match_stop_btn = ttk.Button(match_threshold_frame, text="停止测试",
                                     command=app._stop_match_test,
                                     state=tk.DISABLED)
    app.match_stop_btn.grid(row=1, column=1, padx=5, pady=(9, 3))

    return task_frame
