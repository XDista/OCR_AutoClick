"""启动/停止控制栏构建器。"""

import tkinter as tk
from tkinter import ttk


def build_control_bar(app, root):
    """在窗口底部构建控制按钮栏。"""
    control_frame = ttk.Frame(root)
    control_frame.pack(fill=tk.X, padx=10, pady=5)

    app.start_btn = ttk.Button(control_frame, text="启动", command=app._start)
    app.start_btn.pack(side=tk.LEFT, padx=5)
    app.stop_btn = ttk.Button(control_frame, text="停止", command=app._stop, state=tk.DISABLED)
    app.stop_btn.pack(side=tk.LEFT, padx=5)
    ttk.Button(control_frame, text="编辑总配置", command=app._edit_main_config).pack(side=tk.LEFT, padx=5)
    app.scroll_btn = ttk.Button(control_frame, text="日志自动滚动：开", command=app._toggle_auto_scroll)
    app.scroll_btn.pack(side=tk.RIGHT, padx=5)

    ttk.Button(control_frame, text="清除日志", command=app._clear_log).pack(side=tk.RIGHT, padx=5)

    return control_frame
