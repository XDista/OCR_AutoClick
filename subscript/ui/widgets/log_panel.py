"""运行日志区域构建器。"""

import tkinter as tk
from tkinter import ttk

from theme.theme_manager import (
    apply_theme_to_log,
    apply_theme_to_log_scrollbar,
    get_log_colors,
)


def build_log_panel(app, root):
    """在窗口底部构建运行日志区域。"""
    log_frame = ttk.LabelFrame(root, text="运行日志", padding=app._px(10))
    log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    log_bg, log_fg = get_log_colors()
    log_text_frame = ttk.Frame(log_frame)
    log_text_frame.pack(fill=tk.BOTH, expand=True)

    app.log_text = tk.Text(log_text_frame, wrap=tk.WORD, state=tk.DISABLED,
                           bg=log_bg, fg=log_fg, height=10)
    app.log_scrollbar = tk.Scrollbar(log_text_frame, orient=tk.VERTICAL, command=app.log_text.yview)
    app.log_text.configure(yscrollcommand=app.log_scrollbar.set)
    app.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    app.log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    apply_theme_to_log(app.log_text)
    apply_theme_to_log_scrollbar(app.log_scrollbar)

    return log_frame
