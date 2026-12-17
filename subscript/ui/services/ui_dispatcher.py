"""Tk 主线程回调分发与线程安全日志队列。"""

import datetime
import queue
import threading
import tkinter as tk


class UiDispatcher:
    """把工作线程的日志与回调安全地转到 Tk 主线程执行。"""

    _MAX_LOG_LINES = 5000

    def __init__(self, app):
        self.app = app
        self._ui_queue = queue.Queue()
        self._log_queue = queue.Queue()

    def call_in_main(self, func):
        """线程安全地把回调交给 Tk 主线程执行。"""
        if threading.current_thread() is threading.main_thread():
            func()
        else:
            self._ui_queue.put(func)

    def drain(self):
        """在主线程定时消费日志队列与 UI 回调队列。"""
        app = self.app
        try:
            while True:
                try:
                    msg = self._log_queue.get_nowait()
                except queue.Empty:
                    break
                self.append_log(msg)
            while True:
                try:
                    func = self._ui_queue.get_nowait()
                except queue.Empty:
                    break
                try:
                    func()
                except Exception:
                    pass
        finally:
            try:
                if app.root.winfo_exists():
                    app.root.after(50, self.drain)
            except Exception:
                pass

    def log(self, msg):
        """线程安全日志：非主线程调用时入队，由主线程刷新。"""
        if threading.current_thread() is threading.main_thread():
            self.append_log(msg)
        else:
            self._log_queue.put(msg)

    def append_log(self, msg):
        app = self.app
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        app.log_text.config(state=tk.NORMAL)

        line_count = int(app.log_text.index("end-1c").split(".")[0])
        if line_count >= self._MAX_LOG_LINES:
            delete_lines = line_count - self._MAX_LOG_LINES + 500
            app.log_text.delete("1.0", f"{delete_lines}.0")

        app.log_text.insert(tk.END, f"[{ts}] {msg}\n")

        if app.auto_scroll:
            app.log_text.see(tk.END)

        app.root.update_idletasks()
        app.log_text.config(state=tk.DISABLED)

    def clear_log(self):
        app = self.app
        app.log_text.config(state=tk.NORMAL)
        app.log_text.delete(1.0, tk.END)
        app.log_text.config(state=tk.DISABLED)
