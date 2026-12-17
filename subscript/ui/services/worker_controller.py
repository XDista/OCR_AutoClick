"""工作线程的启动、停止与回收控制。"""

import threading
import time
import tkinter as tk

from task_worker import RunToken, worker, worker_ocr
from ui.services.config_service import (
    ensure_section,
    read_main_config,
    write_main_config,
)


class WorkerController:
    """管理模板匹配与 OCR 工作线程的生命周期。

    状态集中保存在本对象中，AutoClickGUI 通过属性代理继续暴露
    ``thread``、``ocr_thread``、``worker_generation`` 与 ``_active_token``，
    保持工作线程及其它模块的现有接口不变。
    """

    def __init__(self, app):
        self.app = app
        self.thread = None
        self.ocr_thread = None
        self.worker_generation = 0
        self.active_token = None

    def _has_alive_workers(self):
        return any(
            thread and thread.is_alive()
            for thread in (self.thread, self.ocr_thread)
        )

    def wait_workers_stopped(self, join_timeout=5.0):
        """向当前运行令牌发出停止请求并等待工作线程退出；返回是否已全部退出。"""
        for thread in (self.thread, self.ocr_thread):
            token = getattr(thread, "run_token", None) if thread else None
            if token is not None:
                token.request_stop()
        if self.active_token is not None:
            self.active_token.request_stop()
        for thread in (self.thread, self.ocr_thread):
            if thread and thread.is_alive():
                thread.join(timeout=join_timeout)
        return not self._has_alive_workers()

    def poll_worker_shutdown(self):
        """停止超时后轮询，线程真正退出后再恢复启动按钮。"""
        app = self.app
        if self._has_alive_workers():
            app.root.after(100, self.poll_worker_shutdown)
            return
        app.start_btn.config(state=tk.NORMAL)
        app.stop_btn.config(state=tk.DISABLED)

    def start(self):
        """按当前任务模式启动工作线程。"""
        app = self.app
        if app.task_mode == "ocr":
            self.start_ocr()
            return

        if self._has_alive_workers():
            app.log("⏳ 等待旧线程停止...")
            start_wait = time.time()
            stopped = self.wait_workers_stopped(5.0)
            wait_time = time.time() - start_wait
            if not stopped:
                app.log(f"⚠️ 旧线程仍在收尾（等待{wait_time:.2f}秒），本次未启动，请稍后重试")
                app.start_btn.config(state=tk.NORMAL)
                app.stop_btn.config(state=tk.DISABLED)
                return
            app.log(f"✅ 旧线程已停止（耗时{wait_time:.2f}秒）")

        self.worker_generation += 1
        main_config = read_main_config()
        ensure_section(main_config, "TemplateMatchConfig")["current_task_group"] = app.task_var.get()
        write_main_config(main_config)

        token = RunToken(self.worker_generation)
        self.active_token = token
        self.thread = threading.Thread(target=worker, args=(app, token), daemon=True)
        self.thread.run_token = token
        self.thread.start()

        app.start_btn.config(state=tk.DISABLED)
        app.stop_btn.config(state=tk.NORMAL)
        app.log("🚀 程序已启动！")

    def start_ocr(self):
        """启动 OCR 工作线程。"""
        app = self.app
        if self._has_alive_workers():
            app.log("⏳ 等待旧OCR线程停止...")
            start_wait = time.time()
            stopped = self.wait_workers_stopped(5.0)
            wait_time = time.time() - start_wait
            if not stopped:
                app.log(f"⚠️ 旧OCR线程仍在收尾（等待{wait_time:.2f}秒），本次未启动，请稍后重试")
                app.start_btn.config(state=tk.NORMAL)
                app.stop_btn.config(state=tk.DISABLED)
                return
            app.log(f"✅ 旧OCR线程已停止（耗时{wait_time:.2f}秒）")

        self.worker_generation += 1
        main_config = read_main_config()
        ensure_section(main_config, "OCRConfig")["current_ocr_task"] = app.ocr_task_var.get()
        write_main_config(main_config)

        token = RunToken(self.worker_generation)
        self.active_token = token
        self.ocr_thread = threading.Thread(target=worker_ocr, args=(app, token), daemon=True)
        self.ocr_thread.run_token = token
        self.ocr_thread.start()

        app.start_btn.config(state=tk.DISABLED)
        app.stop_btn.config(state=tk.NORMAL)
        app.log("🚀 OCR任务已启动！")

    def stop_ocr(self):
        """手动停止 OCR 工作线程。"""
        app = self.app
        self.worker_generation += 1
        stopped = self.wait_workers_stopped(1.0)
        if not stopped:
            app.start_btn.config(state=tk.DISABLED)
            app.root.after(100, self.poll_worker_shutdown)
        app.log("🛑 OCR任务已手动停止")

    def stop(self, is_manual=True):
        """停止当前工作线程并同步界面按钮状态。"""
        app = self.app
        if app._ocr_test_instance is not None:
            app._ocr_test_instance.cancel()
            app._ocr_test_instance = None
        self.worker_generation += 1
        stopped = self.wait_workers_stopped(1.0)
        app.start_btn.config(state=tk.NORMAL if stopped else tk.DISABLED)
        app.stop_btn.config(state=tk.DISABLED)
        app.ocr_test_btn.config(state=tk.NORMAL)
        if not stopped:
            app.root.after(100, self.poll_worker_shutdown)
        if is_manual:
            app.log("🛑 用户手动停止任务")
        else:
            app.log("🛑 任务因条件触发自动停止")

    def shutdown(self, join_timeout=3.0):
        """窗口关闭时的清理：使旧运行令牌失效并等待线程退出。"""
        self.worker_generation += 1
        return self.wait_workers_stopped(join_timeout)
