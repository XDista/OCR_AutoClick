import os
import time
import configparser
import threading
import queue
import datetime
import webbrowser
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkfont
import subprocess
import sys
from pynput import keyboard
from pynput.keyboard import Key
from theme.theme_manager import (
    apply_theme,
    apply_theme_to_log,
    apply_theme_to_log_scrollbar,
    apply_theme_to_window,
    get_current_colors,
    get_log_colors,
    get_theme_names,
    get_theme_name,
    get_theme_id_by_name,
    load_theme_config,
    save_theme_config,
    CustomNotebook,
)
from ocr_engine import OCREngine, cleanup_ocr_reader, has_loaded_reader
from ocr_test import OCRTest
from img_match_test import ImgMatchTest
from project_paths import BASE_DIR, MAIN_CONFIG_PATH, TASKS_DIR
from config_manager import init_main_config, init_task_config
from window_utils import (
    get_all_visible_windows_simple,
    get_target_window_from_config,
)
from screenshot_capture import (
    get_adb_executable_path,
    validate_adb_environment,
)
from task_worker import worker, worker_ocr, RunToken
from dpi_scaling import (
    get_dpi_scale,
    scale_pixels,
    scale_geometry,
    patch_geometry_managers,
)

# 标签页内容底部补偿高度（96 DPI 基准，仅作字体度量失败时的兜底）。
# ttk.LabelFrame 的标题绘制在边框上沿之上；在标签页内容底部补上“标题行高的一半
# 再减 1px”，即可让最后一个分组框的下框线到标签页底边的间距，与第一个分组框
# 上框线到标签栏下框线的间距一致。实际值按当前主题的标题字体动态计算，以适配
# Windows 不同缩放比例。
TAB_CONTENT_BOTTOM_EXTRA = 9


class AutoClickGUI:
    def __init__(self, root, version="1.0.0"):
        self.root = root
        self.root.title("自动识别点击工具")
        self.version = version

        config = init_main_config()

        def _cfg_str(section, key, default):
            raw = str(config[section].get(key, "")).strip()
            return raw if raw else default

        def _cfg_int(section, key, default):
            raw = str(config[section].get(key, "")).strip()
            try:
                return int(raw)
            except (ValueError, TypeError):
                return default

        def _cfg_float(section, key, default):
            raw = str(config[section].get(key, "")).strip()
            try:
                return float(raw)
            except (ValueError, TypeError):
                return default

        def _cfg_bool(section, key, default):
            raw = str(config[section].get(key, "")).strip().lower()
            if raw in ("1", "true", "yes", "on"):
                return True
            if raw in ("0", "false", "no", "off"):
                return False
            return default

        # DPI 缩放因子（相对 96 DPI 基准），用于把固定像素尺寸换算到当前缩放
        self.dpi_scale = get_dpi_scale(self.root)
        # 让 pack/grid 的 padx/pady/ipadx/ipady 自动按 DPI 等比缩放
        patch_geometry_managers(self.dpi_scale)

        selfgeometry = _cfg_str("WindowConfig", "selfgeometry", "1200x600")
        selfxy_resizable = _cfg_int("WindowConfig", "selfxy_resizable", 1)
        self.root.geometry(self._scale_geometry(selfgeometry))
        self.root.resizable(selfxy_resizable, selfxy_resizable)

        self.ocr_lang = _cfg_str("OCRConfig", "ocr_language", "ch_sim, en")
        self.ocr_device = _cfg_str("OCRConfig", "ocr_device", "cpu")
        self.ocr_conf = _cfg_float("OCRConfig", "ocr_confidence", 0.7)
        self.ocr_gray = _cfg_bool("OCRConfig", "ocr_grayscale", True)
        self.ocr_thresh = _cfg_bool("OCRConfig", "ocr_threshold", False)

        det_limit_type = _cfg_str("OCRConfig", "det_limit_type", "min")
        if det_limit_type not in ("min", "max"):
            det_limit_type = "min"
        self.ocr_rapidocr_params = {
            "rec_batch_num": _cfg_int("OCRConfig", "rec_batch_num", 6),
            "cls_batch_num": _cfg_int("OCRConfig", "cls_batch_num", 6),
            "det_limit_type": det_limit_type,
            "det_limit_side_len": _cfg_int("OCRConfig", "det_limit_side_len", 736),
            "use_cls": _cfg_bool("OCRConfig", "use_cls", True),
        }
        self.task_mode = _cfg_str("GENERAL", "task_mode", "template")
        self.match_threshold = _cfg_float("TemplateMatchConfig", "match_threshold", 0.9)

        saved_theme = load_theme_config(MAIN_CONFIG_PATH)
        if saved_theme and saved_theme in ("light", "dark"):
            apply_theme(root, saved_theme)
        else:
            apply_theme(root, "light")

        self.thread = None
        self.ocr_thread = None
        self.auto_scroll = True
        self.window_list = []
        self.SCREENXY_PATH = os.path.join(BASE_DIR, "subscript", "screenxy.pyw")
        self.adb_screenshot_path = os.path.join(BASE_DIR, "subscript", "adb_screenshot.pyw")
        self.SYNC_FILE_PATH = os.path.join(BASE_DIR, "subscript", "sync_file.py")

        self.stop_event = threading.Event()
        self.worker_generation = 0
        # 兼容保留：工作线程的停止已改为使用每次运行独立的 RunToken
        self.stop_flag = False
        self._ui_queue = queue.Queue()
        self._log_queue = queue.Queue()
        self._active_token = None

        self.ocr_engine = OCREngine()
        self.ocr_engine.configure(
            device=self.ocr_device,
            language=self.ocr_lang,
            confidence_threshold=self.ocr_conf,
            rapidocr_params=self.ocr_rapidocr_params,
        )
        self.ocr_task_dir = os.path.join(BASE_DIR, "task_ocr")
        self._ocr_test_instance = None
        self._ocr_model_loading = False
        self._img_match_test_instance = None

        self.hotkey_keys = {Key.f9, Key.f10}
        self.pressed_keys = set()
        self.key_listener = None
        self._init_hotkey_listener()

        self._create_widgets()
        self._refresh_ocr_device_list()
        self._load_task_groups()
        self._load_schedule_config()
        self._load_window_combobox()
        self._load_default_window_from_config()
        self.root.after(50, self._drain_ui_queue)

    def _px(self, value):
        """按当前 DPI 缩放因子换算固定像素尺寸（支持单个值或元组）"""
        return scale_pixels(value, self.dpi_scale)

    def _scale_geometry(self, geometry):
        """缩放 'WxH' 或 'WxH+X+Y' 形式 geometry 字符串中的宽高"""
        return scale_geometry(geometry, self.dpi_scale)

    def _init_hotkey_listener(self):
        def on_key_press(key):
            try:
                self.pressed_keys.add(key)
                if self.hotkey_keys.issubset(self.pressed_keys):
                    self._handle_hotkey_trigger()
            except Exception as e:
                self.log(f"热键按下异常：{str(e)}")

        def on_key_release(key):
            try:
                if key in self.pressed_keys:
                    self.pressed_keys.remove(key)
            except Exception as e:
                self.log(f"热键释放异常：{str(e)}")

        self.key_listener = keyboard.Listener(on_press=on_key_press, on_release=on_key_release)
        self.key_listener.daemon = True
        self.key_listener.start()

    def _handle_hotkey_trigger(self):
        if hasattr(self, "_hotkey_locked") and self._hotkey_locked:
            return
        self._hotkey_locked = True
        self.pressed_keys.clear()
        self.root.after(500, lambda: setattr(self, "_hotkey_locked", False))

        self.root.after(0, self._execute_hotkey_action)

    def _execute_hotkey_action(self):
        active_thread = self.thread if self.task_mode == "template" else self.ocr_thread
        if active_thread and active_thread.is_alive():
            self._stop(is_manual=True)
            self.log(f"🛑 热键(F9+F10)触发：停止{'任务组' if self.task_mode == 'template' else 'OCR任务'}")
        else:
            self._start()
            self.log(f"▶️ 热键(F9+F10)触发：启动{'任务组' if self.task_mode == 'template' else 'OCR任务'}")

    def _on_window_close(self):
        if self.key_listener and self.key_listener.is_alive():
            self.key_listener.stop()
        self.worker_generation += 1
        self._wait_workers_stopped(3.0)
        try:
            cleanup_ocr_reader()
        except Exception:
            pass
        try:
            from gpu_accelerator import get_gpu_accelerator
            get_gpu_accelerator().disable_opencv_accel()
        except Exception:
            pass
        self.root.destroy()

    def on_screenshot_mode_change(self, event=None):
        try:
            config = configparser.ConfigParser()
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            config["GENERAL"]["screenshot_mode"] = self.screenshot_mode_var.get()
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
            self.log(f"✅ 截图模式已切换为：{self.screenshot_mode_var.get()}")
        except Exception as e:
            self.log(f"⚠️ 保存截图模式配置失败：{str(e)}")
            messagebox.showerror("错误", f"保存截图模式失败：{e}")

    def _on_tab_changed(self, event=None):
        for combobox in [
            getattr(self, 'window_combobox', None),
            getattr(self, 'task_combobox', None),
            getattr(self, 'click_mode_combobox', None),
            getattr(self, 'schedule_mode_combobox', None),
            getattr(self, 'theme_combobox', None),
        ]:
            if combobox:
                combobox.selection_clear()
        self.root.focus_set()
        # 切换标签页后按该页内容重新贴合高度，保证每一页的首/末框上下间距一致
        self.root.after_idle(self._fit_tab_page_height)

    def _fit_tab_page_height(self):
        """把标签页高度收紧到当前页内容所需高度，避免底部出现多余空白。"""
        notebook = getattr(self, 'main_notebook', None)
        if notebook is None:
            return
        notebook.fit_height(self._tab_bottom_compensation())

    def _prepare_tab_page_layout(self):
        """对齐各标签页内容高度后，再贴合标签页控件高度。"""
        self._equalize_tab_page_heights()
        self._fit_tab_page_height()

    def _equalize_tab_page_heights(self):
        """把各标签页内容的自然高度对齐到最大值，消除切换标签页时的像素跳动。

        只调整分组框之间的内部间距，不改变首框上方的间距和末框下方的间距，
        因此首框上框线与末框下框线到标签页上下边框线的对称关系不受影响。
        """
        notebook = getattr(self, 'main_notebook', None)
        if notebook is None:
            return
        pages = notebook.pages()
        if not pages:
            return

        # 首次调用时记录每个分组框原始的 pady（实际像素）；之后每次先还原再
        # 重新分配，避免主题切换等重复调用时补偿量被累加。
        for page in pages:
            base = getattr(page, '_tab_base_paddings', None)
            if base is None:
                base = []
                for child in page.winfo_children():
                    try:
                        info = child.pack_info()
                    except tk.TclError:
                        continue
                    pady = info.get('pady', 0)
                    if isinstance(pady, (tuple, list)):
                        top, bottom = int(pady[0]), int(pady[-1])
                    else:
                        top = bottom = int(pady)
                    base.append((child, top, bottom))
                page._tab_base_paddings = base
            for child, top, bottom in base:
                try:
                    page.tk.call('pack', 'configure', child._w, '-pady', (top, bottom))
                except tk.TclError:
                    pass

        notebook.update_idletasks()
        heights = [(page, page.winfo_reqheight()) for page in pages]
        target = max(height for _, height in heights)

        # 把高度差平均补到各分组框之间（最后一个框的下方留白保持不变）
        for page, height in heights:
            delta = target - height
            if delta <= 0:
                continue
            base = page._tab_base_paddings
            gaps = len(base) - 1
            if gaps <= 0:
                continue
            for index, (child, top, bottom) in enumerate(base[:-1]):
                add = delta // gaps + (1 if index < delta % gaps else 0)
                if not add:
                    continue
                try:
                    page.tk.call('pack', 'configure', child._w, '-pady',
                                 (top, bottom + add))
                except tk.TclError:
                    pass

        notebook.update_idletasks()

    def _tab_bottom_compensation(self):
        """计算标签页内容底部的额外留白，用于抵消分组框标题凸出的高度。

        ttk.LabelFrame 的上边框线大致绘制在标题文字的垂直中心，因此第一个
        分组框的“上框线”会比其布局上沿再低半个标题行高；分组框下边框线则
        内缩 1px。底部补“半个行高 - 1”后，首框上框线与末框下框线到标签页
        上下边框线的距离就完全相同，且会随字体/DPI 一起缩放。
        """
        try:
            style = ttk.Style(self.root)
            font_spec = style.lookup("TLabelframe.Label", "font") or "TkDefaultFont"
            line_space = tkfont.Font(root=self.root, font=font_spec).metrics("linespace")
            return max(0, int(round(line_space / 2.0)) - 1)
        except Exception:
            return self._px(TAB_CONTENT_BOTTOM_EXTRA)

    def on_adb_device_serial_change(self, event=None):
        try:
            config = configparser.ConfigParser()
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            config["ADBConfig"]["adb_device_serial"] = self.adb_device_serial_var.get().strip()
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
            self.log(f"✅ ADB设备Serial已更新为：{self.adb_device_serial_var.get().strip()}")
        except Exception as e:
            self.log(f"⚠️ 保存ADB设备Serial失败：{str(e)}")
            messagebox.showerror("错误", f"保存ADB设备Serial失败：{e}")

    def _on_click_mode_change(self, event):
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")

        selected_text = self.click_mode_var.get()
        click_mode = "sendmessage" if "SendMessage" in selected_text else "pyautogui"

        main_config["GENERAL"]["click_mode"] = click_mode
        with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
            main_config.write(f)

        self.log(f"✅ 点击模式已切换为：{selected_text}")

        self.click_mode_combobox.selection_clear()
        self.root.focus_set()

    def _on_task_group_change(self, event):
        try:
            selected_task_group = self.task_var.get().strip()
            if not selected_task_group:
                self.log("⚠️ 任务组名称不能为空，跳过配置更新")
                return

            main_config = configparser.ConfigParser()
            main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            main_config["TemplateMatchConfig"]["current_task_group"] = selected_task_group

            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                main_config.write(f)

            self.log(f"✅ 任务组已切换为：{selected_task_group}")
        except Exception as e:
            self.log(f"⚠️ 保存任务组配置失败：{str(e)}")
            messagebox.showerror("错误", f"保存任务组配置失败：{e}")
        finally:
            self.task_combobox.selection_clear()
            self.root.focus_set()

    def _on_window_change(self, event):
        try:
            idx = self.window_combobox.current()
            if idx < 0 or idx >= len(self.window_list):
                self.log("⚠️ 未选中有效窗口，跳过配置更新")
                return
            win = self.window_list[idx]

            config = configparser.ConfigParser()
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            config["GENERAL"]["target_window_hwnd"] = str(win["hwnd"])
            config["GENERAL"]["target_window_title"] = win["title"]
            config["GENERAL"]["target_program_name"] = win["process_name"]

            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)

            self._update_window_info(idx)
            self.log(f"✅ 窗口已切换为：{win['display']}，配置已实时更新")
        except Exception as e:
            self.log(f"⚠️ 保存窗口配置失败：{str(e)}")
            messagebox.showerror("错误", f"保存窗口配置失败：{e}")
        finally:
            self.window_combobox.selection_clear()
            self.root.focus_set()

    def _run_adb_command(self):
        full_cmd_input = self.adb_cmd_var.get().strip()
        if not full_cmd_input:
            self.log("⚠️ ADB命令不能为空！请输入完整命令（如'adb devices'、'adb shell'）")
            return

        if not full_cmd_input.startswith("adb"):
            self.log(f"❌ 命令格式错误！必须以'adb'开头（当前输入：{full_cmd_input}）")
            return
        if len(full_cmd_input) > 3 and not full_cmd_input[3].isspace():
            self.log(f"❌ 命令格式错误！'adb'后必须跟空格（当前输入：{full_cmd_input}，正确示例：'adb devices'）")
            return

        adb_valid, adb_path_or_msg = get_adb_executable_path()
        if not adb_valid:
            self.log(f"❌ ADB环境不可用：{adb_path_or_msg}")
            return

        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        adb_usage_mode = main_config["ADBConfig"].get("adb_usage_mode", "1")

        cmd_params = full_cmd_input[3:].lstrip()

        if adb_usage_mode == "3":
            final_cmd = full_cmd_input
        else:
            if cmd_params:
                final_cmd = f'"{adb_path_or_msg}" {cmd_params}'
            else:
                final_cmd = f'"{adb_path_or_msg}"'

        self.log(f"▶️ 正在执行ADB命令：{final_cmd}")
        try:
            result = subprocess.run(
                final_cmd,
                shell=True,
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                encoding="utf-8",
                timeout=30
            )
            if not cmd_params:
                self.log(f"✅ ADB无参数命令执行成功（显示帮助信息）！")
            else:
                self.log(f"✅ ADB命令执行成功！")

            if result.stdout:
                self.log(f"📤 输出：\n{result.stdout.strip()}")
            if result.stderr:
                self.log(f"⚠️ 警告输出：\n{result.stderr.strip()}")
        except subprocess.TimeoutExpired:
            self.log(f"❌ ADB命令执行超时（30秒）：{final_cmd}")
        except subprocess.CalledProcessError as e:
            if not cmd_params and e.returncode == 1 and e.stdout:
                self.log(f"✅ ADB无参数命令执行成功（返回码1为正常现象）！")
                self.log(f"📤 输出（ADB帮助信息）：\n{e.stdout.strip()}")
            else:
                self.log(f"❌ ADB命令执行失败（返回码：{e.returncode}）")
                self.log(f"命令：{final_cmd}")
                if e.stdout:
                    self.log(f"📤 输出：\n{e.stdout.strip()}")
                if e.stderr:
                    self.log(f"❌ 错误输出：\n{e.stderr.strip()}")
        except Exception as e:
            self.log(f"❌ ADB命令执行异常：{str(e)}")

    def _create_widgets(self):
        colors = get_current_colors()
        main_notebook = CustomNotebook(self.root, colors, on_tab_change=self._on_tab_changed)
        self.main_notebook = main_notebook
        main_notebook.pack(fill=tk.BOTH, padx=10, pady=5)
        # 初始高度仅作为占位，构建完成后会按当前标签页内容的自然高度重新贴合
        main_notebook.config(height=self._px(320))
        main_notebook.pack_propagate(False)

        window_frame = ttk.Frame(main_notebook.content)
        main_notebook.add(window_frame, text="目标窗口")

        select_frame = ttk.LabelFrame(window_frame, text="窗口选择", padding=self._px(5))
        select_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(select_frame, text="选择目标窗口：").grid(row=0, column=0, padx=5, pady=3, sticky=tk.W)

        self.window_var = tk.StringVar()
        self.window_combobox = ttk.Combobox(
            select_frame,
            textvariable=self.window_var,
            state="readonly",
            width=60
        )
        self.window_combobox.bind("<<ComboboxSelected>>", self._on_window_change)
        self.window_combobox.bind("<FocusOut>", lambda e: self.window_combobox.selection_clear())
        self.window_combobox.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)

        ttk.Button(select_frame, text="刷新列表", command=self._load_window_combobox).grid(row=0, column=2, padx=5, pady=3)
        ttk.Button(select_frame, text="模糊匹配配置", command=self._edit_window_match_config).grid(row=0, column=3, padx=5, pady=3)

        info_frame = ttk.LabelFrame(window_frame, text="窗口信息", padding=self._px(5))
        info_frame.pack(fill=tk.X, padx=10, pady=2)

        self.window_info_var = tk.StringVar(value="未选择窗口 | 标题：- | 进程：- | 句柄：-")
        ttk.Label(info_frame, textvariable=self.window_info_var).pack(side=tk.LEFT, padx=5, pady=2)

        schedule_frame = ttk.LabelFrame(window_frame, text="定时运行配置", padding=self._px(5))
        schedule_frame.pack(fill=tk.X, padx=10, pady=2)

        schedule_inner = ttk.Frame(schedule_frame)
        schedule_inner.pack(fill=tk.X, padx=5, pady=3)

        self.enable_schedule_var = tk.BooleanVar()
        schedule_check = ttk.Checkbutton(
            schedule_inner,
            text="启用定时运行",
            variable=self.enable_schedule_var,
            command=self._toggle_schedule_widgets
        )
        schedule_check.pack(side=tk.LEFT, padx=5, pady=3)

        ttk.Label(schedule_inner, text="定时时间：").pack(side=tk.LEFT, padx=5, pady=3)
        self.schedule_time_var = tk.StringVar(value="00:00:00")
        self.schedule_time_entry = ttk.Entry(
            schedule_inner,
            textvariable=self.schedule_time_var,
            width=12
        )
        self.schedule_time_entry.pack(side=tk.LEFT, padx=5, pady=3)
        ttk.Label(schedule_inner, text="（HH:MM:SS）").pack(side=tk.LEFT, padx=5, pady=3)

        ttk.Label(schedule_inner, text="运行模式：").pack(side=tk.LEFT, padx=5, pady=3)
        self.schedule_mode_var = tk.StringVar()
        self.schedule_mode_combobox = ttk.Combobox(
            schedule_inner,
            textvariable=self.schedule_mode_var,
            values=["仅一次", "始终"],
            state="readonly",
            width=8
        )
        self.schedule_mode_combobox.pack(side=tk.LEFT, padx=5, pady=3)
        self.schedule_mode_combobox.bind("<FocusOut>", lambda e: self.schedule_mode_combobox.selection_clear())
        self.schedule_mode_combobox.current(0)

        ttk.Button(
            schedule_inner,
            text="保存配置",
            command=self._save_schedule_config
        ).pack(side=tk.LEFT, padx=10, pady=3)

        placeholder_frame = ttk.LabelFrame(window_frame, text="功能", padding=self._px(5))
        placeholder_frame.pack(fill=tk.X, padx=10, pady=2)

        restart_btn = ttk.Button(
            placeholder_frame,
            text="重启脚本",
            command=self._restart_script
        )
        restart_btn.pack(side=tk.LEFT, padx=5, pady=3)

        ttk.Label(placeholder_frame, text="任务模式：").pack(side=tk.LEFT, padx=(15, 2), pady=3)
        self.task_mode_display = {"template": "模板匹配", "ocr": "OCR任务"}
        self.task_mode_rev = {v: k for k, v in self.task_mode_display.items()}
        self.task_mode_var = tk.StringVar(value=self.task_mode_display.get(self.task_mode, "模板匹配"))
        self.task_mode_combo = ttk.Combobox(
            placeholder_frame,
            textvariable=self.task_mode_var,
            values=["模板匹配", "OCR任务"],
            state="readonly",
            width=10
        )
        self.task_mode_combo.pack(side=tk.LEFT, padx=2, pady=3)
        self.task_mode_combo.bind("<FocusOut>", lambda e: self.task_mode_combo.selection_clear())

        def _on_task_mode_change(*args):
            display_name = self.task_mode_var.get()
            mode = self.task_mode_rev.get(display_name, "template")
            if mode != self.task_mode:
                self.task_mode = mode
                self._save_task_mode_to_config(mode)
                self.log(f"✅ 任务模式已切换为：{display_name}")
        self.task_mode_var.trace_add("write", _on_task_mode_change)

        about_btn = ttk.Button(
            placeholder_frame,
            text="关于",
            command=self._show_about_dialog
        )
        about_btn.pack(side=tk.RIGHT, padx=5, pady=3)

        task_frame = ttk.Frame(main_notebook.content)
        main_notebook.add(task_frame, text="图像模板匹配")

        task_group_frame = ttk.LabelFrame(task_frame, text="模板匹配任务组", padding=self._px(5))
        task_group_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(task_group_frame, text="选择任务组：").pack(side=tk.LEFT, padx=5, pady=3)
        self.task_var = tk.StringVar()
        self.task_combobox = ttk.Combobox(task_group_frame, textvariable=self.task_var, state="readonly", width=25)
        self.task_combobox.pack(side=tk.LEFT, padx=2, pady=3)
        self.task_combobox.bind("<<ComboboxSelected>>", self._on_task_group_change)
        self.task_combobox.bind("<FocusOut>", lambda e: self.task_combobox.selection_clear())
        ttk.Button(task_group_frame, text="刷新", command=self._load_task_groups).pack(side=tk.LEFT, padx=2, pady=3)
        ttk.Button(task_group_frame, text="新建", command=self._new_task_group).pack(side=tk.LEFT, padx=2, pady=3)
        ttk.Button(task_group_frame, text="编辑", command=self._edit_task_config).pack(side=tk.LEFT, padx=2, pady=3)
        ttk.Button(task_group_frame, text="坐标拾取", command=self._open_screenxy).pack(side=tk.LEFT, padx=2, pady=3)

        match_step_frame = ttk.LabelFrame(task_frame, text="模板匹配配置", padding=self._px(15))
        match_step_frame.pack(fill=tk.X, padx=10, pady=2)

        self.match_step_var = tk.StringVar()
        self._load_match_step_from_config()

        ttk.Label(match_step_frame, text="匹配缩略图步长：").grid(row=0, column=0, padx=5, pady=3, sticky=tk.W)
        step_entry = ttk.Entry(
            match_step_frame,
            textvariable=self.match_step_var,
            width=20
        )
        step_entry.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)

        ttk.Button(
            match_step_frame,
            text="保存步长",
            command=self._save_match_step_to_config
        ).grid(row=0, column=2, padx=5, pady=3)

        ttk.Label(
            match_step_frame,
            text="（步长范围：0.001~0.2，默认0.05）",
            foreground="#666666"
        ).grid(row=0, column=3, padx=5, pady=3, sticky=tk.W)

        match_threshold_frame = ttk.LabelFrame(task_frame, text="相似度阈值", padding=self._px(10))
        match_threshold_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(match_threshold_frame, text="匹配相似度：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
        self.match_threshold_var = tk.DoubleVar(value=self.match_threshold)
        match_threshold_scale = ttk.Scale(
            match_threshold_frame,
            from_=0.5, to=1.0,
            variable=self.match_threshold_var,
            orient=tk.HORIZONTAL,
            length=self._px(150)
        )
        match_threshold_scale.grid(row=0, column=1, padx=2, pady=3, sticky="w")
        self.match_threshold_label = ttk.Label(match_threshold_frame, text=f"{self.match_threshold:.2f}", width=4)
        self.match_threshold_label.grid(row=0, column=2, padx=2, pady=3, sticky="w")

        def _on_match_threshold_drag(value):
            val = round(float(value), 2)
            self.match_threshold_label.config(text=f"{val:.2f}")

        def _on_match_threshold_release(event):
            val = round(self.match_threshold_var.get(), 2)
            self._save_template_match_config_key("match_threshold", str(val))
            self.log(f"✅ 模板匹配相似度阈值已更新为：{val:.2f}")

        match_threshold_scale.config(command=_on_match_threshold_drag)
        match_threshold_scale.bind("<ButtonRelease-1>", _on_match_threshold_release)

        self.match_test_btn = ttk.Button(match_threshold_frame, text="开始测试", command=self._start_match_test)
        self.match_test_btn.grid(row=1, column=0, padx=5, pady=(9, 3))
        self.match_stop_btn = ttk.Button(match_threshold_frame, text="停止测试",
                                         command=self._stop_match_test,
                                         state=tk.DISABLED)
        self.match_stop_btn.grid(row=1, column=1, padx=5, pady=(9, 3))

        ocr_frame = ttk.Frame(main_notebook.content)
        main_notebook.add(ocr_frame, text="OCR")

        ocr_task_frame = ttk.LabelFrame(ocr_frame, text="OCR 任务组", padding=self._px(5))
        ocr_task_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(ocr_task_frame, text="选择任务组：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
        self.ocr_task_var = tk.StringVar()
        self.ocr_task_combo = ttk.Combobox(
            ocr_task_frame,
            textvariable=self.ocr_task_var,
            state="readonly",
            width=25
        )
        self.ocr_task_combo.grid(row=0, column=1, padx=2, pady=3, sticky="w")
        self.ocr_task_combo.bind("<FocusOut>", lambda e: self.ocr_task_combo.selection_clear())

        def _refresh_ocr_tasks():
            tasks = self.ocr_engine.list_ocr_tasks(self.ocr_task_dir)
            self.ocr_task_combo["values"] = tasks
            if tasks:
                main_config = configparser.ConfigParser()
                main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
                current = main_config["OCRConfig"].get("current_ocr_task", "")
                if current in tasks:
                    self.ocr_task_var.set(current)
                elif not self.ocr_task_var.get() or self.ocr_task_var.get() not in tasks:
                    self.ocr_task_var.set(tasks[0])
            else:
                self.ocr_task_var.set("")

        def _on_ocr_task_change(*args):
            selected = self.ocr_task_var.get()
            if not selected:
                return
            try:
                main_config = configparser.ConfigParser()
                main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
                if "OCRConfig" not in main_config:
                    main_config["OCRConfig"] = {}
                if main_config["OCRConfig"].get("current_ocr_task") != selected:
                    main_config["OCRConfig"]["current_ocr_task"] = selected
                    with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                        main_config.write(f)
                    self.log(f"✅ OCR任务组切换为：{selected}")
                    try:
                        task_config = self.ocr_engine.load_ocr_task(selected, self.ocr_task_dir)
                        self.ocr_engine.apply_ocr_settings(task_config)
                        self.log(f"  已应用任务中的 OCR 设置")
                    except Exception as e:
                        self.log(f"  ⚠️ 应用 OCR 设置失败：{e}")
            except Exception as e:
                self.log(f"OCR任务组保存失败：{e}")

        self.ocr_task_var.trace_add("write", _on_ocr_task_change)
        ttk.Button(ocr_task_frame, text="刷新", command=_refresh_ocr_tasks).grid(
            row=0, column=2, padx=2, pady=3, sticky="w")
        ttk.Button(ocr_task_frame, text="新建", command=self._new_ocr_task).grid(
            row=0, column=3, padx=2, pady=3, sticky="w")
        ttk.Button(ocr_task_frame, text="编辑", command=self._edit_ocr_task).grid(
            row=0, column=4, padx=2, pady=3, sticky="w")
        ttk.Button(ocr_task_frame, text="检测GPU", command=self._detect_gpu).grid(
            row=0, column=5, padx=2, pady=3, sticky="w")

        ocr_param_frame = ttk.LabelFrame(ocr_frame, text="识别参数", padding=self._px(20))
        ocr_param_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(ocr_param_frame, text="识别语言：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
        self.ocr_lang_var = tk.StringVar(value=self.ocr_lang)
        ocr_lang_combo = ttk.Combobox(
            ocr_param_frame,
            textvariable=self.ocr_lang_var,
            values=["ch_sim, en", "ch_tra, en", "en", "ja, en", "ko, en",
                    "ch_sim", "ch_tra", "ja", "ko", "fr", "de", "es", "th", "vi"],
            state="readonly",
            width=35
        )
        ocr_lang_combo.grid(row=0, column=1, padx=2, pady=3, sticky="w")
        ocr_lang_combo.bind("<FocusOut>", lambda e: ocr_lang_combo.selection_clear())

        def _on_ocr_lang_change(*args):
            lang = self.ocr_lang_var.get()
            self.ocr_engine.configure(language=lang)
            self.ocr_lang = lang  # 同步给工作线程（worker_ocr 启动时读取）
            self._save_ocr_config_key("ocr_language", lang)
            self.log(f"✅ 识别语言已切换为：{lang}")
        self.ocr_lang_var.trace_add("write", _on_ocr_lang_change)

        ttk.Label(ocr_param_frame, text="置信度阈值：").grid(row=0, column=2, padx=(15, 2), pady=3, sticky="w")
        self.ocr_conf_var = tk.DoubleVar(value=self.ocr_conf)
        ocr_conf_scale = ttk.Scale(
            ocr_param_frame,
            from_=0.3, to=1.0,
            variable=self.ocr_conf_var,
            orient=tk.HORIZONTAL,
            length=self._px(100)
        )
        ocr_conf_scale.grid(row=0, column=3, padx=2, pady=3, sticky="w")
        self.ocr_conf_label = ttk.Label(ocr_param_frame, text=f"{self.ocr_conf:.2f}", width=4)
        self.ocr_conf_label.grid(row=0, column=4, padx=2, pady=3, sticky="w")

        def _on_ocr_conf_drag(value):
            """拖动滑块时：仅更新显示和引擎配置，不写入文件"""
            val = round(float(value), 2)
            self.ocr_conf_label.config(text=f"{val:.2f}")
            self.ocr_engine.configure(confidence_threshold=val)
            self.ocr_conf = val  # 同步给工作线程（worker_ocr 启动时读取）

        def _on_ocr_conf_release(value):
            """松开滑块时：写入配置文件并记录日志"""
            val = round(float(value), 2)
            self._save_ocr_config_key("ocr_confidence", str(val))
            self.log(f"✅ 置信度阈值已更新为：{val:.2f}")

        ocr_conf_scale.config(command=_on_ocr_conf_drag)
        ocr_conf_scale.bind("<ButtonRelease-1>", lambda e: _on_ocr_conf_release(self.ocr_conf_var.get()))

        ttk.Label(ocr_param_frame, text="加速设备：").grid(row=1, column=0, padx=5, pady=3, sticky="w")
        self.ocr_device_var = tk.StringVar(value=self.ocr_device)
        self.ocr_device_combo = ttk.Combobox(
            ocr_param_frame,
            textvariable=self.ocr_device_var,
            values=[self.ocr_device],
            state="readonly",
            width=35
        )
        self.ocr_device_combo.grid(row=1, column=1, padx=2, pady=3, sticky="w")
        self.ocr_device_combo.bind("<FocusOut>", lambda e: self.ocr_device_combo.selection_clear())

        def _on_ocr_device_change(*args):
            display_name = self.ocr_device_var.get()
            device = getattr(self, '_device_name_map', {}).get(display_name, display_name)
            self.ocr_engine.configure(device=device)
            self.ocr_device = device  # 同步给工作线程（worker_ocr 启动时读取）
            self._save_ocr_config_key("ocr_device", device)
            self.log(f"✅ 加速设备已切换为：{display_name}")
        self.ocr_device_var.trace_add("write", _on_ocr_device_change)

        # rapidocr_frame = ttk.LabelFrame(ocr_frame, text="RapidOCR 参数", padding="10")
        # rapidocr_frame.pack(fill=tk.X, padx=10, pady=2)

        # def _apply_int_param(var, label, ini_key, param_key):
        #     def _apply(*_args):
        #         try:
        #             val = int(var.get())
        #         except (ValueError, tk.TclError):
        #             return
        #         self.ocr_rapidocr_params[param_key] = val
        #         self.ocr_engine.configure(rapidocr_params={param_key: val})
        #         self._save_ocr_config_key(ini_key, str(val))
        #         self.log(f"✅ {label}已更新为：{val}")
        #     return _apply

        # ttk.Label(rapidocr_frame, text="识别批大小(rec_batch_num)：").grid(
        #     row=0, column=0, padx=5, pady=3, sticky="w")
        # self.ocr_rec_batch_num_var = tk.StringVar(
        #     value=str(self.ocr_rapidocr_params["rec_batch_num"]))
        # _rec_apply = _apply_int_param(
        #     self.ocr_rec_batch_num_var, "识别批大小", "rec_batch_num", "rec_batch_num")
        # rec_batch_num_spin = ttk.Spinbox(
        #     rapidocr_frame, from_=1, to=1024, textvariable=self.ocr_rec_batch_num_var,
        #     width=8, command=_rec_apply)
        # rec_batch_num_spin.grid(row=0, column=1, padx=2, pady=3, sticky="w")
        # rec_batch_num_spin.bind("<Return>", _rec_apply)
        # rec_batch_num_spin.bind("<FocusOut>", _rec_apply)

        # ttk.Label(rapidocr_frame, text="分类批大小(cls_batch_num)：").grid(
        #     row=0, column=2, padx=(15, 2), pady=3, sticky="w")
        # self.ocr_cls_batch_num_var = tk.StringVar(
        #     value=str(self.ocr_rapidocr_params["cls_batch_num"]))
        # _cls_apply = _apply_int_param(
        #     self.ocr_cls_batch_num_var, "分类批大小", "cls_batch_num", "cls_batch_num")
        # cls_batch_num_spin = ttk.Spinbox(
        #     rapidocr_frame, from_=1, to=1024, textvariable=self.ocr_cls_batch_num_var,
        #     width=8, command=_cls_apply)
        # cls_batch_num_spin.grid(row=0, column=3, padx=2, pady=3, sticky="w")
        # cls_batch_num_spin.bind("<Return>", _cls_apply)
        # cls_batch_num_spin.bind("<FocusOut>", _cls_apply)

        # ttk.Label(rapidocr_frame, text="检测边长(det_limit_side_len)：").grid(
        #     row=0, column=4, padx=(15, 2), pady=3, sticky="w")
        # self.ocr_det_limit_side_len_var = tk.StringVar(
        #     value=str(self.ocr_rapidocr_params["det_limit_side_len"]))
        # _det_side_apply = _apply_int_param(
        #     self.ocr_det_limit_side_len_var, "检测边长", "det_limit_side_len", "det_limit_side_len")
        # det_limit_side_len_spin = ttk.Spinbox(
        #     rapidocr_frame, from_=32, to=4000, textvariable=self.ocr_det_limit_side_len_var,
        #     width=8, command=_det_side_apply)
        # det_limit_side_len_spin.grid(row=0, column=5, padx=2, pady=3, sticky="w")
        # det_limit_side_len_spin.bind("<Return>", _det_side_apply)
        # det_limit_side_len_spin.bind("<FocusOut>", _det_side_apply)

        # ttk.Label(rapidocr_frame, text="检测缩放模式(det_limit_type)：").grid(
        #     row=1, column=0, padx=5, pady=3, sticky="w")
        # self.ocr_det_limit_type_var = tk.StringVar(
        #     value=self.ocr_rapidocr_params["det_limit_type"])
        # det_limit_type_combo = ttk.Combobox(
        #     rapidocr_frame, textvariable=self.ocr_det_limit_type_var,
        #     values=["min", "max"], state="readonly", width=6)
        # det_limit_type_combo.grid(row=1, column=1, padx=2, pady=3, sticky="w")

        # def _on_det_limit_type_change(*_args):
        #     val = self.ocr_det_limit_type_var.get()
        #     self.ocr_rapidocr_params["det_limit_type"] = val
        #     self.ocr_engine.configure(rapidocr_params={"det_limit_type": val})
        #     self._save_ocr_config_key("det_limit_type", val)
        #     self.log(f"✅ 检测缩放模式已更新为：{val}")
        # self.ocr_det_limit_type_var.trace_add("write", _on_det_limit_type_change)

        # self.ocr_use_cls_var = tk.BooleanVar(
        #     value=self.ocr_rapidocr_params["use_cls"])

        # def _on_use_cls_change():
        #     val = self.ocr_use_cls_var.get()
        #     self.ocr_rapidocr_params["use_cls"] = val
        #     self.ocr_engine.configure(rapidocr_params={"use_cls": val})
        #     self._save_ocr_config_key("use_cls", "1" if val else "0")
        #     self.log(f"✅ 方向分类(use_cls)已{'开启' if val else '关闭'}")
        # ttk.Checkbutton(rapidocr_frame, text="方向分类(use_cls)",
        #                 variable=self.ocr_use_cls_var, command=_on_use_cls_change
        #                 ).grid(row=1, column=2, padx=(15, 2), pady=3, sticky="w")

        ocr_pre_frame = ttk.LabelFrame(ocr_frame, text="图像预处理", padding=self._px(10))
        ocr_pre_frame.pack(fill=tk.X, padx=10, pady=2)

        self.ocr_gray_var = tk.BooleanVar(value=self.ocr_gray)
        def _on_gray_change():
            enabled = self.ocr_gray_var.get()
            self.ocr_engine.configure(preprocess={"grayscale": enabled})
            self._save_ocr_config_key("ocr_grayscale", str(enabled))
            self.log(f"✅ 灰度化已{'开启' if enabled else '关闭'}")
        ttk.Checkbutton(ocr_pre_frame, text="灰度化", variable=self.ocr_gray_var,
                        command=_on_gray_change
                        ).grid(row=0, column=0, padx=5, pady=3, sticky="w")

        self.ocr_thresh_var = tk.BooleanVar(value=self.ocr_thresh)
        def _on_thresh_change():
            enabled = self.ocr_thresh_var.get()
            self.ocr_engine.configure(preprocess={"threshold_enabled": enabled})
            self._save_ocr_config_key("ocr_threshold", str(enabled))
            self.log(f"✅ 二值化已{'开启' if enabled else '关闭'}")
        ttk.Checkbutton(ocr_pre_frame, text="二值化", variable=self.ocr_thresh_var,
                        command=_on_thresh_change
                        ).grid(row=0, column=1, padx=5, pady=3, sticky="w")

        self.ocr_test_btn = ttk.Button(ocr_pre_frame, text="OCR 测试",
                                       command=self._ocr_test)
        self.ocr_test_btn.grid(row=0, column=2, padx=(20, 2), pady=3, sticky="w")

        self.ocr_load_btn = ttk.Button(ocr_pre_frame, text="加载OCR模型",
                                       command=self._load_ocr_model)
        self.ocr_load_btn.grid(row=0, column=3, padx=2, pady=3, sticky="w")

        self.ocr_unload_btn = ttk.Button(ocr_pre_frame, text="卸载OCR模型",
                                         command=self._unload_ocr_model)
        self.ocr_unload_btn.grid(row=0, column=4, padx=2, pady=3, sticky="w")

        _refresh_ocr_tasks()

        adb_frame = ttk.Frame(main_notebook.content)
        main_notebook.add(adb_frame, text="ADB配置")

        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        if "ADBConfig" not in main_config:
            main_config["ADBConfig"] = {}

        adb_enabled = main_config["ADBConfig"].get("adb_enabled", "1")
        adb_usage_mode = main_config["ADBConfig"].get("adb_usage_mode", "1")
        adb_position = main_config["ADBConfig"].get("adb_position", "")

        enabled_map = {"是": "1", "否": "0"}
        mode_map = {"内置": "1", "自定义": "2", "系统环境变量": "3", "Alas附带": "4"}
        #enabled_rev_map = {v: k for k, v in enabled_map.items()}
        #mode_rev_map = {v: k for k, v in mode_map.items()}

        style = ttk.Style()
        style.configure("Gray.TEntry", foreground="#888888")
        style.configure("Normal.TEntry", foreground="#000000")
        style.configure("Gray.TLabel", foreground="#888888")
        style.configure("Normal.TLabel", foreground="#000000")

        adb_basic_frame = ttk.LabelFrame(adb_frame, text="ADB基本设置", padding=self._px(5))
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
        ttk.Button(adb_basic_frame, text="ADB截图工具", command=self._open_adb_screenshot).grid(
            row=0, column=4, padx=15, pady=3, sticky="w")

        adb_path_frame = ttk.LabelFrame(adb_frame, text="自定义ADB路径", padding=self._px(5))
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
                self.log(f"ADB验证成功：{msg}")
            else:
                self.log(f"ADB验证失败：{msg}")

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

        adb_cmd_frame = ttk.LabelFrame(adb_frame, text="ADB命令执行", padding=self._px(8))
        adb_cmd_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(adb_cmd_frame, text="命令：").grid(
            row=0, column=0, padx=5, pady=3, sticky="w"
        )
        self.adb_cmd_var = tk.StringVar(value="")
        adb_cmd_entry = ttk.Entry(
            adb_cmd_frame, textvariable=self.adb_cmd_var, width=45
        )
        adb_cmd_entry.grid(row=0, column=1, padx=2, pady=3, sticky="w")

        def execute_adb_cmd():
            self._run_adb_command()
        ttk.Button(
            adb_cmd_frame, text="执行命令", command=execute_adb_cmd, width=10
        ).grid(row=0, column=2, padx=5, pady=8, sticky="w")

        adb_cmd_entry.bind("<Return>", lambda event: self._run_adb_command())

        cmd_tip_label = ttk.Label(
            adb_cmd_frame,
            text="输入完整ADB命令（需带'adb '前缀，如'adb devices'、'adb shell getprop'）",
            foreground="#666666"
        )
        cmd_tip_label.grid(row=1, column=0, columnspan=3, padx=10, pady=5, sticky="w")

        def update_adb_config(*args):
            old_config = configparser.ConfigParser()
            old_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            if "ADBConfig" not in old_config:
                old_config["ADBConfig"] = {}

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
                main_config = configparser.ConfigParser()
                main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
                if "ADBConfig" not in main_config:
                    main_config["ADBConfig"] = {}

                main_config["ADBConfig"]["adb_enabled"] = new_enabled
                main_config["ADBConfig"]["adb_usage_mode"] = new_mode
                main_config["ADBConfig"]["adb_position"] = new_position

                with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                    main_config.write(f)

                changed_detail = "；".join(changed_items)
                self.log(f"ADB配置更新：{changed_detail}")

            except Exception as e:
                self.log(f"ADB配置更新失败：{str(e)}")

        adb_enabled_var.trace_add("write", update_adb_config)
        adb_mode_var.trace_add("write", update_adb_config)
        adb_position_var.trace_add("write", update_adb_config)

        other_frame = ttk.Frame(main_notebook.content)
        main_notebook.add(other_frame, text="其他")

        theme_frame = ttk.LabelFrame(other_frame, text="主题配置", padding=self._px(5))
        theme_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(theme_frame, text="选择主题：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
        self.theme_var = tk.StringVar()
        theme_display_names = get_theme_names()
        self.theme_combobox = ttk.Combobox(
            theme_frame,
            textvariable=self.theme_var,
            values=theme_display_names,
            state="readonly",
            width=25
        )
        self.theme_combobox.grid(row=0, column=1, padx=5, pady=3, sticky="w")
        self.theme_combobox.bind("<FocusOut>", lambda e: self.theme_combobox.selection_clear())

        saved_theme_id = load_theme_config(MAIN_CONFIG_PATH)
        if saved_theme_id:
            self.theme_var.set(get_theme_name(saved_theme_id))
        else:
            self.theme_var.set(get_theme_name("light"))

        def apply_selected_theme():
            selected_display = self.theme_var.get()
            selected_id = get_theme_id_by_name(selected_display)
            if selected_id:
                apply_theme(self.root, selected_id)
                save_theme_config(selected_id, MAIN_CONFIG_PATH)
                apply_theme_to_log(self.log_text, selected_id)
                apply_theme_to_log_scrollbar(self.log_scrollbar, selected_id)
                self.log(f"✅ 主题已切换为：{selected_display}")
                self.root.after_idle(self._prepare_tab_page_layout)
            else:
                self.log(f"⚠️ 主题切换失败：{selected_display}")

        ttk.Button(theme_frame, text="应用主题", command=apply_selected_theme).grid(row=0, column=2, padx=5, pady=3, sticky="w")
        ttk.Label(theme_frame, text="（切换后自动保存，重启后生效）", foreground="#666666").grid(row=0, column=3, padx=5, pady=3, sticky="w")

        empty_frame = ttk.LabelFrame(other_frame, text="Alas配置", padding=self._px(5))
        empty_frame.pack(fill=tk.X, padx=10, pady=2)

        if "GENERAL" not in main_config:
            main_config["GENERAL"] = {}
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
        ttk.Button(empty_frame, text="同步配置", command=self._open_sync_file).grid(row=0, column=3, padx=5, pady=3, sticky="w")

        def update_alas_config(*args):
            new_alas_path = where_alas_var.get()
            if new_alas_path != where_alas:
                try:
                    main_config = configparser.ConfigParser()
                    main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
                    if "GENERAL" not in main_config:
                        main_config["GENERAL"] = {}
                    main_config["GENERAL"]["where_alas"] = new_alas_path
                    with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                        main_config.write(f)
                    self.log(f"Alas路径更新：{where_alas if where_alas else '空'} → {new_alas_path if new_alas_path else '空'}")
                except Exception as e:
                    self.log(f"Alas路径更新失败：{str(e)}")

        where_alas_var.trace_add("write", update_alas_config)

        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")

        config_frame = ttk.LabelFrame(other_frame, text="点击配置", padding=self._px(10))
        config_frame.pack(fill=tk.X, padx=10, pady=2)

        ttk.Label(config_frame, text="点击模式：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
        self.click_mode_var = tk.StringVar()
        self.click_mode_combobox = ttk.Combobox(
            config_frame,
            textvariable=self.click_mode_var,
            values=["SendMessage消息点击", "PyAutoGUI硬件点击"],
            state="readonly",
            width=35
        )
        self.click_mode_combobox.grid(row=0, column=1, padx=5, pady=3, sticky=tk.W)
        self.click_mode_combobox.bind("<<ComboboxSelected>>", self._on_click_mode_change)
        self.click_mode_combobox.bind("<FocusOut>", lambda e: self.click_mode_combobox.selection_clear())

        ttk.Label(config_frame, text="截图模式：").grid(row=1, column=0, padx=5, pady=2, sticky="w")
        self.screenshot_mode_var = tk.StringVar(value=main_config["GENERAL"]["screenshot_mode"])
        screenshot_mode_combo = ttk.Combobox(config_frame, textvariable=self.screenshot_mode_var,
            values=["Win32GUI", "PrintWindow", "Win32Memory", "ADB"], state="readonly", width=35)
        screenshot_mode_combo.grid(row=1, column=1, padx=5, pady=3, sticky="w")
        screenshot_mode_combo.bind("<<ComboboxSelected>>", self.on_screenshot_mode_change)
        screenshot_mode_combo.bind("<FocusOut>", lambda e: screenshot_mode_combo.selection_clear())

        ttk.Label(config_frame, text="ADB设备Serial：").grid(row=2, column=0, padx=5, pady=3, sticky="w")
        self.adb_device_serial_var = tk.StringVar(value=main_config["ADBConfig"]["adb_device_serial"])
        adb_device_serial_entry = ttk.Entry(config_frame, textvariable=self.adb_device_serial_var, width=38)
        adb_device_serial_entry.grid(row=2, column=1, padx=5, pady=3, sticky="w")
        adb_device_serial_entry.bind("<FocusOut>", self.on_adb_device_serial_change)

        def comfort_confirm():
            self.log("✅ 设备Serial已更新")

        comfort_btn = ttk.Button(config_frame, text="确认", command=comfort_confirm)
        comfort_btn.grid(row=2, column=2, padx=(0, 5), pady=3, sticky="w")

        control_frame = ttk.Frame(self.root)
        control_frame.pack(fill=tk.X, padx=10, pady=5)

        self.start_btn = ttk.Button(control_frame, text="启动", command=self._start)
        self.start_btn.pack(side=tk.LEFT, padx=5)
        self.stop_btn = ttk.Button(control_frame, text="停止", command=self._stop, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=5)
        ttk.Button(control_frame, text="编辑总配置", command=self._edit_main_config).pack(side=tk.LEFT, padx=5)
        self.scroll_btn = ttk.Button(control_frame, text="日志自动滚动：开", command=self._toggle_auto_scroll)
        self.scroll_btn.pack(side=tk.RIGHT, padx=5)

        ttk.Button(control_frame, text="清除日志", command=self._clear_log).pack(side=tk.RIGHT, padx=5)

        log_frame = ttk.LabelFrame(self.root, text="运行日志", padding=self._px(10))
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        log_bg, log_fg = get_log_colors()
        log_text_frame = ttk.Frame(log_frame)
        log_text_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(log_text_frame, wrap=tk.WORD, state=tk.DISABLED,
                                bg=log_bg, fg=log_fg, height=10)
        self.log_scrollbar = tk.Scrollbar(log_text_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=self.log_scrollbar.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        apply_theme_to_log(self.log_text)
        apply_theme_to_log_scrollbar(self.log_scrollbar)

        self.root.after(200, lambda: apply_theme(
            self.root,
            get_theme_id_by_name(self.theme_var.get()) if self.theme_var.get() else "light"
        ))
        apply_theme(
            self.root,
            get_theme_id_by_name(self.theme_var.get()) if self.theme_var.get() else "light"
        )
        self.root.after(150, lambda: apply_theme(
            self.root,
            get_theme_id_by_name(self.theme_var.get()) if self.theme_var.get() else "light"
        ))

        # 等布局与主题字体应用完成后再对齐各页内容高度并贴合标签页高度
        self.root.after_idle(self._prepare_tab_page_layout)
        self.root.after(300, self._prepare_tab_page_layout)

    def _open_screenxy(self):
        try:
            if os.path.exists(self.SCREENXY_PATH):
                if sys.platform == "win32":
                    python_exe = sys.executable
                    exe_name = os.path.basename(python_exe).lower()
                    if not exe_name.startswith("pythonw"):
                        python_exe = os.path.join(os.path.dirname(python_exe),
                                                  exe_name.replace("python", "pythonw", 1))
                    subprocess.Popen([python_exe, self.SCREENXY_PATH])
                # [跨平台预留] 如需支持 macOS / Linux，取消以下注释：
                # elif sys.platform == "darwin":
                #     subprocess.run(["open", self.SCREENXY_PATH])
                # else:
                #     subprocess.run(["xdg-open", self.SCREENXY_PATH])
                self.log(f"✅ 已打开坐标拾取工具：{self.SCREENXY_PATH}")
            else:
                self.log(f"❌ 未找到坐标拾取工具：{self.SCREENXY_PATH}")
                messagebox.showerror("错误", f"未找到脚本文件：{self.SCREENXY_PATH}")
        except Exception as e:
            self.log(f"❌ 打开坐标拾取工具失败：{str(e)}")
            messagebox.showerror("错误", f"打开脚本失败：{str(e)}")

    def _open_sync_file(self):
        try:
            if not os.path.exists(self.SYNC_FILE_PATH):
                self.log(f"❌ 未找到配置同步工具：{self.SYNC_FILE_PATH}")
                messagebox.showerror("错误", f"未找到脚本文件：{self.SYNC_FILE_PATH}")
                return

            main_config = configparser.ConfigParser()
            main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            where_alas = main_config["GENERAL"].get("where_alas", "").strip()
            if not where_alas or not os.path.exists(where_alas):
                self.log("❌ 未配置有效的Alas路径，无法确定同步目标目录")
                messagebox.showerror("错误", "请先在「Alas配置」中配置有效的Alas路径，\n同步工具将打开Alas同目录下的 config 文件夹。")
                return

            alas_dir = os.path.dirname(where_alas)
            target_config_dir = os.path.join(alas_dir, "config")
            if not os.path.isdir(target_config_dir):
                self.log(f"❌ 目标配置目录不存在：{target_config_dir}")
                messagebox.showerror("错误", f"目标配置目录不存在：\n{target_config_dir}")
                return

            python_exe = sys.executable
            if sys.platform == "win32":
                exe_name = os.path.basename(python_exe).lower()
                if exe_name.startswith("pythonw"):
                    python_exe = os.path.join(os.path.dirname(python_exe),
                                              exe_name.replace("pythonw", "python", 1))
            subprocess.Popen(
                [python_exe, self.SYNC_FILE_PATH, target_config_dir],
                creationflags=subprocess.CREATE_NEW_CONSOLE if sys.platform == "win32" else 0
            )
            self.log(f"✅ 已打开配置同步工具，目标目录：{target_config_dir}")
        except Exception as e:
            self.log(f"❌ 打开配置同步工具失败：{str(e)}")
            messagebox.showerror("错误", f"打开脚本失败：{str(e)}")

    def _open_adb_screenshot(self):
        try:
            if os.path.exists(self.adb_screenshot_path):
                if sys.platform == "win32":
                    python_exe = sys.executable
                    exe_name = os.path.basename(python_exe).lower()
                    if not exe_name.startswith("pythonw"):
                        python_exe = os.path.join(os.path.dirname(python_exe),
                                                  exe_name.replace("python", "pythonw", 1))
                    subprocess.Popen([python_exe, self.adb_screenshot_path])
                # [跨平台预留] 如需支持 macOS / Linux，取消以下注释：
                # elif sys.platform == "darwin":
                #     subprocess.run(["open", self.adb_screenshot_path])
                # else:
                #     subprocess.run(["xdg-open", self.adb_screenshot_path])
                self.log(f"✅ 已打开ADB截图工具：{self.adb_screenshot_path}")
            else:
                self.log(f"❌ 未找到ADB截图工具：{self.adb_screenshot_path}")
                messagebox.showerror("错误", f"未找到脚本文件：{self.adb_screenshot_path}")
        except Exception as e:
            self.log(f"❌ 打开ADB截图工具失败：{str(e)}")
            messagebox.showerror("错误", f"打开脚本失败：{str(e)}")

    def _load_match_step_from_config(self):
        config = configparser.ConfigParser()
        if os.path.exists(MAIN_CONFIG_PATH):
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        if "TemplateMatchConfig" not in config:
            config["TemplateMatchConfig"] = {}
        try:
            step = float(config["TemplateMatchConfig"].get("template_match_step", "0.01"))
            step = max(0.001, min(0.2, step))
            self.match_step_var.set(f"{step:.3f}")
        except (ValueError, TypeError):
            self.match_step_var.set("0.01")

    def _save_match_step_to_config(self):
        try:
            input_step = self.match_step_var.get().strip()
            step_val = float(input_step)
            if not (0.001 <= step_val <= 0.2):
                self.log(f"⚠️ 步长值{step_val}超出范围（0.001~0.2）")
                self._load_match_step_from_config()
                return
            config = configparser.ConfigParser()
            if os.path.exists(MAIN_CONFIG_PATH):
                config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            if "TemplateMatchConfig" not in config:
                config["TemplateMatchConfig"] = {}
            config["TemplateMatchConfig"]["template_match_step"] = f"{step_val:.3f}"
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
            self.log(f"✅ 匹配步长已保存为：{step_val:.3f}")
        except ValueError:
            self.log(f"❌ 请输入有效的数字（如0.01）！")
            self._load_match_step_from_config()

    def _save_ocr_config_key(self, key, value):
        try:
            config = configparser.ConfigParser()
            if os.path.exists(MAIN_CONFIG_PATH):
                config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            if "OCRConfig" not in config:
                config["OCRConfig"] = {}
            config["OCRConfig"][key] = value
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
        except Exception as e:
            self.log(f"⚠️ 保存 OCR 配置失败：{e}")

    def _save_template_match_config_key(self, key, value):
        try:
            config = configparser.ConfigParser()
            if os.path.exists(MAIN_CONFIG_PATH):
                config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            if "TemplateMatchConfig" not in config:
                config["TemplateMatchConfig"] = {}
            config["TemplateMatchConfig"][key] = value
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
        except Exception as e:
            self.log(f"⚠️ 保存模板匹配配置失败：{e}")

    def _save_task_mode_to_config(self, mode):
        try:
            config = configparser.ConfigParser()
            if os.path.exists(MAIN_CONFIG_PATH):
                config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            config["GENERAL"]["task_mode"] = mode
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
        except Exception as e:
            self.log(f"⚠️ 保存任务模式配置失败：{e}")

    def _load_window_combobox(self):
        self.window_list = get_all_visible_windows_simple()
        display_list = [win["display"] for win in self.window_list]
        self.window_combobox["values"] = display_list

        actual_count = len(self.window_combobox["values"])
        if actual_count > 0:
            self.window_combobox.current(0)
        else:
            self.window_combobox.set("")

        if display_list:
            config = configparser.ConfigParser()
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
            target_hwnd = config["GENERAL"]["target_window_hwnd"]
            target_title = config["GENERAL"]["target_window_title"]
            target_program = config["GENERAL"]["target_program_name"]

            matched_idx = -1

            if target_hwnd and target_hwnd.isdigit():
                hwnd = int(target_hwnd)
                for idx, win in enumerate(self.window_list):
                    if win["hwnd"] == hwnd:
                        matched_idx = idx
                        break

            if matched_idx == -1 and target_title:
                for idx, win in enumerate(self.window_list):
                    if target_title in win["title"]:
                        matched_idx = idx
                        break

            if matched_idx == -1 and target_program:
                for idx, win in enumerate(self.window_list):
                    if target_program in win["process_name"]:
                        matched_idx = idx
                        break

            if matched_idx != -1:
                self.window_combobox.current(matched_idx)
                self._update_window_info(matched_idx)
                self.log(f"✅ 已刷新窗口列表并匹配到默认窗口：{self.window_list[matched_idx]['display']}")
            else:
                self.window_combobox.current(0)
                self._update_window_info(0)
                self.log(f"ℹ️ 已刷新窗口列表（共 {len(self.window_list)} 个可见窗口），未找到默认窗口，选中第一个窗口")
        else:
            self.log("ℹ️ 已刷新窗口列表，未发现可见窗口")

    def _update_window_info(self, idx):
        win = self.window_list[idx]
        info_text = f"标题：{win['title']} | 进程：{win['process_name']} | 句柄：{win['hwnd']}"
        self.window_info_var.set(info_text)

    def _load_default_window_from_config(self):
        config = configparser.ConfigParser()
        config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        target_hwnd = config["GENERAL"]["target_window_hwnd"]

        if target_hwnd and target_hwnd.isdigit():
            hwnd = int(target_hwnd)
            for idx, win in enumerate(self.window_list):
                if win["hwnd"] == hwnd:
                    self.window_combobox.current(idx)
                    self._update_window_info(idx)
                    self.log(f"✅ 已加载配置中的默认窗口：{win['display']}")
                    return

        target_title = config["GENERAL"]["target_window_title"]
        target_program = config["GENERAL"]["target_program_name"]
        if target_title or target_program:
            for idx, win in enumerate(self.window_list):
                if (target_title and target_title in win["title"]) or (target_program and target_program in win["process_name"]):
                    self.window_combobox.current(idx)
                    self._update_window_info(idx)
                    self.log(f"✅ 模糊匹配到默认窗口：{win['display']}")
                    return

        self.log("ℹ️ 未找到配置中的默认窗口，使用第一个窗口")

    def _edit_window_match_config(self):
        config = configparser.ConfigParser()
        config.read(MAIN_CONFIG_PATH, encoding="utf-8")

        top = tk.Toplevel(self.root)
        top.title("模糊匹配配置")
        top.geometry(self._scale_geometry("300x270"))
        top.transient(self.root)
        top.grab_set()

        ttk.Label(top, text="进程名关键词（模糊匹配）：").grid(row=0, column=0, padx=10, pady=10, sticky=tk.W)
        prog_var = tk.StringVar(value=config["GENERAL"]["target_program_name"])
        prog_entry = ttk.Entry(top, textvariable=prog_var, width=30)
        prog_entry.grid(row=1, column=0, padx=10, pady=10)

        ttk.Label(top, text="窗口标题关键词（模糊匹配）：").grid(row=2, column=0, padx=10, pady=10, sticky=tk.W)
        title_var = tk.StringVar(value=config["GENERAL"]["target_window_title"])
        title_entry = ttk.Entry(top, textvariable=title_var, width=30)
        title_entry.grid(row=3, column=0, padx=10, pady=10)

        def save():
            config["GENERAL"]["target_program_name"] = prog_var.get().strip()
            config["GENERAL"]["target_window_title"] = title_var.get().strip()
            config["GENERAL"]["target_window_hwnd"] = ""
            with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
                config.write(f)
            self.log(f"✅ 保存模糊匹配配置：进程名={prog_var.get()}, 标题={title_var.get()}")
            top.destroy()

        ttk.Button(top, text="保存", command=save).grid(row=4, column=0, padx=10, pady=10)

        # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
        apply_theme_to_window(top)

    def _toggle_auto_scroll(self):
        self.auto_scroll = not self.auto_scroll
        if self.auto_scroll:
            self.scroll_btn.config(text="日志自动滚动：开")
            self.log("📝 日志自动滚动已开启")
            self.log_text.see(tk.END)
        else:
            self.scroll_btn.config(text="日志自动滚动：关")
            self.log("📝 日志自动滚动已关闭")

    def _toggle_schedule_widgets(self):
        state = tk.NORMAL if self.enable_schedule_var.get() else tk.DISABLED
        self.schedule_time_entry.config(state=state)
        # 运行模式只允许从下拉列表中选择，始终保持 readonly（禁止手动输入）
        self.schedule_mode_combobox.config(state="readonly")

    def _load_schedule_config(self):
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")

        try:
            self.enable_schedule_var.set(main_config["GENERAL"].getboolean("enable_schedule"))
        except (ValueError, KeyError):
            self.enable_schedule_var.set(False)
        self.schedule_time_var.set(main_config["GENERAL"].get("next_start_time", "00:00:00"))

        mode = main_config["GENERAL"]["schedule_mode"]
        self.schedule_mode_var.set("仅一次" if mode == "once" else "始终")

        click_mode = main_config["GENERAL"]["click_mode"]

        if click_mode == "pyautogui":
            self.click_mode_combobox.current(1)
        else:
            self.click_mode_combobox.current(0)

        self._toggle_schedule_widgets()

    def _save_schedule_config(self):
        time_str = self.schedule_time_var.get().strip()
        try:
            datetime.datetime.strptime(time_str, "%H:%M:%S")
        except ValueError:
            messagebox.showerror("错误", "定时时间格式错误！请输入 HH:MM:SS 格式")
            return

        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")

        main_config["GENERAL"]["enable_schedule"] = str(self.enable_schedule_var.get())
        main_config["GENERAL"]["next_start_time"] = time_str
        mode_text = self.schedule_mode_var.get()
        main_config["GENERAL"]["schedule_mode"] = "once" if mode_text == "仅一次" else "always"

        with open(MAIN_CONFIG_PATH, "w", encoding="utf-8") as f:
            main_config.write(f)

        self.log("✅ 定时配置已保存！")

    def _load_task_groups(self):
        tasks = [f[:-5] for f in os.listdir(TASKS_DIR) if f.endswith(".json")]
        if not tasks:
            init_task_config("default")
            tasks = ["default"]

        self.task_combobox["values"] = tasks
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        current = main_config["TemplateMatchConfig"]["current_task_group"]
        self.task_var.set(current if current in tasks else tasks[0])

    def _new_task_group(self):
        new_win = tk.Toplevel(self.root)
        new_win.title("新建任务组")

        win_w = self._px(350)
        win_h = self._px(180)
        new_win.geometry(f"{win_w}x{win_h}")
        new_win.minsize(self._px(300), self._px(150))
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
            self._load_task_groups()
            self.task_var.set(name)
            self.log(f"✅ 新建任务组：{name}")

            new_win.destroy()

        save_btn = ttk.Button(new_win, text="保存", command=save_group)
        save_btn.grid(row=2, column=0,
                    padx=20, pady=15,
                    sticky="ew")

        # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
        apply_theme_to_window(new_win)

        new_win.grab_set()

    def _edit_main_config(self):
        self._open_file(MAIN_CONFIG_PATH)

    def _edit_task_config(self):
        task_name = self.task_var.get()
        self._open_file(os.path.join(TASKS_DIR, f"{task_name}.json"))

    def _edit_ocr_task(self):
        task_name = self.ocr_task_var.get()
        if not task_name:
            messagebox.showwarning("提示", "请先选择一个 OCR 任务组")
            return
        self._open_file(os.path.join(self.ocr_task_dir, f"{task_name}.json"))

    def _new_ocr_task(self):
        new_win = tk.Toplevel(self.root)
        new_win.title("新建OCR任务组")

        win_w = self._px(350)
        win_h = self._px(180)
        new_win.geometry(f"{win_w}x{win_h}")
        new_win.minsize(self._px(300), self._px(150))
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
            import json
            name = name_var.get().strip()
            if not name:
                messagebox.showwarning("提示", "OCR任务组名称不能为空！")
                return

            config_path = os.path.join(self.ocr_task_dir, f"{name}.json")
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
                        "scale": 1.0
                    }
                },
                "TASK1": {
                    "desc": "",
                    "targets": []
                }
            }
            with open(config_path, "w", encoding="utf-8") as f:
                json.dump(default_task, f, ensure_ascii=False, indent=2)

            tasks = self.ocr_engine.list_ocr_tasks(self.ocr_task_dir)
            self.ocr_task_combo["values"] = tasks
            self.ocr_task_var.set(name)
            self.log(f"✅ 新建OCR任务组：{name}")

            new_win.destroy()

        save_btn = ttk.Button(new_win, text="保存", command=save_ocr_group)
        save_btn.grid(row=2, column=0,
                    padx=20, pady=15,
                    sticky="ew")

        # 应用当前主题，避免深色模式下标题栏/原生按钮保持浅色
        apply_theme_to_window(new_win)

        new_win.grab_set()

    def _refresh_ocr_device_list(self, force_refresh=False):
        """检测 GPU 并更新加速设备下拉框

        下拉框显示 gpu.json 中的 "name" 字段（便于用户识别），
        内部仍使用 "device" 字段（如 dml:0）进行配置。

        :param force_refresh: 是否强制实时检测（忽略 gpu.json 缓存）
        """
        try:
            from gpu_accelerator import GPUAccelerator
            devices = GPUAccelerator.detect_accel_devices(force_refresh=force_refresh)
        except Exception:
            devices = [{"index": -1, "name": "CPU", "device": "cpu", "backend": "cpu"}]

        self._device_name_map = {}  # {display_name: device_key}
        display_names = []
        for d in devices:
            clean_name = d["name"].replace("\u0000", "")
            self._device_name_map[clean_name] = d["device"]
            display_names.append(clean_name)

        self.ocr_device_combo.config(values=display_names)

        current_val = self.ocr_device_var.get()
        match_display = None
        for name, key in self._device_name_map.items():
            if name == current_val or key == current_val:
                match_display = name
                break

        # 仅在值确实需要变化时才设置，避免触发不必要的 _on_ocr_device_change 回调
        if match_display is not None:
            if match_display != current_val:
                self.ocr_device_var.set(match_display)
        elif display_names:
            self.ocr_device_var.set(display_names[0])

    def _detect_gpu(self):
        """按需检测 GPU 硬件加速状态"""
        self.log("正在检测 GPU ...")
        self.root.update_idletasks()
        try:
            gpu_info = self.ocr_engine.gpu_summary(force_refresh=True)
            for line in gpu_info.split("\n"):
                self.log(f"\U0001f5a5\ufe0f {line}")
        except Exception as e:
            self.log(f"\u26a0\ufe0f GPU 检测异常：{e}")
        self._refresh_ocr_device_list(force_refresh=True)

    def _ocr_test(self):
        target_win = get_target_window_from_config()
        if not target_win:
            messagebox.showwarning("提示", "请先在主界面选择一个有效的目标窗口")
            return

        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        screenshot_mode = main_config["GENERAL"].get("screenshot_mode", "Win32GUI")
        adb_device_serial = main_config["ADBConfig"].get("adb_device_serial", "") if "ADBConfig" in main_config else ""

        ocr_cfg = self.ocr_engine.get_config()
        device = ocr_cfg["device"]
        language = ",".join(ocr_cfg["language"]) if isinstance(ocr_cfg["language"], list) else ocr_cfg["language"]

        self.ocr_test_btn.config(state=tk.DISABLED)

        self._ocr_test_instance = OCRTest(
            hwnd=target_win._hWnd,
            device=device,
            language=language,
            confidence_threshold=ocr_cfg["confidence_threshold"],
            screenshot_mode=screenshot_mode,
            adb_device_serial=adb_device_serial,
            grayscale=self.ocr_gray_var.get(),
            threshold_enabled=self.ocr_thresh_var.get(),
            rapidocr_params=ocr_cfg.get("rapidocr"),
            on_progress=lambda msg: self.root.after(0, lambda m=msg: self.log(m)),
            on_complete=lambda result: self.root.after(
                0, lambda r=result: self._on_ocr_test_complete(r)
            ),
        )
        self._ocr_test_instance.start()

    def _load_ocr_model(self):
        """手动加载 OCR 模型（后台线程加载，避免阻塞界面）"""
        if self.ocr_engine.is_ready():
            self.log("ℹ️ OCR 模型已加载")
            return
        if self._ocr_model_loading:
            self.log("⏳ OCR 模型正在加载中，请稍候...")
            return

        self._ocr_model_loading = True
        self.ocr_load_btn.config(state=tk.DISABLED)
        self.log("⏳ 正在加载 OCR 模型（首次较慢），请稍候...")

        def _load():
            error = None
            try:
                self.ocr_engine.ensure_ready()
            except Exception as e:
                error = e

            def _done():
                self._ocr_model_loading = False
                try:
                    self.ocr_load_btn.config(state=tk.NORMAL)
                except Exception:
                    pass
                if error is None:
                    self.log("✅ OCR 模型已加载")
                else:
                    self.log(f"⚠️ OCR 模型加载失败：{error}")

            self.call_in_main(_done)

        threading.Thread(target=_load, name="ocr-model-load-btn", daemon=True).start()

    def _unload_ocr_model(self):
        """卸载 OCR 模型（若正在 OCR 测试则先取消测试）"""
        if self._ocr_test_instance is not None:
            self._ocr_test_instance.cancel()
            self.log("⏹ OCR 测试停止请求已发出...")

        had_model = has_loaded_reader()
        try:
            cleanup_ocr_reader()
        except Exception as e:
            self.log(f"⚠️ 卸载 OCR 模型失败：{e}")
            return

        if had_model:
            self.log("🗑️ OCR 模型已卸载，下次识别时会重新加载")
        else:
            self.log("ℹ️ 当前没有已加载的 OCR 模型")

    def _on_ocr_test_complete(self, result):
        """OCR 测试完成回调（主线程）"""
        self.ocr_test_btn.config(state=tk.NORMAL)
        self._ocr_test_instance = None

        if result["status"] == "cancelled":
            self.log("OCR 测试已取消")
            return

        if result["status"] == "error":
            self.log("OCR 测试出错")
            return

        for r in result["texts"]:
            self.log(
                f"    [{r['confidence']}%] {r['text']}  "
                f"@({r['bbox'][0]},{r['bbox'][1]})"
            )

        if not result["texts"]:
            self.log("  未识别到任何文字")

        timing = result.get("timing") or {}
        if timing:
            self.log(
                f"  ⏱ 耗时分解: 截图={timing['capture_ms']:.1f}ms | "
                f"预处理={timing['preprocess_ms']:.1f}ms | 模型加载={timing['load_ms']:.1f}ms | "
                f"推理={timing['infer_ms']:.1f}ms | 结果整理={timing['parse_ms']:.1f}ms | "
                f"总计={result['duration_ms']}ms"
            )
            if timing.get("rapidocr_elapse"):
                self.log(f"  ⏱ RapidOCR 内部耗时: {timing['rapidocr_elapse']}")

        self.log(f"✅ OCR 测试结束  |  共识别到 {result['text_count']} 条文字  |  耗时: {result['duration_ms']} ms")

    def _start_match_test(self):
        """启动模板匹配基准测试"""
        target_win = get_target_window_from_config()
        if not target_win:
            messagebox.showwarning("提示", "请先在主界面选择一个有效的目标窗口")
            return

        hwnd = target_win._hWnd
        config = configparser.ConfigParser()
        config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        screenshot_mode = config["GENERAL"]["screenshot_mode"]
        adb_device_serial = config["ADBConfig"]["adb_device_serial"]

        try:
            match_step = float(self.match_step_var.get().strip())
            match_step = max(0.001, min(0.5, match_step))
        except ValueError:
            match_step = 0.05

        self.match_test_btn.config(state=tk.DISABLED)
        self.match_stop_btn.config(state=tk.NORMAL)

        self._img_match_test_instance = ImgMatchTest(
            hwnd=hwnd,
            screenshot_mode=screenshot_mode,
            adb_device_serial=adb_device_serial,
            match_step=match_step,
            threshold=self.match_threshold_var.get(),
            on_progress=lambda msg: self.root.after(0, lambda m=msg: self.log(m)),
            on_complete=lambda result: self.root.after(
                0, lambda r=result: self._on_match_test_complete(r)
            ),
        )
        self._img_match_test_instance.start()

    def _stop_match_test(self):
        """停止模板匹配基准测试"""
        if self._img_match_test_instance is not None:
            self._img_match_test_instance.cancel()
            self.log("⏹ 模板匹配测试停止请求已发出...")

    def _on_match_test_complete(self, result):
        """模板匹配测试完成回调（主线程）"""
        self.match_test_btn.config(state=tk.NORMAL)
        self.match_stop_btn.config(state=tk.DISABLED)
        self._img_match_test_instance = None

        if result["status"] == "cancelled":
            self.log("模板匹配测试已取消")
            return

        if result["status"] == "error":
            self.log("模板匹配测试出错")
            return

        self.log(f"  参考图: {result['ref_path']}")
        self.log(f"  截图尺寸: {result['screenshot_size']}")
        self.log(f"  匹配耗时: {result['match_elapsed_ms']} ms")
        self.log(f"  总耗时: {result['duration_ms']} ms")
        self.log(f"  相似度: {result['similarity']:.4f}")
        self.log(f"  匹配结果: {'✅ 匹配成功' if result['is_match'] else '❌ 匹配失败'}")

    def _log_threadsafe(self, msg):
        """线程安全的日志输出"""
        self.call_in_main(lambda: self.log(msg))

    def _open_file(self, path):
        try:
            if sys.platform == "win32":
                os.startfile(path)
            # [跨平台预留] 如需支持 macOS / Linux，取消以下注释：
            # elif sys.platform == "darwin":
            #     subprocess.run(["open", path])
            # else:
            #     subprocess.run(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件：{str(e)}")

    def _wait_workers_stopped(self, join_timeout=5.0):
        """向当前运行令牌发出停止请求并等待工作线程退出；返回是否已全部退出。"""
        for thread in (self.thread, self.ocr_thread):
            token = getattr(thread, "run_token", None) if thread else None
            if token is not None:
                token.request_stop()
        if self._active_token is not None:
            self._active_token.request_stop()
        for thread in (self.thread, self.ocr_thread):
            if thread and thread.is_alive():
                thread.join(timeout=join_timeout)
        return not any(thread and thread.is_alive() for thread in (self.thread, self.ocr_thread))

    def _poll_worker_shutdown(self):
        """停止超时后轮询，线程真正退出后再恢复启动按钮。"""
        if any(thread and thread.is_alive() for thread in (self.thread, self.ocr_thread)):
            self.root.after(100, self._poll_worker_shutdown)
            return
        self.start_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)

    def _write_main_config_atomic(self, config):
        """原子写入主配置，避免工作线程读到写了一半的文件。"""
        tmp_path = MAIN_CONFIG_PATH + ".tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            config.write(f)
        os.replace(tmp_path, MAIN_CONFIG_PATH)

    def _start(self):
        if self.task_mode == "ocr":
            self._start_ocr()
            return

        if any(thread and thread.is_alive() for thread in (self.thread, self.ocr_thread)):
            self.log("⏳ 等待旧线程停止...")
            start_wait = time.time()
            stopped = self._wait_workers_stopped(5.0)
            wait_time = time.time() - start_wait
            if not stopped:
                self.log(f"⚠️ 旧线程仍在收尾（等待{wait_time:.2f}秒），本次未启动，请稍后重试")
                self.start_btn.config(state=tk.NORMAL)
                self.stop_btn.config(state=tk.DISABLED)
                return
            self.log(f"✅ 旧线程已停止（耗时{wait_time:.2f}秒）")

        self.worker_generation += 1
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        main_config["TemplateMatchConfig"]["current_task_group"] = self.task_var.get()
        self._write_main_config_atomic(main_config)

        token = RunToken(self.worker_generation)
        self._active_token = token
        self.thread = threading.Thread(target=worker, args=(self, token), daemon=True)
        self.thread.run_token = token
        self.thread.start()

        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.log("🚀 程序已启动！")

    def _start_ocr(self):
        if any(thread and thread.is_alive() for thread in (self.thread, self.ocr_thread)):
            self.log("⏳ 等待旧OCR线程停止...")
            start_wait = time.time()
            stopped = self._wait_workers_stopped(5.0)
            wait_time = time.time() - start_wait
            if not stopped:
                self.log(f"⚠️ 旧OCR线程仍在收尾（等待{wait_time:.2f}秒），本次未启动，请稍后重试")
                self.start_btn.config(state=tk.NORMAL)
                self.stop_btn.config(state=tk.DISABLED)
                return
            self.log(f"✅ 旧OCR线程已停止（耗时{wait_time:.2f}秒）")

        self.worker_generation += 1
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        main_config["OCRConfig"]["current_ocr_task"] = self.ocr_task_var.get()
        self._write_main_config_atomic(main_config)

        token = RunToken(self.worker_generation)
        self._active_token = token
        self.ocr_thread = threading.Thread(target=worker_ocr, args=(self, token), daemon=True)
        self.ocr_thread.run_token = token
        self.ocr_thread.start()

        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.log("🚀 OCR任务已启动！")

    def _stop_ocr(self):
        self.worker_generation += 1
        stopped = self._wait_workers_stopped(1.0)
        if not stopped:
            self.start_btn.config(state=tk.DISABLED)
            self.root.after(100, self._poll_worker_shutdown)
        self.log("🛑 OCR任务已手动停止")

    def _stop(self, is_manual=True):
        if self._ocr_test_instance is not None:
            self._ocr_test_instance.cancel()
            self._ocr_test_instance = None
        self.worker_generation += 1
        stopped = self._wait_workers_stopped(1.0)
        self.start_btn.config(state=tk.NORMAL if stopped else tk.DISABLED)
        self.stop_btn.config(state=tk.DISABLED)
        self.ocr_test_btn.config(state=tk.NORMAL)
        if not stopped:
            self.root.after(100, self._poll_worker_shutdown)
        if is_manual:
            self.log("🛑 用户手动停止任务")
        else:
            self.log("🛑 任务因条件触发自动停止")

    def _restart_script(self):
        self.log("🔄 正在重启脚本...")

        self._stop(is_manual=False)

        if getattr(sys, 'frozen', False):
            script_path = sys.executable
        else:
            script_path = os.path.abspath(sys.argv[0])

        subprocess.Popen([sys.executable, script_path] if not getattr(sys, 'frozen', False) else [script_path])

        self.root.destroy()
        sys.exit(0)

    def _clear_log(self):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.log("📝 日志已清除！")

    def _show_about_dialog(self):
        colors = get_current_colors()
        about_window = tk.Toplevel(self.root)
        about_window.title("关于")
        about_window.geometry(self._scale_geometry("500x400"))
        about_window.resizable(False, False)
        about_window.configure(bg=colors["window_bg"])

        window_width = self._px(480)
        window_height = self._px(390)
        screen_width = about_window.winfo_screenwidth()
        screen_height = about_window.winfo_screenheight()
        x = (screen_width // 2) - (window_width // 2)
        y = (screen_height // 2) - (window_height // 2)
        about_window.geometry(f"{window_width}x{window_height}+{x}+{y}")

        content_frame = ttk.Frame(about_window, padding=self._px(20))
        content_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(content_frame, text="OCR自动点击工具", font=("微软雅黑", 16, "bold")).pack(pady=10)

        ttk.Label(content_frame, text=f"版本: {self.version}").pack(pady=5)

        description = "OCR自动点击工具 - 基于图像识别的自动化操作工具\n\n"
        description += " Copyright (C) 2026 XDista\n\n"
        description += "本程序绝对无任何保证；详情见GNU GPL V3 许可证。\n\n"

        ttk.Label(content_frame, text=description, justify=tk.CENTER).pack(pady=10)

        github_frame = ttk.Frame(content_frame)
        github_frame.pack(pady=(0, 10), anchor='center')

        ttk.Label(github_frame, text="项目GitHub主页：").pack(side='left', anchor='center')

        link_label = ttk.Label(github_frame, text="https://github.com/XDista/OCR_AutoClick",
                             foreground=colors["link_fg"], cursor="hand2", font=('TkDefaultFont', 9, 'underline'))
        link_label.pack(side='left', anchor='center')

        def open_link(event):
            webbrowser.open_new("https://github.com/XDista/OCR_AutoClick")

        link_label.bind("<Button-1>", open_link)

        ttk.Label(content_frame, text="本软件为开源免费项目，如果你以任何付费方式获得此软件，请立即尝试退款！",
                 justify=tk.CENTER).pack(pady=(5, 10))

        ttk.Button(content_frame, text="关闭", command=about_window.destroy).pack(pady=10)

        # 应用当前主题（标题栏 + 原生绘制的按钮），与主窗口保持一致
        apply_theme_to_window(about_window)

    _MAX_LOG_LINES = 5000

    def call_in_main(self, func):
        """线程安全地把回调交给 Tk 主线程执行。"""
        if threading.current_thread() is threading.main_thread():
            func()
        else:
            self._ui_queue.put(func)

    def _drain_ui_queue(self):
        """在主线程定时消费日志队列与 UI 回调队列。"""
        try:
            while True:
                try:
                    msg = self._log_queue.get_nowait()
                except queue.Empty:
                    break
                self._append_log(msg)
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
                if self.root.winfo_exists():
                    self.root.after(50, self._drain_ui_queue)
            except Exception:
                pass

    def log(self, msg):
        """线程安全日志：非主线程调用时入队，由主线程刷新。"""
        if threading.current_thread() is threading.main_thread():
            self._append_log(msg)
        else:
            self._log_queue.put(msg)

    def _append_log(self, msg):
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log_text.config(state=tk.NORMAL)

        line_count = int(self.log_text.index('end-1c').split('.')[0])
        if line_count >= self._MAX_LOG_LINES:
            delete_lines = line_count - self._MAX_LOG_LINES + 500
            self.log_text.delete('1.0', f'{delete_lines}.0')

        self.log_text.insert(tk.END, f"[{ts}] {msg}\n")

        if self.auto_scroll:
            self.log_text.see(tk.END)

        self.root.update_idletasks()
        self.log_text.config(state=tk.DISABLED)
