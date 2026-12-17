import os
import threading
import datetime
import tkinter as tk
from tkinter import ttk, messagebox
from tkinter import font as tkfont
import subprocess
import sys
from pynput import keyboard
from pynput.keyboard import Key
from theme.theme_manager import (
    apply_theme,
    get_current_colors,
    get_theme_id_by_name,
    load_theme_config,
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
)
from dpi_scaling import (
    get_dpi_scale,
    scale_pixels,
    scale_geometry,
    patch_geometry_managers,
)
from ui.services.config_service import (
    ensure_section,
    read_main_config,
    save_main_config_value,
    write_main_config,
)
from ui.services.worker_controller import WorkerController
from ui.services.ui_dispatcher import UiDispatcher
from ui.tool_launcher import (
    open_adb_screenshot_tool,
    open_screenxy_tool,
    open_sync_file_tool,
)
from ui.dialogs import (
    show_about_dialog,
    show_new_ocr_task_dialog,
    show_new_task_group_dialog,
    show_window_match_config_dialog,
)
from ui.views.window_tab import build_window_tab
from ui.views.template_tab import build_template_tab
from ui.views.ocr_tab import build_ocr_tab
from ui.views.adb_tab import build_adb_tab
from ui.views.other_tab import build_other_tab
from ui.widgets.control_bar import build_control_bar
from ui.widgets.log_panel import build_log_panel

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

        self.auto_scroll = True
        self.window_list = []
        self.SCREENXY_PATH = os.path.join(BASE_DIR, "subscript", "screenxy.pyw")
        self.adb_screenshot_path = os.path.join(BASE_DIR, "subscript", "adb_screenshot.pyw")
        self.SYNC_FILE_PATH = os.path.join(BASE_DIR, "subscript", "sync_file.py")

        self.stop_event = threading.Event()
        # 兼容保留：工作线程的停止已改为使用每次运行独立的 RunToken
        self.stop_flag = False
        self.worker_controller = WorkerController(self)
        self.ui_dispatcher = UiDispatcher(self)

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

    # 工作线程状态仍挂在 AutoClickGUI 上，供 task_worker 等模块继续使用。
    @property
    def thread(self):
        return self.worker_controller.thread

    @thread.setter
    def thread(self, value):
        self.worker_controller.thread = value

    @property
    def ocr_thread(self):
        return self.worker_controller.ocr_thread

    @ocr_thread.setter
    def ocr_thread(self, value):
        self.worker_controller.ocr_thread = value

    @property
    def worker_generation(self):
        return self.worker_controller.worker_generation

    @worker_generation.setter
    def worker_generation(self, value):
        self.worker_controller.worker_generation = value

    @property
    def _active_token(self):
        return self.worker_controller.active_token

    @_active_token.setter
    def _active_token(self, value):
        self.worker_controller.active_token = value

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
        self.worker_controller.shutdown(3.0)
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
            config = read_main_config()
            config["GENERAL"]["screenshot_mode"] = self.screenshot_mode_var.get()
            write_main_config(config)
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
            config = read_main_config()
            config["ADBConfig"]["adb_device_serial"] = self.adb_device_serial_var.get().strip()
            write_main_config(config)
            self.log(f"✅ ADB设备Serial已更新为：{self.adb_device_serial_var.get().strip()}")
        except Exception as e:
            self.log(f"⚠️ 保存ADB设备Serial失败：{str(e)}")
            messagebox.showerror("错误", f"保存ADB设备Serial失败：{e}")

    def _on_click_mode_change(self, event):
        main_config = read_main_config()

        selected_text = self.click_mode_var.get()
        click_mode = "sendmessage" if "SendMessage" in selected_text else "pyautogui"

        main_config["GENERAL"]["click_mode"] = click_mode
        write_main_config(main_config)

        self.log(f"✅ 点击模式已切换为：{selected_text}")

        self.click_mode_combobox.selection_clear()
        self.root.focus_set()

    def _on_task_group_change(self, event):
        try:
            selected_task_group = self.task_var.get().strip()
            if not selected_task_group:
                self.log("⚠️ 任务组名称不能为空，跳过配置更新")
                return

            main_config = read_main_config()
            main_config["TemplateMatchConfig"]["current_task_group"] = selected_task_group

            write_main_config(main_config)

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

            config = read_main_config()
            config["GENERAL"]["target_window_hwnd"] = str(win["hwnd"])
            config["GENERAL"]["target_window_title"] = win["title"]
            config["GENERAL"]["target_program_name"] = win["process_name"]

            write_main_config(config)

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

        main_config = read_main_config()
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

        # 各标签页保持各自独立的 ttk.Frame，并继续直接挂到 notebook.content 上，
        # 这样 _equalize_tab_page_heights 对页面子控件 pack 间距的调整仍然生效。
        build_window_tab(self, main_notebook)
        build_template_tab(self, main_notebook)
        build_ocr_tab(self, main_notebook)
        build_adb_tab(self, main_notebook)
        build_other_tab(self, main_notebook)

        build_control_bar(self, self.root)
        build_log_panel(self, self.root)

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
        open_screenxy_tool(self)

    def _open_sync_file(self):
        open_sync_file_tool(self)

    def _open_adb_screenshot(self):
        open_adb_screenshot_tool(self)

    def _load_match_step_from_config(self):
        config = read_main_config()
        ensure_section(config, "TemplateMatchConfig")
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
            save_main_config_value(
                "TemplateMatchConfig",
                "template_match_step",
                f"{step_val:.3f}",
            )
            self.log(f"✅ 匹配步长已保存为：{step_val:.3f}")
        except ValueError:
            self.log(f"❌ 请输入有效的数字（如0.01）！")
            self._load_match_step_from_config()

    def _save_ocr_config_key(self, key, value):
        try:
            save_main_config_value("OCRConfig", key, value)
        except Exception as e:
            self.log(f"⚠️ 保存 OCR 配置失败：{e}")

    def _save_template_match_config_key(self, key, value):
        try:
            save_main_config_value("TemplateMatchConfig", key, value)
        except Exception as e:
            self.log(f"⚠️ 保存模板匹配配置失败：{e}")

    def _save_task_mode_to_config(self, mode):
        try:
            save_main_config_value("GENERAL", "task_mode", mode)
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
            config = read_main_config()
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
        config = read_main_config()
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
        show_window_match_config_dialog(self)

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
        main_config = read_main_config()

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

        main_config = read_main_config()

        main_config["GENERAL"]["enable_schedule"] = str(self.enable_schedule_var.get())
        main_config["GENERAL"]["next_start_time"] = time_str
        mode_text = self.schedule_mode_var.get()
        main_config["GENERAL"]["schedule_mode"] = "once" if mode_text == "仅一次" else "always"

        write_main_config(main_config)

        self.log("✅ 定时配置已保存！")

    def _load_task_groups(self):
        tasks = [f[:-5] for f in os.listdir(TASKS_DIR) if f.endswith(".json")]
        if not tasks:
            init_task_config("default")
            tasks = ["default"]

        self.task_combobox["values"] = tasks
        main_config = read_main_config()
        current = main_config["TemplateMatchConfig"]["current_task_group"]
        self.task_var.set(current if current in tasks else tasks[0])

    def _new_task_group(self):
        show_new_task_group_dialog(self)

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
        show_new_ocr_task_dialog(self)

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

        main_config = read_main_config()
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
        config = read_main_config()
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
        return self.worker_controller.wait_workers_stopped(join_timeout)

    def _poll_worker_shutdown(self):
        self.worker_controller.poll_worker_shutdown()

    def _write_main_config_atomic(self, config):
        """原子写入主配置，避免工作线程读到写了一半的文件。"""
        write_main_config(config)

    def _start(self):
        self.worker_controller.start()

    def _start_ocr(self):
        self.worker_controller.start_ocr()

    def _stop_ocr(self):
        self.worker_controller.stop_ocr()

    def _stop(self, is_manual=True):
        self.worker_controller.stop(is_manual=is_manual)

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
        self.ui_dispatcher.clear_log()
        self.log("📝 日志已清除！")

    def _show_about_dialog(self):
        show_about_dialog(self)

    def call_in_main(self, func):
        """线程安全地把回调交给 Tk 主线程执行。"""
        self.ui_dispatcher.call_in_main(func)

    def _drain_ui_queue(self):
        """在主线程定时消费日志队列与 UI 回调队列。"""
        self.ui_dispatcher.drain()

    def log(self, msg):
        """线程安全日志：非主线程调用时入队，由主线程刷新。"""
        self.ui_dispatcher.log(msg)

    def _append_log(self, msg):
        self.ui_dispatcher.append_log(msg)
