"""
主题管理模块 - 从 theme/themes/*.json 动态加载主题
基于 Windows vista 原生样式，完全独立于 GUI 代码
"""

import os
import json
import logging
import configparser
import tkinter as tk
from tkinter import ttk

# ============================================================
# Windows 原生暗色模式 API（模块级工具函数）
# ============================================================

import ctypes

_WINDOWS_DARK_MODE_AVAILABLE = False
_RefreshImmersiveColorPolicyState = None
_SetWindowTheme = None
_AllowDarkModeForWindow = None
_SetPreferredAppMode = None

try:
    _uxtheme = ctypes.windll.uxtheme
    _SetPreferredAppMode = _uxtheme[135]
    _SetPreferredAppMode.argtypes = [ctypes.c_int]
    _SetPreferredAppMode.restype = ctypes.c_int

    _AllowDarkModeForWindow = _uxtheme[133]
    _AllowDarkModeForWindow.argtypes = [ctypes.c_int, ctypes.c_int]
    _AllowDarkModeForWindow.restype = ctypes.c_int

    try:
        _RefreshImmersiveColorPolicyState = _uxtheme[104]
        _RefreshImmersiveColorPolicyState.argtypes = []
        _RefreshImmersiveColorPolicyState.restype = None
    except Exception:
        pass

    try:
        _SetWindowTheme = ctypes.windll.uxtheme.SetWindowTheme
        _SetWindowTheme.argtypes = [ctypes.c_int, ctypes.c_wchar_p, ctypes.c_wchar_p]
        _SetWindowTheme.restype = ctypes.c_int
    except Exception:
        pass

    _SetPreferredAppMode(1)
    _WINDOWS_DARK_MODE_AVAILABLE = True
except Exception:
    pass

# ============================================================
# 主题颜色定义
# ============================================================

# ============================================================
# 主题文件加载
# ============================================================

# 主题目录：每个 *.json 文件对应一个主题，文件名（不含扩展名）即主题 ID。
THEME_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "themes")
DEFAULT_THEME = "light"

# 主题文件必须提供以下颜色键，缺失或为空会导致该主题文件被跳过。
REQUIRED_COLOR_KEYS = (
    "window_bg",
    "frame_bg",
    "label_fg",
    "button_bg",
    "button_fg",
    "button_active_bg",
    "button_pressed_bg",
    "button_border",
    "entry_bg",
    "entry_fg",
    "entry_border",
    "combobox_bg",
    "combobox_fg",
    "combobox_border",
    "highlight",
    "highlight_fg",
    "separator",
    "notebook_tab_bg",
    "notebook_tab_selected_bg",
    "notebook_tab_fg",
    "notebook_border",
    "scrollbar_thumb",
    "scrollbar_bg",
    "log_bg",
    "log_fg",
    "link_fg",
)

FONT_NAME = "Microsoft YaHei UI"
FONT_SIZE = 9
FONT_TITLE_SIZE = 10

THEME_LOAD_ERRORS = []

logger = logging.getLogger(__name__)


def _validate_theme_data(data):
    """校验主题 JSON 数据，返回校验后的数据；无效时抛出 ValueError。"""
    if not isinstance(data, dict):
        raise ValueError("主题文件顶层必须是 JSON 对象")

    display_name = data.get("display_name")
    if not isinstance(display_name, str) or not display_name.strip():
        raise ValueError("display_name 必须是非空字符串")

    theme_type = data.get("theme_type")
    if theme_type not in ("light", "dark"):
        raise ValueError("theme_type 必须是 'light' 或 'dark'")

    colors = data.get("colors")
    if not isinstance(colors, dict):
        raise ValueError("colors 必须是 JSON 对象")

    missing = [key for key in REQUIRED_COLOR_KEYS if key not in colors]
    if missing:
        raise ValueError(f"colors 缺少键：{', '.join(missing)}")

    invalid = [
        key for key in REQUIRED_COLOR_KEYS
        if not isinstance(colors[key], str) or not colors[key].strip()
    ]
    if invalid:
        raise ValueError(f"colors 中以下键必须是非空字符串：{', '.join(invalid)}")

    data["display_name"] = display_name.strip()
    return data


def load_themes(theme_dir=None):
    """扫描主题目录并返回 (主题字典, 加载错误列表)。"""
    directory = theme_dir or THEME_DIR
    themes = {}
    errors = []

    try:
        filenames = os.listdir(directory)
    except OSError as exc:
        errors.append(f"无法读取主题目录 {directory}：{exc}")
        filenames = []

    # 默认主题优先显示，其余主题按文件名排序，保证新增主题的展示顺序可预期。
    filenames = sorted(
        (name for name in filenames if name.lower().endswith(".json")),
        key=lambda name: (os.path.splitext(name)[0] != DEFAULT_THEME, name),
    )

    for filename in filenames:
        theme_id = os.path.splitext(filename)[0]
        path = os.path.join(directory, filename)
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            themes[theme_id] = _validate_theme_data(data)
        except Exception as exc:
            errors.append(f"{filename}：{exc}")

    if not themes:
        detail = "；".join(errors) if errors else "目录中不存在 .json 主题文件"
        raise RuntimeError(f"未找到任何有效主题文件（{directory}）：{detail}")

    return themes, errors


def _resolve_theme_id(theme_id=None):
    """返回可用主题 ID：优先请求值，其次默认主题，最后取第一个可用主题。"""
    if theme_id in THEMES:
        return theme_id
    if DEFAULT_THEME in THEMES:
        return DEFAULT_THEME
    if not THEMES:
        raise RuntimeError("没有可用主题")
    return next(iter(THEMES))


THEMES, THEME_LOAD_ERRORS = load_themes()
for _error in THEME_LOAD_ERRORS:
    logger.warning("已跳过无效主题文件：%s", _error)

# 模块级当前主题 ID，供 get_log_colors / apply_theme_to_log 在未传参时回退使用
_current_theme_id = _resolve_theme_id(DEFAULT_THEME)


# ============================================================
# 公共工具函数
# ============================================================

def _refresh_color_policy():
    if _RefreshImmersiveColorPolicyState is not None:
        try:
            _RefreshImmersiveColorPolicyState()
        except Exception:
            pass


def _redraw_window(hwnd):
    if hwnd and hwnd != 0:
        try:
            ctypes.windll.user32.RedrawWindow(
                hwnd, None, 0,
                0x0401  # RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN
            )
        except Exception:
            pass


def _force_titlebar_repaint(hwnd):
    """强制标题栏重绘，确保 DwmSetWindowAttribute 生效"""
    if not hwnd or hwnd == 0:
        return
    try:
        WM_NCACTIVATE = 0x0086
        ctypes.windll.user32.SendMessageW(hwnd, WM_NCACTIVATE, 0, 0)
        ctypes.windll.user32.SendMessageW(hwnd, WM_NCACTIVATE, 1, 0)
    except Exception:
        pass


def get_theme_names():
    """返回可用主题的显示名称列表"""
    return [THEMES[t]["display_name"] for t in THEMES]


def get_theme_ids():
    """返回可用主题的 ID 列表"""
    return list(THEMES.keys())


def get_theme_id_by_name(display_name):
    """通过显示名称获取主题 ID"""
    for tid, data in THEMES.items():
        if data["display_name"] == display_name:
            return tid
    return _resolve_theme_id(DEFAULT_THEME)


def get_theme_name(theme_id):
    """通过主题 ID 获取显示名称"""
    if theme_id in THEMES:
        return THEMES[theme_id]["display_name"]
    return THEMES[_resolve_theme_id(DEFAULT_THEME)]["display_name"]


# ============================================================
# 主题应用核心
# ============================================================

def _configure_ttk_styles(style, colors):
    """配置所有 ttk 控件样式（基于 vista 主题）"""
    fn = FONT_NAME
    fs = FONT_SIZE

    style.configure(".", background=colors["window_bg"], foreground=colors["label_fg"],
                    font=(fn, fs))
    style.configure("TFrame", background=colors["frame_bg"])
    style.configure("TLabelframe", background=colors["frame_bg"], foreground=colors["label_fg"])
    style.configure("TLabelframe.Label", foreground=colors["label_fg"],
                    font=(fn, FONT_TITLE_SIZE))

    border_c = colors["button_border"]
    style.configure("TButton", background=colors["button_bg"], foreground=colors["button_fg"],
                    font=(fn, fs), borderwidth=1, focuscolor="none", relief="solid",
                    bordercolor=border_c)
    style.map("TButton",
              background=[("active", colors["button_active_bg"]),
                          ("pressed", colors["button_pressed_bg"])],
              bordercolor=[("active", border_c), ("pressed", border_c)])

    style.configure("TEntry", fieldbackground=colors["entry_bg"],
                    foreground=colors["entry_fg"], bordercolor=colors["entry_border"],
                    font=(fn, fs), borderwidth=1, relief="solid")

    style.configure("TCombobox", fieldbackground=colors["combobox_bg"],
                    foreground=colors["combobox_fg"], bordercolor=colors["combobox_border"],
                    font=(fn, fs), arrowcolor=colors["combobox_fg"],
                    borderwidth=1, relief="solid", background=colors["combobox_bg"])
    style.map("TCombobox",
              fieldbackground=[("readonly", colors["combobox_bg"])],
              foreground=[("readonly", colors["combobox_fg"])])

    style.configure("TNotebook", background=colors["frame_bg"], borderwidth=1,
                    bordercolor=colors["separator"], tabmargins=[2, 2, 2, 0])

    style.configure("TNotebook.Tab", background=colors["notebook_tab_bg"],
                    foreground=colors["notebook_tab_fg"], font=(fn, fs),
                    padding=[20, 5, 20, 5], borderwidth=1, relief="solid",
                    bordercolor=colors["separator"])
    style.map("TNotebook.Tab",
              background=[("selected", colors["notebook_tab_selected_bg"]),
                          ("active", colors["button_active_bg"])],
              bordercolor=[("selected", colors["notebook_border"])])

    style.configure("TCheckbutton", background=colors["frame_bg"],
                    foreground=colors["label_fg"], font=(fn, fs))
    style.configure("TLabel", background=colors["frame_bg"],
                    foreground=colors["label_fg"], font=(fn, fs))

    style.configure("TScrollbar", background=colors["scrollbar_thumb"],
                    troughcolor=colors["scrollbar_bg"], gripcount=0, borderwidth=0)
    style.configure("Vertical.TScrollbar", background=colors["scrollbar_thumb"],
                    troughcolor=colors["scrollbar_bg"], gripcount=0, borderwidth=0)
    style.configure("Horizontal.TScrollbar", background=colors["scrollbar_thumb"],
                    troughcolor=colors["scrollbar_bg"], gripcount=0, borderwidth=0)


def _set_windows_dark_mode(hwnd, enable):
    """对单个窗口 HWND 应用 Windows 原生暗色/亮色模式"""
    if not _WINDOWS_DARK_MODE_AVAILABLE or not hwnd or hwnd == 0:
        return
    try:
        _SetPreferredAppMode(2 if enable else 1)
        _AllowDarkModeForWindow(hwnd, 1 if enable else 0)

        dark_val = ctypes.c_int(1 if enable else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, 20, ctypes.byref(dark_val), ctypes.sizeof(ctypes.c_int))

        _refresh_color_policy()

        SWP_FRAMECHANGED = 0x0020
        ctypes.windll.user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0,
                                           0x0027 | SWP_FRAMECHANGED)

        if _SetWindowTheme is not None:
            theme_name = "DarkMode_Explorer" if enable else "Explorer"
            _SetWindowTheme(hwnd, theme_name, None)

        _force_titlebar_repaint(hwnd)
    except Exception:
        pass


def _recursive_set_window_theme(parent, enable):
    """递归对 parent 下所有控件设置 SetWindowTheme

    Entry / Combobox / Scrollbar 在 DarkMode_Explorer 下会强制白色背景，
    因此对它们清除原生主题，完全交由 ttk 样式控制。
    """
    if _SetWindowTheme is None:
        return
    theme_name = "DarkMode_Explorer" if enable else "Explorer"
    _text_input_types = (ttk.Entry, ttk.Combobox, ttk.Scrollbar)
    try:
        for child in parent.winfo_children():
            try:
                ch = child.winfo_id()
                if ch and ch != 0:
                    if enable and isinstance(child, _text_input_types):
                        _SetWindowTheme(ch, "", "")
                    else:
                        _SetWindowTheme(ch, theme_name, None)
            except Exception:
                pass
            _recursive_set_window_theme(child, enable)
    except Exception:
        pass


def _apply_combobox_dark_mode(parent, enable):
    """对 Combobox 控件清除原生主题，使其完全由 ttk 样式控制"""
    if _SetWindowTheme is None:
        return
    try:
        for child in parent.winfo_children():
            if isinstance(child, ttk.Combobox):
                hwnd = child.winfo_id()
                if hwnd and hwnd != 0:
                    if enable:
                        _SetWindowTheme(hwnd, "", "")
                    else:
                        _SetWindowTheme(hwnd, "Explorer", None)
            _apply_combobox_dark_mode(child, enable)
    except Exception:
        pass


def _apply_notebook_dark_mode(parent, enable):
    """递归处理 Notebook 控件的暗色/亮色模式"""
    if _SetWindowTheme is None:
        return
    try:
        for child in parent.winfo_children():
            if isinstance(child, ttk.Notebook):
                hwnd = child.winfo_id()
                if hwnd and hwnd != 0:
                    if enable:
                        _SetWindowTheme(hwnd, "", "")
                        _AllowDarkModeForWindow(hwnd, 1)
                    else:
                        _SetWindowTheme(hwnd, "Explorer", None)
                        _AllowDarkModeForWindow(hwnd, 0)
                    for tab_child in child.winfo_children():
                        th = tab_child.winfo_id()
                        if th and th != 0:
                            _SetWindowTheme(th, "" if enable else "Explorer", None)
                    _redraw_window(hwnd)
            _apply_notebook_dark_mode(child, enable)
        _refresh_color_policy()
    except Exception:
        pass


def _configure_combobox_popdown(combobox, is_dark, colors):
    """配置单个 Combobox 的下拉弹窗颜色"""
    if _SetWindowTheme is None or not _WINDOWS_DARK_MODE_AVAILABLE:
        return
    try:
        cb_path = str(combobox)
        bg = colors["combobox_bg"]
        fg = colors["combobox_fg"]
        sel_bg = colors["highlight"]
        sel_fg = colors["highlight_fg"]

        pop_hw = combobox.tk.eval(
            f'catch {{ winfo id [ttk::combobox::PopdownWindow {cb_path}] }}')
        if pop_hw and pop_hw != '' and pop_hw.startswith('0x'):
            pop_hwnd = int(pop_hw, 16)
            _AllowDarkModeForWindow(pop_hwnd, 1 if is_dark else 0)
            _SetWindowTheme(pop_hwnd, "" if is_dark else "Explorer", None)

        lb_hw = combobox.tk.eval(
            f'catch {{ winfo id [ttk::combobox::PopdownWindow {cb_path}].f.l }}')
        if lb_hw and lb_hw != '' and lb_hw.startswith('0x'):
            lb_hwnd = int(lb_hw, 16)
            if lb_hwnd and lb_hwnd != 0:
                _SetWindowTheme(lb_hwnd, "" if is_dark else "Explorer", None)

        sb_hw = combobox.tk.eval(
            f'catch {{ winfo id [ttk::combobox::PopdownWindow {cb_path}].f.sb }}')
        if not sb_hw or sb_hw == '' or not sb_hw.startswith('0x'):
            sb_hw = combobox.tk.eval(
                f'catch {{ winfo id [ttk::combobox::PopdownWindow {cb_path}].f.scrollbar }}')
        if sb_hw and sb_hw != '' and sb_hw.startswith('0x'):
            sb_hwnd = int(sb_hw, 16)
            if sb_hwnd and sb_hwnd != 0:
                _SetWindowTheme(sb_hwnd, "" if is_dark else "Explorer", None)

        combobox.tk.eval(f'''
            catch {{
                set pop [ttk::combobox::PopdownWindow {cb_path}]
                $pop configure -background {bg}
                $pop.f configure -background {bg}
                $pop.f.l configure \
                    -background {bg} \
                    -foreground {fg} \
                    -selectbackground {sel_bg} \
                    -selectforeground {sel_fg}
                $pop.f.l selection clear 0 end
            }}
        ''')
    except Exception:
        pass


def _stretch_notebook_tabs(widget):
    """让 Notebook 标签页铺满宽度"""
    if isinstance(widget, ttk.Notebook):
        num_tabs = widget.index("end")
        if num_tabs > 0:
            widget_width = widget.winfo_width()
            if widget_width > 0:
                tab_width = max(40, (widget_width - 20) // num_tabs)
                for tab_id in range(num_tabs):
                    try:
                        widget.tab(tab_id, sticky="ew")
                    except Exception:
                        pass
                style = ttk.Style()
                style.configure("TNotebook.Tab", width=tab_width, anchor=tk.CENTER)
    for child in widget.winfo_children():
        try:
            _stretch_notebook_tabs(child)
        except Exception:
            pass


# ============================================================
# 自定义标签页组件（替代 ttk.Notebook）
# ============================================================

class CustomNotebook(tk.Frame):
    """自定义标签页组件，替代 ttk.Notebook

    用法：
        nb = CustomNotebook(root, colors, on_tab_change=callback)
        frame = ttk.Frame(nb.content)
        nb.add(frame, text="标签页名")
    """

    _instances = []

    def __init__(self, parent, colors, on_tab_change=None):
        tk.Frame.__init__(self, parent, bg=colors["frame_bg"])
        self._colors = colors
        self._on_tab_change = on_tab_change
        self._tabs = []
        self._separators = []
        self._selected = -1

        self.tab_border = tk.Frame(self, bg=colors["notebook_border"])
        self.tab_border.pack(fill=tk.X)

        self.tab_bar = tk.Frame(self.tab_border, bg=colors["frame_bg"])
        self.tab_bar.pack(fill=tk.X, padx=1, pady=(1, 0))

        self.tab_row = tk.Frame(self.tab_bar, bg=colors["frame_bg"])
        self.tab_row.pack(fill=tk.X)

        self.tab_sep = tk.Frame(self, bg=colors["notebook_border"], height=1)
        self.tab_sep.pack(fill=tk.X)
        self.tab_sep.pack_propagate(False)

        self.content_border = tk.Frame(self, bg=colors["notebook_border"])
        self.content_border.pack(fill=tk.BOTH, expand=True)

        self.content = tk.Frame(
            self.content_border,
            bg=colors["notebook_tab_selected_bg"],
        )
        self.content.pack(fill=tk.BOTH, expand=True, padx=1, pady=(0, 1))

        CustomNotebook._instances.append(self)

        top = self.winfo_toplevel()
        top.bind("<Control-Tab>", self._on_ctrl_tab, add="+")
        top.bind("<Control-Shift-Tab>", self._on_ctrl_tab, add="+")

    def _on_ctrl_tab(self, event):
        if not self._tabs:
            return
        if event.state & 0x0001:
            self.select((self._selected - 1) % len(self._tabs))
        else:
            self.select((self._selected + 1) % len(self._tabs))
        return "break"

    def add(self, content_frame, text):
        idx = len(self._tabs)
        c = self._colors

        if self._tabs:
            sep = tk.Frame(self.tab_row, bg=c["notebook_border"], width=1)
            sep.grid(row=0, column=idx * 2 - 1, sticky="ns")
            self._separators.append(sep)

        tab_btn = tk.Label(
            self.tab_row,
            text=text,
            bg=c["notebook_tab_bg"],
            fg=c["notebook_tab_fg"],
            font=(FONT_NAME, FONT_SIZE),
            padx=4,
            pady=6,
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            anchor=tk.CENTER,
        )
        tab_btn.grid(row=0, column=idx * 2, sticky="nsew")
        self.tab_row.columnconfigure(idx * 2, weight=1, uniform="tab")
        tab_btn.bind("<Button-1>", lambda e, i=idx: self.select(i))

        self._tabs.append((tab_btn, content_frame))

        max_text_len = max(len(str(btn.cget("text"))) for btn, _ in self._tabs)
        tab_width = max_text_len + 6
        for btn, _ in self._tabs:
            btn.config(width=tab_width)

        if self._selected < 0:
            self.select(0)
        else:
            _, selected_frame = self._tabs[self._selected]
            selected_frame.lift()

        return idx

    def select(self, index):
        if index < 0 or index >= len(self._tabs) or index == self._selected:
            return

        c = self._colors

        if self._selected >= 0:
            old_btn, old_frame = self._tabs[self._selected]
            old_btn.config(bg=c["notebook_tab_bg"])
            old_frame.place_forget()

        new_btn, new_frame = self._tabs[index]
        new_btn.config(bg=c["notebook_tab_selected_bg"])
        new_frame.place(in_=self.content, relwidth=1, relheight=1)
        new_btn.tkraise()
        new_frame.lift()

        self._selected = index

        if self._on_tab_change:
            self._on_tab_change(None)

    def pages(self):
        """返回所有标签页内容框架（按标签添加顺序）。"""
        return [frame for _, frame in self._tabs]

    def fit_height(self, bottom_extra=0, _attempts=3):
        """按当前标签页内容的自然高度调整整个标签页控件的高度。

        标签页内容通过 place(relheight=1) 填充 content，其自然高度不会反馈给
        控件本身；若控件高度固定，在不同 DPI 缩放下内容自然高度的缩放比例与
        固定像素值不一致，就会在内容底部留下大小不一的空白。调用本方法后，
        内容恰好铺满可用区域，底部只保留 bottom_extra 指定的额外留白。

        bottom_extra 用于补偿 ttk.LabelFrame 标题凸出到边框上沿之上的高度，
        使末框下框线到标签页底边的间距与首框上框线到标签栏底线的间距一致。

        返回是否实际调整了高度；标签页尚未映射时会在稍后重试。
        """
        if self._selected < 0 or self._selected >= len(self._tabs):
            return False
        try:
            if not self.winfo_exists():
                return False
        except tk.TclError:
            return False
        self.update_idletasks()
        page = self._tabs[self._selected][1]
        if not page.winfo_ismapped():
            if _attempts > 0:
                self.after(50, lambda: self.fit_height(bottom_extra, _attempts - 1))
            return False
        try:
            extra = max(0, int(bottom_extra))
        except (TypeError, ValueError):
            extra = 0
        target = page.winfo_reqheight() + extra
        delta = target - page.winfo_height()
        if delta == 0:
            return False
        self.configure(height=max(1, self.winfo_height() + delta))
        return True

    def update_colors(self, colors):
        self._colors = colors
        self.config(bg=colors["frame_bg"])
        self.tab_border.config(bg=colors["notebook_border"])
        self.tab_bar.config(bg=colors["frame_bg"])
        self.tab_row.config(bg=colors["frame_bg"])
        self.tab_sep.config(bg=colors["notebook_border"])
        self.content_border.config(bg=colors["notebook_border"])
        self.content.config(bg=colors["notebook_tab_selected_bg"])
        for sep in self._separators:
            sep.config(bg=colors["notebook_border"])
        for i, (btn, _) in enumerate(self._tabs):
            btn.config(fg=colors["notebook_tab_fg"])
            if i == self._selected:
                btn.config(bg=colors["notebook_tab_selected_bg"])
            else:
                btn.config(bg=colors["notebook_tab_bg"])

    def destroy(self):
        if self in CustomNotebook._instances:
            CustomNotebook._instances.remove(self)
        super().destroy()


# ============================================================
# 主题应用入口
# ============================================================

def apply_theme(root, theme_id=None):
    """应用主题到指定根窗口，返回实际应用的 theme_id"""
    global _current_theme_id

    theme_id = _resolve_theme_id(theme_id)

    _current_theme_id = theme_id

    theme_data = THEMES[theme_id]
    colors = theme_data["colors"]
    is_dark = theme_data["theme_type"] == "dark"

    style = ttk.Style()
    style.theme_use("vista")

    root.configure(bg=colors["window_bg"])

    _configure_ttk_styles(style, colors)

    # Windows 原生暗色模式
    try:
        hwnd = root.winfo_id()
        if hwnd and hwnd != 0:
            _set_windows_dark_mode(hwnd, is_dark)
            _recursive_set_window_theme(root, is_dark)
            _redraw_window(hwnd)
    except Exception:
        pass

    _apply_notebook_dark_mode(root, is_dark)
    _apply_combobox_dark_mode(root, is_dark)

    # Notebook 标签页铺满（ttk 原生）
    try:
        _stretch_notebook_tabs(root)
    except Exception:
        pass

    # 自定义 Notebook 颜色更新
    try:
        for nb in CustomNotebook._instances:
            nb.update_colors(colors)
    except Exception:
        pass

    # Combobox 下拉列表颜色
    try:
        _refresh_combobox_popdowns(root, is_dark, colors)
    except Exception:
        pass

    root.update_idletasks()
    return theme_id


def apply_theme_to_window(window, theme_id=None):
    """把当前主题应用到新建的顶层窗口（如 Toplevel 对话框）

    apply_theme() 只在启动时对主窗口做过一次原生暗色处理；之后动态创建的
    对话框不会自动继承，表现为标题栏、原生绘制的按钮（如“关闭”）仍是浅色。
    本函数对指定窗口补做同样的处理，需在该窗口的控件创建完成之后调用。
    """
    theme_id = _resolve_theme_id(theme_id if theme_id is not None else _current_theme_id)

    theme_data = THEMES[theme_id]
    colors = theme_data["colors"]
    is_dark = theme_data["theme_type"] == "dark"

    try:
        window.configure(bg=colors["window_bg"])
    except Exception:
        pass

    try:
        window.update_idletasks()  # 先让子控件完成映射，winfo_id() 才有效
    except Exception:
        pass

    try:
        hwnd = window.winfo_id()
        if hwnd and hwnd != 0:
            _set_windows_dark_mode(hwnd, is_dark)
            _recursive_set_window_theme(window, is_dark)
            _redraw_window(hwnd)
    except Exception:
        pass

    return is_dark


def _refresh_combobox_popdowns(parent, is_dark, colors):
    """遍历所有 Combobox，配置弹窗颜色并绑定事件"""
    for child in parent.winfo_children():
        if isinstance(child, ttk.Combobox):
            if not hasattr(child, '_theme_popdown_bound'):
                child._theme_popdown_bound = True

                def make_postcmd(w, dark_on, cols):
                    def fn():
                        w.after(10, lambda: _configure_combobox_popdown(w, dark_on, cols))
                    return fn

                orig_post = child.cget("postcommand")
                child._orig_postcmd = orig_post if orig_post else None
                child.configure(postcommand=make_postcmd(child, is_dark, colors))

                def make_clearer(w, path):
                    def on_selected(event=None):
                        try:
                            w.tk.eval(
                                'catch { [ttk::combobox::PopdownWindow '
                                + path + '].f.l selection clear 0 end }')
                            w.tk.eval(f'catch {{ after idle {{{path} selection clear}} }}')
                        except Exception:
                            pass
                    return on_selected
                child.bind("<<ComboboxSelected>>", make_clearer(child, str(child)), add="+")
        _refresh_combobox_popdowns(child, is_dark, colors)


def apply_theme_to_log(log_text_widget, theme_id=None):
    """对日志 Text 控件应用主题颜色"""
    theme_id = _resolve_theme_id(theme_id if theme_id is not None else _current_theme_id)
    colors = THEMES[theme_id]["colors"]
    log_text_widget.config(bg=colors["log_bg"], fg=colors["log_fg"])


def apply_theme_to_log_scrollbar(scrollbar_widget, theme_id=None):
    """对日志区滚动条应用主题颜色（经典 tk.Scrollbar，深色模式下稳定可见）"""
    theme_id = _resolve_theme_id(theme_id if theme_id is not None else _current_theme_id)
    colors = THEMES[theme_id]["colors"]
    scrollbar_widget.config(
        bg=colors["scrollbar_thumb"],
        troughcolor=colors["scrollbar_bg"],
        activebackground=colors["scrollbar_thumb"],
        highlightbackground=colors["scrollbar_bg"],
        highlightcolor=colors["scrollbar_bg"],
        highlightthickness=0,
        relief=tk.FLAT,
        bd=0,
    )


def get_current_colors():
    """获取当前主题的颜色字典"""
    theme_id = _resolve_theme_id(_current_theme_id)
    return THEMES[theme_id]["colors"]


def get_log_colors(theme_id=None):
    """获取日志区域的前景色和背景色"""
    theme_id = _resolve_theme_id(theme_id if theme_id is not None else _current_theme_id)
    colors = THEMES[theme_id]["colors"]
    return colors["log_bg"], colors["log_fg"]


# ============================================================
# 配置读写
# ============================================================

def save_theme_config(theme_id, config_path):
    """保存主题到配置文件"""
    c = configparser.ConfigParser()
    if os.path.exists(config_path):
        c.read(config_path, encoding="utf-8")
    if "Theme" not in c:
        c["Theme"] = {}
    c["Theme"]["current_theme"] = theme_id
    with open(config_path, "w", encoding="utf-8") as f:
        c.write(f)


def load_theme_config(config_path):
    """从配置文件读取主题，返回 theme_id 或 None"""
    c = configparser.ConfigParser()
    if not os.path.exists(config_path):
        return None
    c.read(config_path, encoding="utf-8")
    return c.get("Theme", "current_theme", fallback=None)
