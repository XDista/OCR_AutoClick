# 主题文件说明

`theme/themes/` 下的每个 `*.json` 文件对应一个主题：

- **文件名（不含扩展名）就是主题 ID**，例如 `light.json` 的 ID 是 `light`。
- `display_name` 是界面下拉框中显示的名称。
- 新增主题时，复制 `light.json` 并改名为新的主题 ID，例如 `ocean.json`，再修改其中的名称和颜色即可；重启程序后会自动出现在主题列表中。

## 文件结构

```json
{
  "display_name": "浅色",
  "theme_type": "light",
  "colors": {
    "window_bg": "#F0F0F0"
  }
}
```

字段说明：

- `display_name`：必填，非空字符串。
- `theme_type`：必填，当前支持 `light` 或 `dark`。`dark` 会同时启用 Windows 原生暗色标题栏和控件处理。
- `colors`：必填，必须包含下方全部颜色键，值必须是非空字符串（推荐使用 `#RRGGBB` 格式，也可以使用 Tk 支持的颜色名）。

## 颜色键

当前主题系统会读取以下颜色键，缺失或为空会导致该主题文件被跳过：

```text
window_bg
frame_bg
label_fg
button_bg
button_fg
button_active_bg
button_pressed_bg
button_border
entry_bg
entry_fg
entry_border
combobox_bg
combobox_fg
combobox_border
highlight
highlight_fg
separator
notebook_tab_bg
notebook_tab_selected_bg
notebook_tab_fg
notebook_border
scrollbar_thumb
scrollbar_bg
log_bg
log_fg
link_fg
```

## 加载规则

- 主题加载顺序为：`light` 优先，其余按文件名排序。
- 无效的主题文件会被跳过，并在控制台输出警告；程序仍会使用其它有效主题。
- 如果主题目录中没有任何有效主题文件，启动时会抛出明确的错误，而不是静默使用空配色。
