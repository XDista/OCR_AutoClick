"""“OCR”标签页构建器。"""

import tkinter as tk
from tkinter import ttk

from ui.services.config_service import (
    ensure_section,
    read_main_config,
    write_main_config,
)


def build_ocr_tab(app, notebook):
    """构建并注册“OCR”标签页。"""
    ocr_frame = ttk.Frame(notebook.content)
    notebook.add(ocr_frame, text="OCR")

    ocr_task_frame = ttk.LabelFrame(ocr_frame, text="OCR 任务组", padding=app._px(5))
    ocr_task_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(ocr_task_frame, text="选择任务组：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    app.ocr_task_var = tk.StringVar()
    app.ocr_task_combo = ttk.Combobox(
        ocr_task_frame,
        textvariable=app.ocr_task_var,
        state="readonly",
        width=25
    )
    app.ocr_task_combo.grid(row=0, column=1, padx=2, pady=3, sticky="w")
    app.ocr_task_combo.bind("<FocusOut>", lambda e: app.ocr_task_combo.selection_clear())

    def _refresh_ocr_tasks():
        tasks = app.ocr_engine.list_ocr_tasks(app.ocr_task_dir)
        app.ocr_task_combo["values"] = tasks
        if tasks:
            main_config = read_main_config()
            current = main_config["OCRConfig"].get("current_ocr_task", "")
            if current in tasks:
                app.ocr_task_var.set(current)
            elif not app.ocr_task_var.get() or app.ocr_task_var.get() not in tasks:
                app.ocr_task_var.set(tasks[0])
        else:
            app.ocr_task_var.set("")

    def _on_ocr_task_change(*args):
        selected = app.ocr_task_var.get()
        if not selected:
            return
        try:
            main_config = read_main_config()
            ensure_section(main_config, "OCRConfig")
            if main_config["OCRConfig"].get("current_ocr_task") != selected:
                main_config["OCRConfig"]["current_ocr_task"] = selected
                write_main_config(main_config)
                app.log(f"✅ OCR任务组切换为：{selected}")
                try:
                    task_config = app.ocr_engine.load_ocr_task(selected, app.ocr_task_dir)
                    app.ocr_engine.apply_ocr_settings(task_config)
                    app.log("  已应用任务中的 OCR 设置")
                except Exception as e:
                    app.log(f"  ⚠️ 应用 OCR 设置失败：{e}")
        except Exception as e:
            app.log(f"OCR任务组保存失败：{e}")

    app.ocr_task_var.trace_add("write", _on_ocr_task_change)
    ttk.Button(ocr_task_frame, text="刷新", command=_refresh_ocr_tasks).grid(
        row=0, column=2, padx=2, pady=3, sticky="w")
    ttk.Button(ocr_task_frame, text="新建", command=app._new_ocr_task).grid(
        row=0, column=3, padx=2, pady=3, sticky="w")
    ttk.Button(ocr_task_frame, text="编辑", command=app._edit_ocr_task).grid(
        row=0, column=4, padx=2, pady=3, sticky="w")
    ttk.Button(ocr_task_frame, text="检测GPU", command=app._detect_gpu).grid(
        row=0, column=5, padx=2, pady=3, sticky="w")

    ocr_param_frame = ttk.LabelFrame(ocr_frame, text="识别参数", padding=app._px(20))
    ocr_param_frame.pack(fill=tk.X, padx=10, pady=2)

    ttk.Label(ocr_param_frame, text="识别语言：").grid(row=0, column=0, padx=5, pady=3, sticky="w")
    app.ocr_lang_var = tk.StringVar(value=app.ocr_lang)
    ocr_lang_combo = ttk.Combobox(
        ocr_param_frame,
        textvariable=app.ocr_lang_var,
        values=["ch_sim, en", "ch_tra, en", "en", "ja, en", "ko, en",
                "ch_sim", "ch_tra", "ja", "ko", "fr", "de", "es", "th", "vi"],
        state="readonly",
        width=35
    )
    ocr_lang_combo.grid(row=0, column=1, padx=2, pady=3, sticky="w")
    ocr_lang_combo.bind("<FocusOut>", lambda e: ocr_lang_combo.selection_clear())

    def _on_ocr_lang_change(*args):
        lang = app.ocr_lang_var.get()
        app.ocr_engine.configure(language=lang)
        app.ocr_lang = lang  # 同步给工作线程（worker_ocr 启动时读取）
        app._save_ocr_config_key("ocr_language", lang)
        app.log(f"✅ 识别语言已切换为：{lang}")
    app.ocr_lang_var.trace_add("write", _on_ocr_lang_change)

    ttk.Label(ocr_param_frame, text="置信度阈值：").grid(row=0, column=2, padx=(15, 2), pady=3, sticky="w")
    app.ocr_conf_var = tk.DoubleVar(value=app.ocr_conf)
    ocr_conf_scale = ttk.Scale(
        ocr_param_frame,
        from_=0.3, to=1.0,
        variable=app.ocr_conf_var,
        orient=tk.HORIZONTAL,
        length=app._px(100)
    )
    ocr_conf_scale.grid(row=0, column=3, padx=2, pady=3, sticky="w")
    app.ocr_conf_label = ttk.Label(ocr_param_frame, text=f"{app.ocr_conf:.2f}", width=4)
    app.ocr_conf_label.grid(row=0, column=4, padx=2, pady=3, sticky="w")

    def _on_ocr_conf_drag(value):
        """拖动滑块时：仅更新显示和引擎配置，不写入文件"""
        val = round(float(value), 2)
        app.ocr_conf_label.config(text=f"{val:.2f}")
        app.ocr_engine.configure(confidence_threshold=val)
        app.ocr_conf = val  # 同步给工作线程（worker_ocr 启动时读取）

    def _on_ocr_conf_release(value):
        """松开滑块时：写入配置文件并记录日志"""
        val = round(float(value), 2)
        app._save_ocr_config_key("ocr_confidence", str(val))
        app.log(f"✅ 置信度阈值已更新为：{val:.2f}")

    ocr_conf_scale.config(command=_on_ocr_conf_drag)
    ocr_conf_scale.bind("<ButtonRelease-1>", lambda e: _on_ocr_conf_release(app.ocr_conf_var.get()))

    ttk.Label(ocr_param_frame, text="加速设备：").grid(row=1, column=0, padx=5, pady=3, sticky="w")
    app.ocr_device_var = tk.StringVar(value=app.ocr_device)
    app.ocr_device_combo = ttk.Combobox(
        ocr_param_frame,
        textvariable=app.ocr_device_var,
        values=[app.ocr_device],
        state="readonly",
        width=35
    )
    app.ocr_device_combo.grid(row=1, column=1, padx=2, pady=3, sticky="w")
    app.ocr_device_combo.bind("<FocusOut>", lambda e: app.ocr_device_combo.selection_clear())

    def _on_ocr_device_change(*args):
        display_name = app.ocr_device_var.get()
        device = getattr(app, "_device_name_map", {}).get(display_name, display_name)
        app.ocr_engine.configure(device=device)
        app.ocr_device = device  # 同步给工作线程（worker_ocr 启动时读取）
        app._save_ocr_config_key("ocr_device", device)
        app.log(f"✅ 加速设备已切换为：{display_name}")
    app.ocr_device_var.trace_add("write", _on_ocr_device_change)

    # rapidocr_frame = ttk.LabelFrame(ocr_frame, text="RapidOCR 参数", padding="10")
    # rapidocr_frame.pack(fill=tk.X, padx=10, pady=2)

    # def _apply_int_param(var, label, ini_key, param_key):
    #     def _apply(*_args):
    #         try:
    #             val = int(var.get())
    #         except (ValueError, tk.TclError):
    #             return
    #         app.ocr_rapidocr_params[param_key] = val
    #         app.ocr_engine.configure(rapidocr_params={param_key: val})
    #         app._save_ocr_config_key(ini_key, str(val))
    #         app.log(f"✅ {label}已更新为：{val}")
    #     return _apply

    # ttk.Label(rapidocr_frame, text="识别批大小(rec_batch_num)：").grid(
    #     row=0, column=0, padx=5, pady=3, sticky="w")
    # app.ocr_rec_batch_num_var = tk.StringVar(
    #     value=str(app.ocr_rapidocr_params["rec_batch_num"]))
    # _rec_apply = _apply_int_param(
    #     app.ocr_rec_batch_num_var, "识别批大小", "rec_batch_num", "rec_batch_num")
    # rec_batch_num_spin = ttk.Spinbox(
    #     rapidocr_frame, from_=1, to=1024, textvariable=app.ocr_rec_batch_num_var,
    #     width=8, command=_rec_apply)
    # rec_batch_num_spin.grid(row=0, column=1, padx=2, pady=3, sticky="w")
    # rec_batch_num_spin.bind("<Return>", _rec_apply)
    # rec_batch_num_spin.bind("<FocusOut>", _rec_apply)

    # ttk.Label(rapidocr_frame, text="分类批大小(cls_batch_num)：").grid(
    #     row=0, column=2, padx=(15, 2), pady=3, sticky="w")
    # app.ocr_cls_batch_num_var = tk.StringVar(
    #     value=str(app.ocr_rapidocr_params["cls_batch_num"]))
    # _cls_apply = _apply_int_param(
    #     app.ocr_cls_batch_num_var, "分类批大小", "cls_batch_num", "cls_batch_num")
    # cls_batch_num_spin = ttk.Spinbox(
    #     rapidocr_frame, from_=1, to=1024, textvariable=app.ocr_cls_batch_num_var,
    #     width=8, command=_cls_apply)
    # cls_batch_num_spin.grid(row=0, column=3, padx=2, pady=3, sticky="w")
    # cls_batch_num_spin.bind("<Return>", _cls_apply)
    # cls_batch_num_spin.bind("<FocusOut>", _cls_apply)

    # ttk.Label(rapidocr_frame, text="检测边长(det_limit_side_len)：").grid(
    #     row=0, column=4, padx=(15, 2), pady=3, sticky="w")
    # app.ocr_det_limit_side_len_var = tk.StringVar(
    #     value=str(app.ocr_rapidocr_params["det_limit_side_len"]))
    # _det_side_apply = _apply_int_param(
    #     app.ocr_det_limit_side_len_var, "检测边长", "det_limit_side_len", "det_limit_side_len")
    # det_limit_side_len_spin = ttk.Spinbox(
    #     rapidocr_frame, from_=32, to=4000, textvariable=app.ocr_det_limit_side_len_var,
    #     width=8, command=_det_side_apply)
    # det_limit_side_len_spin.grid(row=0, column=5, padx=2, pady=3, sticky="w")
    # det_limit_side_len_spin.bind("<Return>", _det_side_apply)
    # det_limit_side_len_spin.bind("<FocusOut>", _det_side_apply)

    # ttk.Label(rapidocr_frame, text="检测缩放模式(det_limit_type)：").grid(
    #     row=1, column=0, padx=5, pady=3, sticky="w")
    # app.ocr_det_limit_type_var = tk.StringVar(
    #     value=app.ocr_rapidocr_params["det_limit_type"])
    # det_limit_type_combo = ttk.Combobox(
    #     rapidocr_frame, textvariable=app.ocr_det_limit_type_var,
    #     values=["min", "max"], state="readonly", width=6)
    # det_limit_type_combo.grid(row=1, column=1, padx=2, pady=3, sticky="w")

    # def _on_det_limit_type_change(*_args):
    #     val = app.ocr_det_limit_type_var.get()
    #     app.ocr_rapidocr_params["det_limit_type"] = val
    #     app.ocr_engine.configure(rapidocr_params={"det_limit_type": val})
    #     app._save_ocr_config_key("det_limit_type", val)
    #     app.log(f"✅ 检测缩放模式已更新为：{val}")
    # app.ocr_det_limit_type_var.trace_add("write", _on_det_limit_type_change)

    # app.ocr_use_cls_var = tk.BooleanVar(
    #     value=app.ocr_rapidocr_params["use_cls"])

    # def _on_use_cls_change():
    #     val = app.ocr_use_cls_var.get()
    #     app.ocr_rapidocr_params["use_cls"] = val
    #     app.ocr_engine.configure(rapidocr_params={"use_cls": val})
    #     app._save_ocr_config_key("use_cls", "1" if val else "0")
    #     app.log(f"✅ 方向分类(use_cls)已{'开启' if val else '关闭'}")
    # ttk.Checkbutton(rapidocr_frame, text="方向分类(use_cls)",
    #                 variable=app.ocr_use_cls_var, command=_on_use_cls_change
    #                 ).grid(row=1, column=2, padx=(15, 2), pady=3, sticky="w")

    ocr_pre_frame = ttk.LabelFrame(ocr_frame, text="图像预处理", padding=app._px(10))
    ocr_pre_frame.pack(fill=tk.X, padx=10, pady=2)

    app.ocr_gray_var = tk.BooleanVar(value=app.ocr_gray)

    def _on_gray_change():
        enabled = app.ocr_gray_var.get()
        app.ocr_engine.configure(preprocess={"grayscale": enabled})
        app._save_ocr_config_key("ocr_grayscale", str(enabled))
        app.log(f"✅ 灰度化已{'开启' if enabled else '关闭'}")
    ttk.Checkbutton(ocr_pre_frame, text="灰度化", variable=app.ocr_gray_var,
                    command=_on_gray_change
                    ).grid(row=0, column=0, padx=5, pady=3, sticky="w")

    app.ocr_thresh_var = tk.BooleanVar(value=app.ocr_thresh)

    def _on_thresh_change():
        enabled = app.ocr_thresh_var.get()
        app.ocr_engine.configure(preprocess={"threshold_enabled": enabled})
        app._save_ocr_config_key("ocr_threshold", str(enabled))
        app.log(f"✅ 二值化已{'开启' if enabled else '关闭'}")
    ttk.Checkbutton(ocr_pre_frame, text="二值化", variable=app.ocr_thresh_var,
                    command=_on_thresh_change
                    ).grid(row=0, column=1, padx=5, pady=3, sticky="w")

    app.ocr_test_btn = ttk.Button(ocr_pre_frame, text="OCR 测试",
                                  command=app._ocr_test)
    app.ocr_test_btn.grid(row=0, column=2, padx=(20, 2), pady=3, sticky="w")

    app.ocr_load_btn = ttk.Button(ocr_pre_frame, text="加载OCR模型",
                                  command=app._load_ocr_model)
    app.ocr_load_btn.grid(row=0, column=3, padx=2, pady=3, sticky="w")

    app.ocr_unload_btn = ttk.Button(ocr_pre_frame, text="卸载OCR模型",
                                    command=app._unload_ocr_model)
    app.ocr_unload_btn.grid(row=0, column=4, padx=2, pady=3, sticky="w")

    _refresh_ocr_tasks()

    return ocr_frame
