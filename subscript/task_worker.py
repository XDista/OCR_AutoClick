import os
import time
import datetime
import configparser
import json
import gc
import threading
import cv2
import win32gui
from project_paths import TASKS_DIR, REFS_DIR, TASK_OCR_DIR, MAIN_CONFIG_PATH
from window_utils import get_window_client_rect, get_target_window_from_config, is_window_visible
from screenshot_capture import capture_window
from image_matcher import template_match
from action_executor import execute_action, send_windows_notification
from config_manager import init_task_config, init_ocr_task_config
from ocr_engine import OCREngine

# 主配置缓存有效期（秒）
_CONFIG_CACHE_TTL = 2.0


class RunToken:
    """一次运行的独立停止令牌：每次启动新建，避免新旧线程共用同一个停止标志。"""

    def __init__(self, generation=0):
        self.generation = generation
        self.stop_event = threading.Event()

    def is_stopped(self):
        return self.stop_event.is_set()

    def request_stop(self):
        self.stop_event.set()


class _WorkerState:
    """工作线程的循环状态（模板匹配 / OCR 两个 worker 共用）。"""

    def __init__(self, token=None):
        if token is None:
            token = RunToken()
        self.token = token
        self.stop_event = token.stop_event
        self.current_task_index = 0
        self.stop_execution = False
        self.consecutive_error_count = 0
        self.scheduled_once_triggered = False
        # 始终模式：本轮定时是否已激活（激活后持续运行直到任务组完成）
        self.schedule_armed = False
        # 始终模式：最近一轮触发所对应的日期（YYYY-MM-DD），当天已触发过则等明天，避免重复触发
        self.schedule_done_date = None
        self.stop_source = ""
        self.task_continuous_match = {}
        self.cached_target_window = None
        self.config_cache = None
        self.config_cache_time = 0.0
        # 已应用的任务级 OCR 设置快照（避免每轮重复 apply 导致模型重载）
        self.ocr_settings_key = None


def _get_main_config(state):
    """读取主配置，带 2 秒缓存。"""
    now_ts = time.time()
    if state.config_cache is None or now_ts - state.config_cache_time > _CONFIG_CACHE_TTL:
        main_config = configparser.ConfigParser()
        main_config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        state.config_cache = main_config
        state.config_cache_time = now_ts
        return main_config
    return state.config_cache


def _read_common_config(main_config, task_section, task_group_key):
    """读取两个 worker 共同需要的配置项。"""
    freq = float(main_config["GENERAL"]["recognition_frequency"])
    start_time_str = main_config["GENERAL"]["next_start_time"]
    task_group = main_config[task_section][task_group_key]
    max_consecutive_errors = int(main_config["GENERAL"]["max_execution_errors"])
    enable_schedule = main_config["GENERAL"].getboolean("enable_schedule")
    schedule_mode = main_config["GENERAL"]["schedule_mode"]

    target_window_title = main_config["GENERAL"].get("target_window_title", "").strip()
    target_program_name = main_config["GENERAL"].get("target_program_name", "").strip()

    screenshot_mode = main_config["GENERAL"]["screenshot_mode"]
    adb_device_serial = main_config["ADBConfig"]["adb_device_serial"]

    click_mode = main_config["GENERAL"]["click_mode"]

    adb_usage_mode = main_config["ADBConfig"].get("adb_usage_mode", "1")
    action_config = {
        "adb_device_serial": adb_device_serial,
        "adb_usage_mode": adb_usage_mode,
    }

    return {
        "freq": freq,
        "start_time_str": start_time_str,
        "task_group": task_group,
        "max_consecutive_errors": max_consecutive_errors,
        "enable_schedule": enable_schedule,
        "schedule_mode": schedule_mode,
        "target_window_title": target_window_title,
        "target_program_name": target_program_name,
        "screenshot_mode": screenshot_mode,
        "adb_device_serial": adb_device_serial,
        "click_mode": click_mode,
        "action_config": action_config,
    }


def _wait_for_schedule(app, state, freq, start_time_str, enable_schedule, schedule_mode):
    """定时等待 / 触发。返回 (need_wait, is_normal_execution, error_msg)。"""
    now = datetime.datetime.now()
    need_wait = False

    if not enable_schedule:
        return need_wait, True, ""

    # 仅一次模式触发后不再受定时约束，直接放行
    if schedule_mode == "once" and state.scheduled_once_triggered:
        return need_wait, True, ""

    try:
        target_time = datetime.datetime.strptime(start_time_str, "%H:%M:%S").replace(
            year=now.year, month=now.month, day=now.day,
        )
    except ValueError:
        error_msg = f"定时时间格式错误（{start_time_str}）"
        app.log(f"⚠️ {error_msg}")
        return need_wait, False, error_msg

    if schedule_mode == "once":
        if now < target_time:
            wait_sec = (target_time - now).total_seconds()
            app.log(f"【定时等待】{schedule_mode}模式，距离{start_time_str}还有 {wait_sec:.1f} 秒")
            state.stop_event.wait(timeout=min(wait_sec, freq))
            need_wait = True
        else:
            app.log(f"【定时触发】仅一次模式已触发（{start_time_str}）")
            state.scheduled_once_triggered = True
            state.current_task_index = 0
            state.stop_source = ""
        return need_wait, True, ""

    # —— 始终模式：固定时刻触发；本轮未完成不打断，完成后等下一个固定点 ——
    if state.schedule_armed:
        # 本轮已激活，持续运行，即使跨过午夜也不等待
        return need_wait, True, ""

    today_str = now.strftime("%Y-%m-%d")
    if state.schedule_done_date == today_str:
        # 今天已完成过一轮，等待明天同一时刻
        target_time += datetime.timedelta(days=1)

    if now < target_time:
        wait_sec = (target_time - now).total_seconds()
        app.log(f"【定时等待】{schedule_mode}模式，距离{start_time_str}还有 {wait_sec:.1f} 秒")
        state.stop_event.wait(timeout=min(wait_sec, freq))
        need_wait = True
    else:
        state.schedule_armed = True
        state.schedule_done_date = today_str
        state.current_task_index = 0
        state.stop_source = ""
        app.log(f"【定时触发】始终模式已触发（{start_time_str}）")

    return need_wait, True, ""


def _mark_schedule_round_complete(app, state, ended_by_stop=False):
    """始终模式：本轮任务组结束，解除激活并等待下一个固定触发点。"""
    if not state.schedule_armed:
        return
    state.schedule_armed = False
    if ended_by_stop:
        app.log("【定时完成】本轮任务已由 stop 指令结束，等待下次触发")
    else:
        app.log("【定时完成】本轮任务已全部完成，等待下次触发")


def _resolve_target_window(app, state, target_window_title):
    """复用缓存的窗口对象，失效则重新枚举。"""
    target_window = None

    if state.cached_target_window is not None:
        try:
            hwnd = state.cached_target_window._hWnd
            if is_window_visible(hwnd):
                title_valid = True
                if target_window_title:
                    current_title = win32gui.GetWindowText(hwnd)
                    if target_window_title not in current_title:
                        app.log(f"缓存窗口标题已变更（预期包含'{target_window_title}'，当前：'{current_title}'），重新枚举...")
                        title_valid = False

                if title_valid:
                    target_window = state.cached_target_window
                else:
                    state.cached_target_window = None
            else:
                app.log(f"缓存窗口失效（句柄：{hwnd}），重新枚举目标窗口...")
                state.cached_target_window = None
        except Exception as e:
            app.log(f"缓存窗口访问异常：{e}，重新枚举...")
            state.cached_target_window = None

    if target_window is None:
        target_window = get_target_window_from_config()
        state.cached_target_window = target_window

    return target_window


def _log_target_window(app, target_window):
    """打印目标窗口信息。"""
    window_text = win32gui.GetWindowText(target_window._hWnd)
    window_handle = target_window._hWnd
    client_left, client_top, client_width, client_height = get_window_client_rect(target_window._hWnd)
    app.log(f"✅ 找到目标窗口 - 标题：{window_text} | 句柄：{window_handle} | 客户区位置/尺寸：({client_left},{client_top}) {client_width}x{client_height}")


def _load_task_config(task_group, tasks_dir, init_config_func, task_filter_key):
    """加载任务组配置，返回 (task_config, task_list)。"""
    task_path = os.path.join(tasks_dir, f"{task_group}.json")
    if not os.path.exists(task_path):
        init_config_func(task_group)
    with open(task_path, "r", encoding="utf-8") as f:
        task_config = json.load(f)

    task_list = [k for k, v in task_config.items() if not k.startswith("_") and isinstance(v, dict) and task_filter_key in v]
    return task_config, task_list


def _log_execution_error(app, state, error_msg, max_consecutive_errors):
    """打印一条执行错误（附带连续错误计数）。"""
    app.log(f"执行错误：{error_msg}（连续错误：{state.consecutive_error_count + 1}/{max_consecutive_errors}）")


def _capture_task_screenshot(app, state, target_window, screenshot_mode, adb_device_serial,
                             task_name, max_consecutive_errors, to_gray=False):
    """截图并打印结果。返回 (screenshot, screenshot_gray, captured)。"""
    screenshot = capture_window(target_window, screenshot_mode=screenshot_mode, adb_device_serial=adb_device_serial)
    if screenshot is None:
        _log_execution_error(app, state, "窗口截图失败", max_consecutive_errors)
        return None, None, False

    app.log(f"✅ 任务[{task_name}]截图成功 - 尺寸：{screenshot.shape[1]}x{screenshot.shape[0]}")

    screenshot_gray = cv2.cvtColor(screenshot, cv2.COLOR_BGR2GRAY) if to_gray else None
    return screenshot, screenshot_gray, True


def _call_in_main(app, func):
    """把需要操作 Tk 的回调交给 GUI 主线程执行（避免工作线程直接调用 Tk）。"""
    post = getattr(app, "call_in_main", None)
    if callable(post):
        post(func)
    else:
        app.root.after(0, func)


def _run_actions(app, state, target_window, task_name, actions, task_list, click_mode, action_config, stop_source,
                 round_end_only=False):
    """执行一个分支的动作列表。返回 (stop_execution, jump_triggered, stop_source)。

    round_end_only：定时“始终”模式下为 True，此时 stop 指令只结束本轮任务组，
    不终止工作线程（由外层定时逻辑解除激活、等待下一个触发点）。
    """
    stop_execution = False
    jump_triggered = False

    for action in actions:
        if not isinstance(action, dict) or "type" not in action or "params" not in action:
            app.log(f"⚠️ 任务[{task_name}]动作格式错误，跳过：{action}")
            continue
        action_type = action["type"]
        params = action["params"]

        if state.stop_event.is_set():
            stop_execution = True
            app.log("  - 检测到停止指令，终止当前动作执行")
            break

        result = execute_action(target_window, action_type, params, stop_flag=state.stop_event.is_set(),
                                click_mode=click_mode, action_config=action_config,
                                stop_event=state.stop_event)

        if isinstance(result, tuple):
            log_msg = result[0]
        else:
            log_msg = result
        app.log(f"  - {log_msg}")

        if isinstance(result, tuple):
            if len(result) >= 2 and result[1]:
                stop_execution = True
                is_stop_action = len(result) >= 3 and result[2] == "stop_action"
                if is_stop_action:
                    stop_source = "stop_action"
                if not (is_stop_action and round_end_only):
                    state.stop_event.set()
                    _call_in_main(app, lambda: app._stop(is_manual=False))
                break

            if len(result) == 3 and not result[1]:
                state.current_task_index = result[2]
                state.current_task_index = max(0, min(state.current_task_index, len(task_list) - 1))
                jump_triggered = True
                break

    return stop_execution, jump_triggered, stop_source


def _record_loop_result(app, state, is_normal_execution):
    """本轮正常则清零连续错误计数，否则累加。"""
    if is_normal_execution:
        if state.consecutive_error_count > 0:
            app.log(f"✅ 执行正常，连续错误计数器已重置为0（之前：{state.consecutive_error_count}）")
        state.consecutive_error_count = 0
    else:
        state.consecutive_error_count += 1


def _stop_after_consecutive_errors(app, state, max_consecutive_errors, stopped_text):
    """连续错误达到上限则停止程序。返回是否已停止（应跳出主循环）。"""
    if state.consecutive_error_count < max_consecutive_errors:
        return False

    final_msg = f"连续执行错误达到{max_consecutive_errors}次，{stopped_text}"
    app.log(final_msg)
    send_windows_notification("自动点击工具 - 任务停止", final_msg)
    state.stop_event.set()
    _call_in_main(app, lambda: app._stop(is_manual=False))
    return True


def _handle_unexpected_error(app, state, error_msg, max_consecutive_errors):
    """未预期异常的统一处理。返回是否已停止（应跳出主循环）。"""
    state.consecutive_error_count += 1
    app.log(f"❌ 未预期的执行错误：{error_msg}（连续错误：{state.consecutive_error_count}/{max_consecutive_errors}）")

    if state.consecutive_error_count >= max_consecutive_errors:
        final_msg = f"连续执行错误达到{max_consecutive_errors}次，任务已停止"
        app.log(final_msg)
        send_windows_notification("自动点击工具 - 任务停止", final_msg)
        state.stop_event.set()
        _call_in_main(app, app._stop)
        return True

    return False


def worker(app, token=None):
    state = _WorkerState(token)
    worker_gen = app.worker_generation
    screenshot = None
    screenshot_gray = None

    while not state.stop_event.is_set():
        if worker_gen != app.worker_generation:
            app.log("🔁 检测到新工作线程启动，旧线程自动退出")
            break

        is_normal_execution = True
        error_msg = ""

        try:
            main_config = _get_main_config(state)
            cfg = _read_common_config(main_config, "TemplateMatchConfig", "current_task_group")
            freq = cfg["freq"]
            max_consecutive_errors = cfg["max_consecutive_errors"]

            # 定时“始终”模式下，任务里的 stop 指令只结束本轮任务组，不终止工作线程
            round_end_only = cfg["enable_schedule"] and cfg["schedule_mode"] == "always"

            try:
                match_step = float(main_config["TemplateMatchConfig"].get("template_match_step", "0.05"))
                match_step = max(0.001, min(0.5, match_step))
            except ValueError:
                match_step = 0.05

            try:
                match_threshold = float(main_config["TemplateMatchConfig"].get("match_threshold", "0.9"))
                match_threshold = max(0.0, min(1.0, match_threshold))
            except ValueError:
                match_threshold = 0.9

            need_wait, is_normal_execution, error_msg = _wait_for_schedule(
                app, state, freq, cfg["start_time_str"], cfg["enable_schedule"], cfg["schedule_mode"],
            )

            if not need_wait:
                target_window = _resolve_target_window(app, state, cfg["target_window_title"])

                if not target_window:
                    is_normal_execution = False
                    error_msg = "未找到目标程序窗口（请检查配置的进程/标题关键词）"
                    _log_execution_error(app, state, error_msg, max_consecutive_errors)
                else:
                    try:
                        _log_target_window(app, target_window)

                        task_config, task_list = _load_task_config(
                            cfg["task_group"], TASKS_DIR, init_task_config, "ref_images",
                        )

                        task_error = False
                        state.stop_execution = False

                        while (state.current_task_index < len(task_list)
                               and not state.stop_execution and not state.stop_event.is_set()):
                            task_name = task_list[state.current_task_index]

                            screenshot, screenshot_gray, captured = _capture_task_screenshot(
                                app, state, target_window,
                                cfg["screenshot_mode"], cfg["adb_device_serial"],
                                task_name, max_consecutive_errors, to_gray=True,
                            )
                            if not captured:
                                is_normal_execution = False
                                error_msg = "窗口截图失败"
                                task_error = True
                                break

                            if state.stop_event.is_set():
                                state.stop_execution = True
                                break

                            try:
                                task = task_config[task_name]
                                ignore_occlusion = task.get("ignore_occlusion", False)

                                ref_images_list = task.get("ref_images", [])
                                if not ref_images_list:
                                    task_error = True
                                    error_msg = f"任务[{task_name}]：ref_images数组为空"
                                    app.log(f"⚠️ {error_msg}")
                                    break

                                matched_branch = None
                                matched_branch_idx = -1

                                if ignore_occlusion:
                                    matched_branch = ref_images_list[0]
                                    matched_branch_idx = 0
                                    app.log(f"✅ 任务[{task_name}]：配置了忽略遮挡，直接执行第一个分支")
                                else:
                                    for branch_idx, ref_branch in enumerate(ref_images_list):
                                        threshold = ref_branch.get("similarity_threshold", match_threshold)
                                        match_times = ref_branch.get("match_times", 1)
                                        match_times = match_times if match_times >= 1 else 1
                                        run_on_match = ref_branch.get("run_on_match", True)

                                        branch_key = f"{task_name}_branch{branch_idx}"
                                        if branch_key not in state.task_continuous_match:
                                            state.task_continuous_match[branch_key] = 0

                                        image_config = ref_branch["image"]
                                        is_match = False
                                        similarity = 0.0

                                        if isinstance(image_config, str):
                                            ref_path = os.path.join(REFS_DIR, image_config)
                                            match_result = template_match(screenshot_gray, ref_path, threshold, match_step=match_step)
                                            if len(match_result) == 2:
                                                is_match, similarity = match_result
                                            elif len(match_result) == 3:
                                                is_match, similarity, match_loc = match_result
                                            else:
                                                is_match = False
                                                similarity = 0.0
                                                app.log(f"⚠️ 任务[{task_name}]分支{branch_idx}：模板匹配返回值异常")
                                        elif isinstance(image_config, list) and len(image_config) >= 2:
                                            operator = image_config[0].lower()
                                            image_list = image_config[1:]

                                            if operator == "and":
                                                all_matched = True
                                                max_sim = 0.0
                                                unmatched_images = []
                                                for img_name in image_list:
                                                    img_ref_path = os.path.join(REFS_DIR, img_name)
                                                    match_result = template_match(screenshot_gray, img_ref_path, threshold, match_step=match_step)
                                                    if len(match_result) >= 2:
                                                        img_match, img_sim = match_result[0], match_result[1]
                                                        max_sim = max(max_sim, img_sim)
                                                        if not img_match:
                                                            all_matched = False
                                                            unmatched_images.append(f"{img_name}(相似度:{img_sim:.3f})")
                                                            break
                                                    else:
                                                        all_matched = False
                                                        unmatched_images.append(f"{img_name}(匹配失败)")
                                                        break
                                                is_match = all_matched
                                                similarity = max_sim
                                                if all_matched:
                                                    app.log(f"任务[{task_name}]分支{branch_idx}：AND逻辑匹配成功 | 所有图像均匹配")
                                                else:
                                                    app.log(f"任务[{task_name}]分支{branch_idx}：AND逻辑匹配失败 | 未匹配的图像: {', '.join(unmatched_images)}")

                                            elif operator == "or":
                                                any_matched = False
                                                max_sim = 0.0
                                                matched_images = []
                                                for img_name in image_list:
                                                    img_ref_path = os.path.join(REFS_DIR, img_name)
                                                    match_result = template_match(screenshot_gray, img_ref_path, threshold, match_step=match_step)
                                                    if len(match_result) >= 2:
                                                        img_match, img_sim = match_result[0], match_result[1]
                                                        max_sim = max(max_sim, img_sim)
                                                        if img_match:
                                                            any_matched = True
                                                            matched_images.append(f"{img_name}(相似度:{img_sim:.3f})")
                                                            break
                                                    else:
                                                        pass
                                                is_match = any_matched
                                                similarity = max_sim
                                                if any_matched:
                                                    app.log(f"任务[{task_name}]分支{branch_idx}：OR逻辑匹配成功 | 匹配的图像: {', '.join(matched_images)}")
                                                else:
                                                    app.log(f"任务[{task_name}]分支{branch_idx}：OR逻辑匹配失败 | 所有图像均未匹配")

                                            else:
                                                app.log(f"⚠️ 任务[{task_name}]分支{branch_idx}：未知逻辑运算符 '{operator}'，仅支持 'and' 和 'or'")
                                                is_match = False
                                                similarity = 0.0
                                        else:
                                            app.log(f"⚠️ 任务[{task_name}]分支{branch_idx}：无效的图像配置格式")
                                            is_match = False
                                            similarity = 0.0

                                        if run_on_match:
                                            if is_match:
                                                state.task_continuous_match[branch_key] += 1
                                            else:
                                                state.task_continuous_match[branch_key] = 0
                                        else:
                                            if not is_match:
                                                state.task_continuous_match[branch_key] += 1
                                            else:
                                                state.task_continuous_match[branch_key] = 0

                                        current_continuous = state.task_continuous_match[branch_key]
                                        match_type = "正向匹配" if run_on_match else "反向匹配"

                                        if isinstance(image_config, str):
                                            app.log(f"任务[{task_name}]分支{branch_idx}({image_config})：{match_type} | 相似度 {similarity:.3f} | 单次匹配: {is_match} | 连续满足次数: {current_continuous}/{match_times}")
                                        else:
                                            app.log(f"任务[{task_name}]分支{branch_idx}({image_config[0].upper()}逻辑)：{match_type} | 结果: {is_match} | 连续满足次数: {current_continuous}/{match_times}")

                                        if current_continuous >= match_times:
                                            matched_branch = ref_branch
                                            matched_branch_idx = branch_idx
                                            if run_on_match:
                                                app.log(f"✅ 任务[{task_name}]：分支{branch_idx}连续匹配成功，已选中此分支")
                                            else:
                                                app.log(f"✅ 任务[{task_name}]：分支{branch_idx}连续匹配失败（反向匹配），已选中此分支")
                                            break

                                    if matched_branch is None:
                                        app.log(f"任务[{task_name}]：所有分支均未达到匹配条件，下一周期将继续检查")
                                        break

                                app.log(f"任务[{task_name}]分支{matched_branch_idx}：开始执行{len(matched_branch.get('actions', []))}个动作...")

                                actions = matched_branch.get("actions", [])

                                state.stop_execution, jump_triggered, state.stop_source = _run_actions(
                                    app, state, target_window, task_name, actions, task_list,
                                    cfg["click_mode"], cfg["action_config"], state.stop_source,
                                    round_end_only=round_end_only,
                                )

                                state.task_continuous_match.clear()

                                if not jump_triggered and not state.stop_execution:
                                    state.current_task_index += 1

                            except Exception as e:
                                task_error = True
                                error_msg = f"任务[{task_name}]执行失败：{str(e)}"
                                app.log(f"⚠️ 任务执行错误：{error_msg}")
                                break

                        if task_error:
                            is_normal_execution = False
                            _log_execution_error(app, state, error_msg, max_consecutive_errors)

                        if (not task_error and not state.stop_execution
                                and state.current_task_index >= len(task_list)):
                            _mark_schedule_round_complete(app, state)
                        elif (not task_error and state.stop_execution
                                and state.stop_source == "stop_action"
                                and round_end_only):
                            # 定时“始终”模式：stop 指令结束本轮，继续等待下一个触发点
                            _mark_schedule_round_complete(app, state, ended_by_stop=True)
                            state.stop_execution = False
                            state.stop_source = ""
                    except Exception as e:
                        is_normal_execution = False
                        error_msg = f"窗口操作失败：{str(e)}"
                        _log_execution_error(app, state, error_msg, max_consecutive_errors)

            _record_loop_result(app, state, is_normal_execution)

            if _stop_after_consecutive_errors(app, state, max_consecutive_errors, "任务已停止"):
                break

            if not need_wait:
                state.stop_event.wait(timeout=freq)

        except Exception as e:
            if _handle_unexpected_error(app, state, str(e), max_consecutive_errors):
                break

            if state.stop_source == "stop_action":
                app.log("🛑 【指令停止】由stop动作指令触发，程序已停止")
            elif state.stop_event.is_set() and state.stop_source == "":
                app.log("🛑 【手动停止】用户手动触发，程序已停止")
            else:
                app.log("🛑 程序已停止")

            time.sleep(1.0)
        finally:
            try:
                del screenshot
            except Exception:
                pass
            try:
                del screenshot_gray
            except Exception:
                pass
            gc.collect()


def _bbox_in_region(bbox, rx, ry, rw, rh):
    """判断 OCR 识别框是否落在指定区域内（至少 50% 重叠）"""
    bx, by, bw, bh = bbox
    overlap_x = max(0, min(bx + bw, rx + rw) - max(bx, rx))
    overlap_y = max(0, min(by + bh, ry + rh) - max(by, ry))
    overlap_area = overlap_x * overlap_y
    bbox_area = bw * bh
    return bbox_area > 0 and overlap_area >= bbox_area * 0.5


def worker_ocr(app, token=None):
    state = _WorkerState(token)
    worker_gen = app.worker_generation
    screenshot = None

    ocr_engine = OCREngine()
    ocr_engine.configure(
        device=app.ocr_device,
        language=app.ocr_lang,
        confidence_threshold=app.ocr_conf,
        rapidocr_params=app.ocr_rapidocr_params,
    )

    while not state.stop_event.is_set():
        if worker_gen != app.worker_generation:
            app.log("🔁 检测到新工作线程启动，旧OCR线程自动退出")
            break

        is_normal_execution = True
        error_msg = ""

        try:
            main_config = _get_main_config(state)
            cfg = _read_common_config(main_config, "OCRConfig", "current_ocr_task")
            freq = cfg["freq"]
            max_consecutive_errors = cfg["max_consecutive_errors"]

            # 定时“始终”模式下，任务里的 stop 指令只结束本轮任务组，不终止工作线程
            round_end_only = cfg["enable_schedule"] and cfg["schedule_mode"] == "always"

            need_wait, is_normal_execution, error_msg = _wait_for_schedule(
                app, state, freq, cfg["start_time_str"], cfg["enable_schedule"], cfg["schedule_mode"],
            )

            if not need_wait:
                target_window = _resolve_target_window(app, state, cfg["target_window_title"])

                if not target_window:
                    is_normal_execution = False
                    error_msg = "未找到目标程序窗口（请检查配置的进程/标题关键词）"
                    _log_execution_error(app, state, error_msg, max_consecutive_errors)
                else:
                    try:
                        _log_target_window(app, target_window)

                        task_config, task_list = _load_task_config(
                            cfg["task_group"], TASK_OCR_DIR, init_ocr_task_config, "targets",
                        )

                        task_error = False
                        state.stop_execution = False

                        while (state.current_task_index < len(task_list)
                               and not state.stop_execution and not state.stop_event.is_set()):
                            task_name = task_list[state.current_task_index]

                            screenshot, _, captured = _capture_task_screenshot(
                                app, state, target_window,
                                cfg["screenshot_mode"], cfg["adb_device_serial"],
                                task_name, max_consecutive_errors, to_gray=False,
                            )
                            if not captured:
                                is_normal_execution = False
                                error_msg = "窗口截图失败"
                                task_error = True
                                break

                            if state.stop_event.is_set():
                                state.stop_execution = True
                                break

                            try:
                                task = task_config[task_name]

                                # 任务级 OCR 设置：只在设置内容变化时重新应用，
                                # 避免每轮调用 configure(language=...) 触发模型重载
                                if "ocr_settings" in task:
                                    settings_snapshot = task.get("ocr_settings") or {}
                                    settings_key = json.dumps(
                                        settings_snapshot, sort_keys=True,
                                        ensure_ascii=False, default=str,
                                    )
                                    if settings_key != state.ocr_settings_key:
                                        try:
                                            ocr_engine.apply_ocr_settings(task)
                                            state.ocr_settings_key = settings_key
                                        except Exception as e:
                                            app.log(f"⚠️ 任务[{task_name}]应用OCR设置失败：{e}")

                                targets = task.get("targets", [])
                                if not targets:
                                    task_error = True
                                    error_msg = f"任务[{task_name}]：targets数组为空"
                                    app.log(f"⚠️ {error_msg}")
                                    break

                                matched_target = None
                                matched_target_idx = -1

                                ignore_occlusion = task.get("ignore_occlusion", False)

                                # —— 预处理 + OCR 只做一次（所有 target 共享）——
                                processed_full = None
                                ocr_full_results = []

                                if not ignore_occlusion:
                                    if not ocr_engine.is_ready():
                                        app.log("⏳ 正在加载 OCR 模型（首次较慢），请稍候...")
                                    # 模型在后台线程加载，等待期间可被停止令牌打断；
                                    # 若等待/识别期间收到停止请求，本轮直接结束，不再做匹配/动作
                                    if not ocr_engine.ensure_ready(stop_event=state.stop_event):
                                        state.stop_execution = True
                                        break
                                    if state.stop_event.is_set():
                                        state.stop_execution = True
                                        break
                                    processed_full = ocr_engine._preprocess_image(screenshot)
                                    ocr_full_results = ocr_engine.recognize_preprocessed(processed_full)
                                    if state.stop_event.is_set():
                                        state.stop_execution = True
                                        break

                                for target_idx, target in enumerate(targets):
                                    if ignore_occlusion:
                                        matched_target = target
                                        matched_target_idx = target_idx
                                        app.log(f"✅ 任务[{task_name}]：配置了忽略遮挡，直接执行第一个分支")
                                        break

                                    target_text_config = target.get("text", "")
                                    if not target_text_config:
                                        app.log(f"⚠️ 任务[{task_name}]目标{target_idx}：text为空，跳过")
                                        continue

                                    match_mode = target.get("match_mode", "contains")
                                    match_times = target.get("match_times", 1)
                                    match_times = match_times if match_times >= 1 else 1
                                    reverse_match = target.get("reverse_match", False)

                                    target_key = f"ocr_{task_name}_target{target_idx}"
                                    if target_key not in state.task_continuous_match:
                                        state.task_continuous_match[target_key] = 0

                                    # 从共享的 OCR 结果中按 region 过滤文字
                                    region = target.get("region", None)
                                    if region is not None:
                                        rx, ry, rw, rh = region
                                        ocr_texts = [
                                            r["text"] for r in ocr_full_results
                                            if _bbox_in_region(r["bbox"], rx, ry, rw, rh)
                                        ]
                                    else:
                                        ocr_texts = [r["text"] for r in ocr_full_results]

                                    # ---- 支持单文本 / AND逻辑 / OR逻辑 ----
                                    is_match = False
                                    text_desc = ""

                                    if isinstance(target_text_config, str):
                                        text_desc = f"'{target_text_config}'"
                                        is_match = ocr_engine._match_text(ocr_texts, target_text_config, match_mode)

                                    elif isinstance(target_text_config, list) and len(target_text_config) >= 2:
                                        operator = target_text_config[0].lower()
                                        text_list = target_text_config[1:]

                                        if operator == "and":
                                            all_matched = True
                                            unmatched_texts = []
                                            for t_text in text_list:
                                                if not ocr_engine._match_text(ocr_texts, t_text, match_mode):
                                                    all_matched = False
                                                    unmatched_texts.append(f"'{t_text}'")
                                                    break
                                            is_match = all_matched
                                            text_desc = f"AND: [{', '.join(repr(t) for t in text_list)}]"
                                            if all_matched:
                                                app.log(f"任务[{task_name}]目标{target_idx}：AND逻辑匹配成功 | 所有文字均匹配")
                                            else:
                                                app.log(f"任务[{task_name}]目标{target_idx}：AND逻辑匹配失败 | 未匹配的文字: {', '.join(unmatched_texts)}")

                                        elif operator == "or":
                                            any_matched = False
                                            matched_text_item = None
                                            for t_text in text_list:
                                                if ocr_engine._match_text(ocr_texts, t_text, match_mode):
                                                    any_matched = True
                                                    matched_text_item = f"'{t_text}'"
                                                    break
                                            is_match = any_matched
                                            text_desc = f"OR: [{', '.join(repr(t) for t in text_list)}]"
                                            if any_matched:
                                                app.log(f"任务[{task_name}]目标{target_idx}：OR逻辑匹配成功 | 匹配的文字: {matched_text_item}")
                                            else:
                                                app.log(f"任务[{task_name}]目标{target_idx}：OR逻辑匹配失败 | 所有文字均未匹配")

                                        else:
                                            app.log(f"⚠️ 任务[{task_name}]目标{target_idx}：未知逻辑运算符 '{operator}'，仅支持 'and' 和 'or'")
                                            is_match = False
                                            text_desc = f"UNKNOWN: [{', '.join(repr(t) for t in text_list)}]"
                                    else:
                                        app.log(f"⚠️ 任务[{task_name}]目标{target_idx}：无效的text配置格式")
                                        is_match = False
                                        text_desc = str(target_text_config)

                                    effective_match = (not reverse_match and is_match) or (reverse_match and not is_match)

                                    if effective_match:
                                        state.task_continuous_match[target_key] += 1
                                    else:
                                        state.task_continuous_match[target_key] = 0

                                    current_continuous = state.task_continuous_match[target_key]
                                    match_type = "正向匹配" if not reverse_match else "反向匹配"
                                    region_desc = f"区域{region}" if region else "全图"

                                    if isinstance(target_text_config, str):
                                        app.log(f"任务[{task_name}]目标{target_idx}('{target_text_config}')：{match_type} | {region_desc} | 模式:{match_mode} | 当前匹配:{is_match} | 连续满足次数:{current_continuous}/{match_times}")
                                    else:
                                        app.log(f"任务[{task_name}]目标{target_idx}({text_desc})：{match_type} | {region_desc} | 模式:{match_mode} | 结果:{is_match} | 连续满足次数:{current_continuous}/{match_times}")

                                    if current_continuous >= match_times:
                                        matched_target = target
                                        matched_target_idx = target_idx
                                        matched_desc = target.get("desc", text_desc.strip("'"))
                                        if not reverse_match:
                                            app.log(f"✅ 任务[{task_name}]：目标{target_idx}('{matched_desc}')连续匹配成功，已选中")
                                        else:
                                            app.log(f"✅ 任务[{task_name}]：目标{target_idx}('{matched_desc}')连续匹配失败（反向匹配），已选中")
                                        break

                                if matched_target is None:
                                    app.log(f"任务[{task_name}]：所有文字目标均未达到匹配条件，下一周期将继续检查")
                                    break

                                matched_desc = matched_target.get("desc", str(matched_target_idx))
                                app.log(f"任务[{task_name}]目标{matched_target_idx}('{matched_desc}')：开始执行{len(matched_target.get('actions', []))}个动作...")

                                actions = matched_target.get("actions", [])

                                state.stop_execution, jump_triggered, state.stop_source = _run_actions(
                                    app, state, target_window, task_name, actions, task_list,
                                    cfg["click_mode"], cfg["action_config"], state.stop_source,
                                    round_end_only=round_end_only,
                                )

                                state.task_continuous_match.clear()

                                if not jump_triggered and not state.stop_execution:
                                    state.current_task_index += 1

                            except Exception as e:
                                task_error = True
                                error_msg = f"任务[{task_name}]执行失败：{str(e)}"
                                app.log(f"⚠️ 任务执行错误：{error_msg}")
                                break

                        if task_error:
                            is_normal_execution = False
                            _log_execution_error(app, state, error_msg, max_consecutive_errors)

                        if (not task_error and not state.stop_execution
                                and state.current_task_index >= len(task_list)):
                            _mark_schedule_round_complete(app, state)
                        elif (not task_error and state.stop_execution
                                and state.stop_source == "stop_action"
                                and round_end_only):
                            # 定时“始终”模式：stop 指令结束本轮，继续等待下一个触发点
                            _mark_schedule_round_complete(app, state, ended_by_stop=True)
                            state.stop_execution = False
                            state.stop_source = ""
                    except Exception as e:
                        is_normal_execution = False
                        error_msg = f"窗口操作失败：{str(e)}"
                        _log_execution_error(app, state, error_msg, max_consecutive_errors)

            _record_loop_result(app, state, is_normal_execution)

            if _stop_after_consecutive_errors(app, state, max_consecutive_errors, "OCR任务已停止"):
                break

            if not need_wait:
                state.stop_event.wait(timeout=freq)

        except Exception as e:
            if _handle_unexpected_error(app, state, str(e), max_consecutive_errors):
                break

    if state.stop_source == "stop_action":
        app.log("🛑 【指令停止】由stop动作指令触发，OCR程序已停止")
    elif state.stop_event.is_set() and state.stop_source == "":
        app.log("🛑 【手动停止】用户手动触发，OCR程序已停止")
    else:
        app.log("🛑 OCR程序已停止")

    time.sleep(1.0)
    try:
        del screenshot
    except Exception:
        pass
    try:
        del ocr_engine
    except Exception:
        pass
    # 模型由模块级缓存持有，任务停止时不再卸载（留给关窗 / 切换设备时释放），
    # 避免频繁启停任务反复重载模型
    gc.collect()
