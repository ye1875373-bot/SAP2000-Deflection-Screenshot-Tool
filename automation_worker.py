# -*- coding: utf-8 -*-
"""
自动化执行核心工作线程模块。
通过 PySide6 QThread 在后台执行鼠标键盘操作、截图与 OCR，支持全局急停、实时日志与进度汇报。
"""

import os
import sys
import time
import ctypes
from datetime import datetime
from typing import Any, Dict, List, Optional

try:
    import win32gui
    import win32con
    import win32api
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

import pandas as pd
import numpy as np
import pyautogui
from PIL import ImageGrab
from screen_capture_helper import capture_screen_region
from PySide6.QtCore import QObject, QThread, Signal

# 导入内部引擎
from ocr_engine import get_ocr_engine

# 开启 PyAutoGUI 安全故障保护（可由配置动态控制）
pyautogui.PAUSE = 0.05

from window_helper import (
    find_diagram_window,
    find_sap2000_main_window,
    close_diagram_window,
    send_silent_click,
    send_silent_key,
    send_window_message_click,
    activate_sap2000_window,
    ensure_desktop_access
)
from diagram_detector import find_frame_screen_pos


class AutomationSignals(QObject):
    """自动化运行信号"""
    started = Signal()
    countdown_tick = Signal(int)             # 倒计时秒数 3, 2, 1
    log_message = Signal(str, str)           # 时间戳, 文本
    progress_updated = Signal(int, int)      # 当前步骤, 总步骤
    item_completed = Signal(dict)            # 单个采集项完成记录
    finished = Signal(str, str)              # 运行结束 (excel路径, 消息)
    stopped = Signal(str)                    # 中途停止消息
    error_occurred = Signal(str)             # 异常错误消息


class AutomationWorker(QThread):
    """自动化执行工作线程"""

    def __init__(self, config: Dict[str, Any]):
        super().__init__()
        self.config = config
        self.signals = AutomationSignals()
        self._is_running = False
        self._is_paused = False
        self.results: List[Dict[str, Any]] = []

    def stop(self):
        """停止运行"""
        self._is_running = False

    def _sleep_with_cancel_check(self, duration: float) -> bool:
        """分片睡眠，每 25ms 检查一次是否取消或用户按下全局急停键 F10"""
        start = time.time()
        while time.time() - start < duration:
            if not self._is_running:
                return False
            try:
                import win32api, win32con
                if win32api.GetAsyncKeyState(win32con.VK_F10) & 0x8000:
                    self.log("\n⚠️ [全局急停] 检测到用户按下全局急停键 F10！立即安全终止任务...")
                    self._is_running = False
                    return False
            except Exception:
                pass
            time.sleep(0.025)
        return True

    def log(self, text: str):
        """记录日志并向界面发送"""
        now_str = datetime.now().strftime("%H:%M:%S")
        try:
            print(f"[{now_str}] {text}")
        except Exception:
            try:
                enc = sys.stdout.encoding or "gbk"
                safe_txt = text.encode(enc, errors="replace").decode(enc, errors="replace")
                print(f"[{now_str}] {safe_txt}")
            except Exception:
                pass
        self.signals.log_message.emit(now_str, text)

    def run(self):
        ensure_desktop_access()
        self._is_running = True
        self.results.clear()
        pyautogui.FAILSAFE = bool(self.config.get("enable_failsafe", True))

        try:
            # 1. 校验必要配置
            case_pos = self.config.get("case_pos")
            if not case_pos:
                self.signals.error_occurred.emit("未录入【工况位置】坐标，请先在界面上点击录入！")
                return

            deflection_region = self.config.get("deflection_region")
            if not deflection_region:
                self.signals.error_occurred.emit("未框选【挠度图区域】，请先在界面上框选！")
                return

            ocr_region = self.config.get("ocr_region")
            if not ocr_region:
                self.signals.error_occurred.emit("未框选【OCR数值区域】，请先在界面上框选！")
                return

            close_btn_pos = self.config.get("close_btn_pos")

            components = [c for c in self.config.get("components", []) if c.get("enabled", True)]
            if not components:
                self.signals.error_occurred.emit("构件列表中没有已启用的构件！")
                return

            # 校验构件是否有有效识别目标 (ID 优先，或录入了屏幕坐标)
            valid_components = [c for c in components if c.get("frame_id") or c.get("pos")]
            if not valid_components:
                self.signals.error_occurred.emit("已启用的构件均未指定【杆件ID】且未录入【屏幕坐标】，请至少指定杆件编号或录入坐标！")
                return

            case_count = int(self.config.get("case_count", 8))
            if case_count < 1:
                self.signals.error_occurred.emit("工况数量必须大于等于1！")
                return

            tab_count = int(self.config.get("tab_count", 10))
            delays = self.config.get("delays", {})
            window_open_delay = float(delays.get("window_open", 1.0))
            key_interval = float(delays.get("key_interval", 0.06))
            mode_switch_delay = float(delays.get("mode_switch", 0.35))
            case_switch_delay = float(delays.get("case_switch", 0.45))
            window_close_delay = float(delays.get("window_close", 0.5))

            # 2. 准备输出目录
            timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_output = self.config.get("output_dir", "output")
            task_dir = os.path.join(base_output, f"task_{timestamp_str}")
            img_dir = os.path.join(task_dir, "images")
            os.makedirs(img_dir, exist_ok=True)

            self.signals.started.emit()
            self.log(f"任务初始化完成，结果将保存至: {task_dir}")
            self.log(f"待处理构件数: {len(valid_components)}，每构件工况数: {case_count}，总切换次数/构件: {case_count - 1}")

            # 3. 启动前倒计时（给用户切换到 SAP2000 的时间）
            countdown_sec = int(delays.get("countdown", 3))
            for sec in range(countdown_sec, 0, -1):
                if not self._is_running:
                    self.signals.stopped.emit("任务在倒计时阶段被取消")
                    return
                self.signals.countdown_tick.emit(sec)
                self.log(f"自动化即将开始... 倒计时 {sec} 秒 (按 F10 可随时紧急停止)")
                time.sleep(1.0)

            self.signals.countdown_tick.emit(0)
            silent_mode = bool(self.config.get("silent_mode", True))
            if silent_mode:
                self.log(">>> [静默后台模式] 已启用！点击与按键无感执行，不抢占物理鼠标光标 <<<")
            else:
                self.log(">>> 自动化开始执行！请勿移动鼠标 <<<")

            enable_fs = bool(self.config.get("enable_failsafe", True))
            pyautogui.FAILSAFE = False
            # 安全校验：若鼠标当前恰好停在屏幕四角(0,0)，先安全平滑移出避免误触 FailSafe
            try:
                mx, my = pyautogui.position()
                sw, sh = pyautogui.size()
                if mx <= 4 or my <= 4 or mx >= sw - 4 or my >= sh - 4:
                    pyautogui.moveTo(sw // 2, sw // 2, duration=0.1)
            except Exception:
                pass
            pyautogui.FAILSAFE = enable_fs

            total_steps = len(valid_components) * case_count
            current_step = 0
            ocr_engine = get_ocr_engine()

            # 4. 遍历每个构件
            for comp_idx, comp in enumerate(valid_components, 1):
                if not self._is_running:
                    break

                comp_name = comp.get("name", f"构件_{comp_idx}")
                frame_id = str(comp.get("frame_id", "") or "").strip()
                comp_pos = comp.get("pos")
                display_mode = comp.get("display_mode", "相对于两端")

                self.log(f"\n==========================================")
                self.log(f"[{comp_idx}/{len(valid_components)}] 开始处理构件: 【{comp_name}】")
                if frame_id:
                    self.log(f"目标杆件ID: 【{frame_id}】，显示模式: 【{display_mode}】")
                else:
                    self.log(f"目标显示模式: 【{display_mode}】，未指定ID (将使用录入坐标)")

                # 4.1 确定构件的右键点击位置 (优先使用交互录入/精确坐标，防止文字重叠干扰)
                target_pos = comp_pos
                target_method = ""

                if target_pos:
                    target_method = f"交互录入坐标 (X={target_pos[0]}, Y={target_pos[1]})"
                    self.log(f"  [精确坐标] 采用录入构件坐标: {target_pos}")
                elif frame_id:
                    # 仅在未录入坐标时才尝试视口标签识别
                    self.log(f"  [备用识别] 构件未录入坐标，尝试视口扫描构件编号【{frame_id}】...")
                    pos_by_id = find_frame_screen_pos(frame_id)
                    if pos_by_id:
                        target_pos = pos_by_id
                        target_method = f"视口构件编号【{frame_id}】"
                        self.log(f"  [OK] 成功匹配构件【{frame_id}】视口坐标: X={target_pos[0]}, Y={target_pos[1]}")
                    else:
                        self.log(f"  [提示] 视口中未识别到杆件【{frame_id}】...")

                if not target_pos:
                    self.log(f"  [跳过] 构件【{comp_name}】未录入坐标且未能识别位置，已跳过！")
                    continue

                # 4.2 执行右键点击构件
                sap_win = find_sap2000_main_window()
                sap_hwnd = sap_win[0] if sap_win else 0

                # 确保 SAP2000 窗口非最小化状态
                if sap_hwnd and HAS_WIN32:
                    try:
                        if ctypes.windll.user32.IsIconic(sap_hwnd):
                            self.log("检测到 SAP2000 主窗口处于最小化，自动恢复显示以保证视口正常渲染...")
                            ctypes.windll.user32.ShowWindow(sap_hwnd, 9)  # SW_RESTORE
                            time.sleep(0.3)
                    except Exception:
                        pass

                # 记录用户当前操作的前台窗口，以便静默模式下保持用户焦点不被夺取
                orig_fg_hwnd = win32gui.GetForegroundWindow() if HAS_WIN32 else 0

                if silent_mode:
                    send_silent_click(sap_hwnd, target_pos[0], target_pos[1], "right")
                    self.log(f"已静默右键点击构件位置 ({target_method})，等待内力图弹窗 ({window_open_delay:.1f}s)...")
                else:
                    pyautogui.moveTo(target_pos[0], target_pos[1], duration=0.25)
                    time.sleep(0.08)
                    pyautogui.rightClick()
                    self.log(f"已右键点击构件位置 ({target_method})，等待内力图窗口弹出 ({window_open_delay:.1f}s)...")

                if not self._sleep_with_cancel_check(window_open_delay):
                    break

                # 4.1.1 动态检测框架内力图弹窗并进行自适应相对锚定
                diag_win = find_diagram_window()
                if not diag_win and sap_hwnd and HAS_WIN32:
                    # 若首次静默点击未弹出，快速激活重试一次
                    activate_sap2000_window(sap_hwnd)
                    time.sleep(0.08)
                    send_silent_click(sap_hwnd, target_pos[0], target_pos[1], "right")
                    self._sleep_with_cancel_check(0.5)
                    diag_win = find_diagram_window()

                is_sim = "test_output" in self.config.get("output_dir", "") or self.config.get("simulation_mode", False)
                if not diag_win and not is_sim:
                    self.log(f"  ⚠️ [安全跳过] 未能成功弹出构件【{comp_name}】的内力图窗口 (请确认构件在 SAP2000 视口中可见)，已安全跳过，绝不干扰桌面！")
                    if silent_mode and orig_fg_hwnd:
                        try:
                            ctypes.windll.user32.SetForegroundWindow(orig_fg_hwnd)
                        except Exception:
                            pass
                    continue

                cur_deflection_region = list(deflection_region)
                cur_ocr_region = list(ocr_region)
                cur_case_pos = list(case_pos)
                cur_close_btn_pos = list(close_btn_pos) if close_btn_pos else None
                diag_hwnd = diag_win[0] if diag_win else 0

                if diag_win:
                    hwnd, (win_x, win_y, win_w, win_h) = diag_win
                    self.log(f"  [智能锚定] 成功捕获'框架内力图'弹窗 (HWND: {hwnd}, 位置: X={win_x}, Y={win_y}, 尺寸: {win_w}×{win_h})")
                    rel_deflection = self.config.get("rel_deflection_region")
                    rel_ocr = self.config.get("rel_ocr_region")
                    rel_case = self.config.get("rel_case_pos")
                    rel_close = self.config.get("rel_close_pos")

                    if rel_deflection:
                        cur_deflection_region = [win_x + rel_deflection[0], win_y + rel_deflection[1], rel_deflection[2], rel_deflection[3]]
                    else:
                        cur_deflection_region = [win_x + int(win_w * 0.028), win_y + int(win_h * 0.728), int(win_w * 0.940), int(win_h * 0.195)]

                    if rel_ocr:
                        cur_ocr_region = [win_x + rel_ocr[0], win_y + rel_ocr[1], rel_ocr[2], rel_ocr[3]]
                    else:
                        cur_ocr_region = [win_x + int(win_w * 0.738), win_y + int(win_h * 0.790), int(win_w * 0.160), 26]

                    if rel_case:
                        cur_case_pos = [win_x + rel_case[0], win_y + rel_case[1]]
                    else:
                        cur_case_pos = [win_x + int(win_w * 0.285), win_y + int(win_h * 0.095)]

                    if rel_close:
                        cur_close_btn_pos = [win_x + rel_close[0], win_y + rel_close[1]]
                    else:
                        cur_close_btn_pos = [win_x + int(win_w * 0.50), win_y + int(win_h * 0.935)]

                    self.log(f"  [智能锚定] 坐标已自适应对齐: 挠度截图={cur_deflection_region}, OCR区域={cur_ocr_region}, 工况={cur_case_pos}")

                    # 静默防干扰：若用户正在操作其他窗口，立即将焦点交还给用户的当前窗口！
                    if silent_mode and orig_fg_hwnd and orig_fg_hwnd != sap_hwnd and orig_fg_hwnd != diag_hwnd:
                        try:
                            ctypes.windll.user32.SetForegroundWindow(orig_fg_hwnd)
                        except Exception:
                            pass
                else:
                    self.log("  [仿真模式] 未检索到弹窗句柄，将使用当前录入的绝对测试坐标")

                # 4.2 确保内力图弹窗处于前台激活状态
                if diag_hwnd and HAS_WIN32:
                    try:
                        ctypes.windll.user32.SetForegroundWindow(diag_hwnd)
                        time.sleep(0.1)
                    except Exception:
                        pass

                # 4.2 切换挠度显示模式 (Tab 10次 -> 相对于两端，方向左1次 相对最小值，方向左2次 绝对)
                self.log(f"正在切换挠度显示模式至【{display_mode}】(Tab {tab_count} 次)...")
                for _ in range(tab_count):
                    if not self._is_running:
                        break
                    pyautogui.press('tab')
                    time.sleep(key_interval)

                if display_mode == "相对于两端":
                    self.log("当前为默认【相对于两端】，保持选中")
                elif display_mode == "相对最小值":
                    self.log("按方向左键 1 次 -> 切换到【相对最小值】")
                    pyautogui.press('left')
                elif display_mode in ("绝对", "绝对值"):
                    self.log("按方向左键 2 次 -> 切换到【绝对】")
                    pyautogui.press('left')
                    time.sleep(0.05)
                    pyautogui.press('left')

                if not self._sleep_with_cancel_check(mode_switch_delay):
                    break

                # 4.3 工况循环：截图、OCR 与切换工况
                for k in range(1, case_count + 1):
                    if not self._is_running:
                        break

                    current_step += 1
                    self.signals.progress_updated.emit(current_step, total_steps)
                    self.log(f"正在处理【{comp_name}】工况 {k}/{case_count}...")

                    # 等待图形完全渲染稳定
                    if not self._sleep_with_cancel_check(0.25):
                        break

                    # 4.3.1 截取挠度图 (基于自适应锚定区域)
                    dx, dy, dw, dh = cur_deflection_region
                    deflection_img = capture_screen_region(dx, dy, dw, dh)
                    img_filename = f"{comp_idx:02d}_{comp_name}_工况{k}_{display_mode}.png"
                    safe_filename = "".join([c for c in img_filename if c not in r'\/:*?"<>|'])
                    img_path = os.path.join(img_dir, safe_filename)
                    deflection_img.save(img_path, format="PNG")

                    # 4.3.2 截取 OCR 区域并识别 (基于自适应锚定区域)
                    ox, oy, ow, oh = cur_ocr_region
                    ocr_img = capture_screen_region(ox, oy, ow, oh)
                    ocr_res = ocr_engine.recognize(ocr_img)

                    deflection_value_str = ocr_res.get("value_str", "")
                    deflection_value_float = ocr_res.get("value_float")
                    unit = ocr_res.get("unit", "mm")
                    raw_text = ocr_res.get("raw_text", "").replace("\n", " | ")

                    self.log(f"  ├─ 挠度图截图已保存: {safe_filename} (裁剪区: {dx},{dy} {dw}×{dh})")
                    self.log(f"  └─ OCR识别挠度值: {deflection_value_str} {unit} (原始文本: '{raw_text}')")

                    # 记录结果
                    item_data = {
                        "序号": len(self.results) + 1,
                        "构件名称": comp_name,
                        "工况序号": k,
                        "显示模式": display_mode,
                        "挠度值(mm)": deflection_value_float if deflection_value_float is not None else deflection_value_str,
                        "单位": unit,
                        "OCR原始文本": raw_text,
                        "截图文件名": safe_filename,
                        "截图完整路径": os.path.abspath(img_path),
                        "采集时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                    self.results.append(item_data)
                    self.signals.item_completed.emit(item_data)

                    # 4.3.3 如果未到最后一个工况，执行工况切换
                    if k < case_count:
                        if not self._is_running:
                            break
                        switch_method = self.config.get("case_switch_method", "right")
                        self.log(f"  >> 正在切换到下一工况 (目标: 工况 {k+1}/{case_count})...")
                        ok = self._execute_case_switch(
                            diag_hwnd=diag_hwnd,
                            case_pos=cur_case_pos,
                            silent_mode=silent_mode,
                            method=switch_method,
                            case_idx=k
                        )
                        if not ok and not self._is_running:
                            break

                        if not self._sleep_with_cancel_check(case_switch_delay):
                            break

                # 4.4 该构件全部工况处理完毕，关闭内力图窗口
                if not self._is_running:
                    break

                self.log(f"【{comp_name}】全部 {case_count} 个工况采集完毕，正在关闭窗口...")
                close_method = self.config.get("close_method", "enter")

                if diag_hwnd and HAS_WIN32:
                    try:
                        ctypes.windll.user32.SetForegroundWindow(diag_hwnd)
                        time.sleep(0.06)
                    except Exception:
                        pass

                if close_method in ("click", "both") and cur_close_btn_pos:
                    pyautogui.moveTo(cur_close_btn_pos[0], cur_close_btn_pos[1], duration=0.15)
                    time.sleep(0.05)
                    pyautogui.click()
                    time.sleep(0.08)
                else:
                    pyautogui.press('enter')

                if not self._sleep_with_cancel_check(window_close_delay):
                    break

            # 5. 循环结束，导出统计表格
            excel_path = self._save_results_to_excel(task_dir)
            if self._is_running:
                finish_msg = f"全部完成！共采集 {len(self.results)} 条数据及截图。"
                self.log(f"\n==========================================")
                self.log(finish_msg)
                self.log(f"结果 Excel 文件: {excel_path}")
                self.signals.finished.emit(excel_path, finish_msg)
            else:
                self.signals.stopped.emit(f"任务已停止，已采集 {len(self.results)} 条数据已保存至 Excel。")

        except pyautogui.FailSafeException:
            msg = "检测到鼠标移动至屏幕角落，安全急停已触发！已采集数据已自动导出保存。"
            self.log(f"\n[安全急停] {msg}")
            excel_path = self._save_results_to_excel(task_dir)
            self.signals.stopped.emit(msg)

        except Exception as e:
            err_msg = f"运行过程中出现异常: {str(e)}"
            self.log(f"[ERROR] {err_msg}")
            import traceback
            self.log(traceback.format_exc())

    def _execute_case_switch(self, diag_hwnd: int, case_pos: List[int], silent_mode: bool, method: str = "right", case_idx: int = 1) -> bool:
        """
        高可靠工况切换执行器：
        1. 前置激活内力图弹窗，夺回焦点
        2. 获取工况物理屏幕坐标 (严格保证用户手动标定或自动识别的 cx, cy 绝不被覆盖)
        3. 执行工况切换按键 (向右键 Right 或 向下键 Down，严禁发送回车以防误关闭弹窗)
        4. 图像变化验证 + Fallback 自动救活：若图像未变，自动尝试备用切换方案
        """
        cx, cy = case_pos[0], case_pos[1]
        user32 = ctypes.windll.user32 if HAS_WIN32 else None

        # 1. 确保弹窗为前台激活窗口
        if diag_hwnd and HAS_WIN32:
            try:
                user32.ShowWindow(diag_hwnd, 9)
                user32.SetForegroundWindow(diag_hwnd)
                time.sleep(0.05)
            except Exception:
                pass

        # 截取切换前的 ComboBox 区域用于变化比对
        box_w, box_h = 70, 20
        box_x = max(0, cx - 35)
        box_y = max(0, cy - 10)
        img_before = capture_screen_region(box_x, box_y, box_w, box_h)
        arr_before = np.array(img_before)

        # 动态探测 ComboBox 子控件 (仅用于静默模式 Win32 PostMessage，不破坏用户手动坐标 cx, cy)
        cb_hwnd = None
        if diag_hwnd and HAS_WIN32:
            try:
                cb_candidates = []
                def _find_cb(h, _):
                    cls = win32gui.GetClassName(h)
                    rect = win32gui.GetWindowRect(h)
                    if 'ComboBox' in cls:
                        cb_candidates.append((rect[1], h, rect))
                    return True
                win32gui.EnumChildWindows(diag_hwnd, _find_cb, None)
                if cb_candidates:
                    cb_candidates.sort(key=lambda item: item[0])
                    cb_hwnd = cb_candidates[0][1]
            except Exception:
                pass

        orig_pt = None
        if silent_mode and user32:
            pt = (ctypes.c_long * 2)()
            user32.GetCursorPos(pt)
            orig_pt = (pt[0], pt[1])

        # 2. 发送切换动作 (双击选中文本 -> 按方向键向右/向下，绝不按回车)
        def do_switch_action(act: str):
            if silent_mode and cb_hwnd:
                if act in ("down", "scroll_down"):
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYDOWN, win32con.VK_DOWN, 0)
                    time.sleep(0.04)
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYUP, win32con.VK_DOWN, 0)
                elif act == "right":
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYDOWN, win32con.VK_RIGHT, 0)
                    time.sleep(0.04)
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYUP, win32con.VK_RIGHT, 0)
                else:
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYDOWN, win32con.VK_RIGHT, 0)
                    time.sleep(0.04)
                    win32gui.PostMessage(cb_hwnd, win32con.WM_KEYUP, win32con.VK_RIGHT, 0)
            else:
                pyautogui.moveTo(cx, cy, duration=0.15)
                time.sleep(0.05)
                pyautogui.doubleClick()
                time.sleep(0.08)
                if act == "right":
                    pyautogui.press('right')
                elif act == "scroll_down":
                    pyautogui.scroll(-1)
                else:
                    pyautogui.press('down')

        do_switch_action(method)
        time.sleep(0.15)

        # 3. 验证画面是否成功切换
        img_after = capture_screen_region(box_x, box_y, box_w, box_h)
        arr_after = np.array(img_after)
        diff = np.mean(np.abs(arr_before.astype(float) - arr_after.astype(float)))

        if diff < 1.0:
            alt_method = "down" if method == "right" else "right"
            self.log(f"  [智能兼容] 检测到工况下拉框未响应按键，启用备用方案 ({alt_method})...")
            do_switch_action(alt_method)
            time.sleep(0.15)
        else:
            self.log(f"  [OK] 工况切换指令生效 (方法: {method})")

        # 4. 静默模式下平滑归还用户物理鼠标原位
        if silent_mode and orig_pt and user32:
            user32.SetCursorPos(orig_pt[0], orig_pt[1])

        return True

    def _save_results_to_excel(self, task_dir: str) -> str:
        """将数据保存为 Excel 和 CSV 文件"""
        if not self.results:
            return ""

        df = pd.DataFrame(self.results)
        excel_path = os.path.join(task_dir, "挠度提取汇总表.xlsx")
        csv_path = os.path.join(task_dir, "挠度提取汇总表.csv")

        try:
            # 导出 Excel
            with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="挠度统计")
            # 同时备份 CSV (带 UTF-8 BOM 防止乱码)
            df.to_csv(csv_path, index=False, encoding="utf-8-sig")
            return os.path.abspath(excel_path)
        except Exception as e:
            self.log(f"保存 Excel 出错: {e}，尝试仅保存 CSV...")
            df.to_csv(csv_path, index=False, encoding="utf-8-sig")
            return os.path.abspath(csv_path)
