# -*- coding: utf-8 -*-
"""
SAP2000 弹窗窗口定位与智能坐标校准辅助模块。
用于自动发现“框架内力图”弹窗，提供绝对坐标与相对坐标的无缝换算，彻底杜绝截图偏离。
支持交互式录入杆件提取ID、静默后台点击与按键分发。
"""

import sys
import os
import re
import time
import ctypes
from ctypes import wintypes
from typing import Optional, Tuple, Dict, Any, List

try:
    import win32gui
    import win32process
    import win32con
    import win32api
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


def ensure_desktop_access():
    """确保当前调用线程已关联至当前交互式输入桌面，避免出现 1400 窗口句柄无效或枚举被阻断"""
    try:
        user32 = ctypes.windll.user32
        hdesk = user32.OpenInputDesktop(0, False, 0x0100)
        if hdesk:
            user32.SetThreadDesktop(hdesk)
            user32.CloseDesktop(hdesk)
    except Exception:
        pass


def get_process_image_name(pid: int) -> str:
    """获取指定 PID 的完整可执行文件路径"""
    try:
        kernel32 = ctypes.windll.kernel32
        h = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return ""
        buf = ctypes.create_unicode_buffer(512)
        size = ctypes.c_ulong(512)
        kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size))
        kernel32.CloseHandle(h)
        return buf.value
    except Exception:
        return ""


def find_diagram_window() -> Optional[Tuple[int, Tuple[int, int, int, int]]]:
    """
    寻找当前屏幕上打开的 SAP2000 '框架内力图' 弹窗。
    返回: (hwnd, (x, y, width, height)) 或 None
    """
    ensure_desktop_access()
    target_info = []

    def check_candidate(hwnd):
        try:
            if not ctypes.windll.user32.IsWindow(hwnd):
                return False
            buf = ctypes.create_unicode_buffer(512)
            ctypes.windll.user32.GetWindowTextW(hwnd, buf, 512)
            title = buf.value

            if not title:
                return False

            if ("框架内力图" in title) or ("Diagram for Frame" in title) or ("内力图" in title and "SAP2000" not in title):
                rect = (ctypes.c_long * 4)()
                ctypes.windll.user32.GetWindowRect(hwnd, rect)
                x1, y1, x2, y2 = rect[0], rect[1], rect[2], rect[3]
                w = x2 - x1
                h = y2 - y1
                # 弹窗尺寸通常至少在 300x300 以上
                if w > 200 and h > 200:
                    target_info.append((hwnd, (x1, y1, w, h)))
                    return True
        except Exception:
            pass
        return False

    CMPFUNC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def enum_cb(hwnd, extra):
        if ctypes.windll.user32.IsWindowVisible(hwnd):
            check_candidate(hwnd)
        return True

    try:
        user32 = ctypes.windll.user32
        hdesk = user32.OpenInputDesktop(0, False, 0x0100)
        if hdesk:
            user32.EnumDesktopWindows(hdesk, CMPFUNC(enum_cb), 0)
            user32.CloseDesktop(hdesk)
    except Exception:
        pass

    if not target_info:
        try:
            ctypes.windll.user32.EnumWindows(CMPFUNC(enum_cb), 0)
        except Exception as e:
            print(f"[WindowHelper] EnumWindows 异常: {e}")

    return target_info[0] if target_info else None


def extract_diagram_frame_id(target: Any) -> Optional[str]:
    """
    从内力图弹窗的窗口标题或 HWND 中智能提取杆件 ID (例如 '28', '37-1', 'B-12')。
    SAP2000 官方弹窗标题标准格式:
      '框架内力图 28 (C80x40x10x2)'
      'Diagram for Frame 28 (C80x40x10x2)'
    """
    if isinstance(target, int):
        buf = ctypes.create_unicode_buffer(512)
        ctypes.windll.user32.GetWindowTextW(target, buf, 512)
        title = buf.value
    else:
        title = str(target or "")

    if not title:
        return None

    # 正则提取编号
    m = re.search(r"(?:框架内力图|内力图|Diagram for Frame)\s*([0-9A-Za-z_-]+)", title, re.IGNORECASE)
    if m:
        return m.group(1).strip()
    return None


def close_diagram_window(hwnd: int) -> bool:
    """安全、静默地关闭框架内力图弹窗"""
    try:
        if not ctypes.windll.user32.IsWindow(hwnd):
            return False
        # 1. 发送 WM_COMMAND 确认 (IDOK = 1)
        ctypes.windll.user32.PostMessageW(hwnd, 0x0111, 1, 0)
        # 2. 发送 WM_CLOSE (0x0010)
        ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
        return True
    except Exception as e:
        print(f"[WindowHelper] 关闭内力图弹窗警告: {e}")
        return False


def find_sap2000_main_window() -> Optional[Tuple[int, Tuple[int, int, int, int]]]:
    """
    高精度寻找真实的 SAP2000 主窗口。
    严格核验所属进程名必须为 sap2000.exe，且标题不包含本工具名称。
    返回: (hwnd, (x, y, width, height)) 或 None
    """
    ensure_desktop_access()
    target_info = []

    def check_candidate(hwnd):
        try:
            if not ctypes.windll.user32.IsWindow(hwnd):
                return False
            buf = ctypes.create_unicode_buffer(512)
            ctypes.windll.user32.GetWindowTextW(hwnd, buf, 512)
            title = buf.value
            if not title:
                return False

            # 排除本工具和非主窗口
            if any(k in title for k in ["挠度", "截图", "OCR", "GDI+", "Deflection", "Snipper", "Overlay"]):
                return False

            if "SAP2000" in title:
                # 严格核查进程名是否为 sap2000.exe
                pid = ctypes.c_ulong(0)
                ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                exe_name = get_process_image_name(pid.value)
                if exe_name and "sap2000.exe" not in exe_name.lower():
                    return False

                rect = (ctypes.c_long * 4)()
                ctypes.windll.user32.GetWindowRect(hwnd, rect)
                x1, y1, x2, y2 = rect[0], rect[1], rect[2], rect[3]
                w = x2 - x1
                h = y2 - y1
                is_min = bool(ctypes.windll.user32.IsIconic(hwnd))
                if (w > 400 and h > 300) or is_min:
                    target_info.append((hwnd, (x1, y1, w, h)))
                    return True
        except Exception:
            pass
        return False

    CMPFUNC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def enum_cb(hwnd, extra):
        check_candidate(hwnd)
        return True

    try:
        user32 = ctypes.windll.user32
        hdesk = user32.OpenInputDesktop(0, False, 0x0100)
        if hdesk:
            user32.EnumDesktopWindows(hdesk, CMPFUNC(enum_cb), 0)
            user32.CloseDesktop(hdesk)
    except Exception:
        pass

    if not target_info:
        try:
            ctypes.windll.user32.EnumWindows(CMPFUNC(enum_cb), 0)
        except Exception:
            pass

    return target_info[0] if target_info else None


def activate_sap2000_window(hwnd: Optional[int] = None) -> bool:
    """唤醒并前置 SAP2000 主窗口 (如最小化则自动还原)"""
    ensure_desktop_access()
    user32 = ctypes.windll.user32
    if hwnd is None:
        sap = find_sap2000_main_window()
        if not sap:
            return False
        hwnd = sap[0]

    try:
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            time.sleep(0.2)
        else:
            user32.ShowWindow(hwnd, 5)  # SW_SHOW

        # 模拟 Alt 按键以突破 Windows 对跨进程 SetForegroundWindow 的限制
        user32.keybd_event(0x12, 0, 0, 0)
        user32.SetForegroundWindow(hwnd)
        user32.keybd_event(0x12, 0, 2, 0)
        time.sleep(0.15)
        return True
    except Exception as e:
        print(f"[WindowHelper] 激活 SAP2000 窗口异常: {e}")
        return False


def send_silent_click(target_hwnd: int, screen_x: int, screen_y: int, button: str = "right") -> bool:
    """
    静默点击目标屏幕坐标，同时不抢占/干扰用户的物理鼠标光标。
    原理：保存当前系统物理光标位置 -> 毫秒级瞬发点击 -> 立即复原物理光标。
    """
    ensure_desktop_access()
    user32 = ctypes.windll.user32
    try:
        # 1. 记录当前用户的物理光标坐标
        pt = (ctypes.c_long * 2)()
        user32.GetCursorPos(pt)
        orig_x, orig_y = pt[0], pt[1]

        # 2. 毫秒级定位到目标
        user32.SetCursorPos(screen_x, screen_y)
        time.sleep(0.015)

        if button == "right":
            user32.mouse_event(0x0008, 0, 0, 0, 0)  # MOUSEEVENTF_RIGHTDOWN
            time.sleep(0.03)
            user32.mouse_event(0x0010, 0, 0, 0, 0)  # MOUSEEVENTF_RIGHTUP
        elif button == "left":
            user32.mouse_event(0x0002, 0, 0, 0, 0)  # MOUSEEVENTF_LEFTDOWN
            time.sleep(0.03)
            user32.mouse_event(0x0004, 0, 0, 0, 0)  # MOUSEEVENTF_LEFTUP
        elif button == "double":
            user32.mouse_event(0x0002, 0, 0, 0, 0)
            time.sleep(0.01)
            user32.mouse_event(0x0004, 0, 0, 0, 0)
            time.sleep(0.05)
            user32.mouse_event(0x0002, 0, 0, 0, 0)
            time.sleep(0.01)
            user32.mouse_event(0x0004, 0, 0, 0, 0)

        time.sleep(0.015)
        # 3. 立即将物理光标归还给用户原位，实现无感静默
        user32.SetCursorPos(orig_x, orig_y)
        return True
    except Exception as e:
        print(f"[WindowHelper] 静默点击警告: {e}")
        return False


def send_window_message_click(hwnd: int, screen_x: int, screen_y: int, button: str = "left") -> bool:
    """
    通过 Windows 消息队列直接向指定窗口句柄投递点击/双击消息，
    完全不使用 SetCursorPos，绝对不碰触、不移动物理鼠标光标，实现纯后台静默交互。
    """
    try:
        user32 = ctypes.windll.user32
        if not user32.IsWindow(hwnd):
            return False
        rect = (ctypes.c_long * 4)()
        user32.GetWindowRect(hwnd, rect)
        client_x = max(0, screen_x - rect[0])
        client_y = max(0, screen_y - rect[1])
        lparam = (client_y << 16) | (client_x & 0xFFFF)

        if button == "right":
            user32.PostMessageW(hwnd, 0x0204, 0x0002, lparam)  # WM_RBUTTONDOWN
            time.sleep(0.02)
            user32.PostMessageW(hwnd, 0x0205, 0, lparam)       # WM_RBUTTONUP
        elif button == "double":
            user32.PostMessageW(hwnd, 0x0201, 0x0001, lparam)  # WM_LBUTTONDOWN
            user32.PostMessageW(hwnd, 0x0202, 0, lparam)       # WM_LBUTTONUP
            time.sleep(0.03)
            user32.PostMessageW(hwnd, 0x0203, 0x0001, lparam)  # WM_LBUTTONDBLCLK
            user32.PostMessageW(hwnd, 0x0202, 0, lparam)       # WM_LBUTTONUP
        else:
            user32.PostMessageW(hwnd, 0x0201, 0x0001, lparam)  # WM_LBUTTONDOWN
            time.sleep(0.02)
            user32.PostMessageW(hwnd, 0x0202, 0, lparam)       # WM_LBUTTONUP
        return True
    except Exception as e:
        print(f"[WindowHelper] 窗口消息点击异常: {e}")
        return False


def send_silent_key(hwnd: int, vk_code: int) -> bool:
    """直接向窗口句柄投递按键消息，不占用系统全局键盘焦点"""
    try:
        ctypes.windll.user32.PostMessageW(hwnd, 0x0100, vk_code, 0)  # WM_KEYDOWN
        time.sleep(0.02)
        ctypes.windll.user32.PostMessageW(hwnd, 0x0101, vk_code, 0)  # WM_KEYUP
        return True
    except Exception as e:
        print(f"[WindowHelper] 静默按键投递警告: {e}")
        return False


def calculate_relative_offset(base_pos: Tuple[int, int], target_region: Tuple[int, int, int, int]) -> Tuple[int, int, int, int]:
    """
    根据基准参考点 (如工况位置或弹窗左上角) 计算目标区域的相对偏移与尺寸。
    base_pos: (bx, by)
    target_region: (tx, ty, tw, th)
    返回: (dx, dy, tw, th)，满足: target = (bx + dx, by + dy, tw, th)
    """
    bx, by = base_pos
    tx, ty, tw, th = target_region
    return (tx - bx, ty - by, tw, th)


def apply_relative_offset(new_base_pos: Tuple[int, int], relative_region: Tuple[int, int, int, int]) -> Tuple[int, int, int, int]:
    """
    将相对偏移应用到新的基准参考点上，还原出当前的绝对屏幕区域。
    """
    nbx, nby = new_base_pos
    dx, dy, tw, th = relative_region
    return (nbx + dx, nby + dy, tw, th)

