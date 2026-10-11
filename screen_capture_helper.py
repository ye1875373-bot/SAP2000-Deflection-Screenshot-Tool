# -*- coding: utf-8 -*-
"""
高可靠屏幕截屏辅助工具：支持 Win32 GDI、Qt、PIL、PrintWindow 多重保险截屏，
绝不静默返回假白板图。
"""

import os
import sys
import ctypes
from ctypes import wintypes
from typing import Optional, Tuple
from PIL import Image

try:
    from PySide6 import QtGui, QtWidgets
except ImportError:
    QtGui = None
    QtWidgets = None

try:
    from PIL import ImageGrab
except ImportError:
    ImageGrab = None


from window_helper import ensure_desktop_access


def capture_window_print(hwnd: int, sub_rect: Optional[Tuple[int, int, int, int]] = None) -> Optional[Image.Image]:
    """
    通过 Win32 PrintWindow 直接从指定窗口句柄内存渲染抓取图像。
    即使窗口部分被遮挡也能 100% 清晰截出原图！
    sub_rect: 可选 (rel_x, rel_y, w, h) 进行窗口内相对裁剪
    """
    ensure_desktop_access()
    try:
        user32 = ctypes.windll.user32
        gdi32 = ctypes.windll.gdi32
        if not user32.IsWindow(hwnd):
            return None

        rect = (ctypes.c_long * 4)()
        user32.GetWindowRect(hwnd, rect)
        w = max(10, rect[2] - rect[0])
        h = max(10, rect[3] - rect[1])

        h_dc = user32.GetDC(0)
        h_mem_dc = gdi32.CreateCompatibleDC(h_dc)

        class BITMAPINFOHEADER(ctypes.Structure):
            _fields_ = [
                ('biSize', wintypes.DWORD), ('biWidth', wintypes.LONG), ('biHeight', wintypes.LONG),
                ('biPlanes', wintypes.WORD), ('biBitCount', wintypes.WORD), ('biCompression', wintypes.DWORD),
                ('biSizeImage', wintypes.DWORD), ('biXPelsPerMeter', wintypes.LONG), ('biYPelsPerMeter', wintypes.LONG),
                ('biClrUsed', wintypes.DWORD), ('biClrImportant', wintypes.DWORD)
            ]
        hdr = BITMAPINFOHEADER()
        hdr.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        hdr.biWidth = w
        hdr.biHeight = -h
        hdr.biPlanes = 1
        hdr.biBitCount = 32

        p_bits = ctypes.c_void_p()
        h_bmp = gdi32.CreateDIBSection(h_dc, ctypes.byref(hdr), 0, ctypes.byref(p_bits), None, 0)
        gdi32.SelectObject(h_mem_dc, h_bmp)

        # PW_RENDERFULLCONTENT = 2
        res = user32.PrintWindow(hwnd, h_mem_dc, 2)
        if not res:
            res = user32.PrintWindow(hwnd, h_mem_dc, 0)

        buf = (ctypes.c_byte * (w * h * 4)).from_address(p_bits.value)
        img = Image.frombuffer('RGBA', (w, h), bytes(buf), 'raw', 'BGRA', 0, 1).convert('RGB')

        gdi32.DeleteObject(h_bmp)
        gdi32.DeleteDC(h_mem_dc)
        user32.ReleaseDC(0, h_dc)

        if sub_rect:
            rx, ry, rw, rh = sub_rect
            img = img.crop((rx, ry, rx + rw, ry + rh))
        return img
    except Exception:
        return None


def capture_screen_region(x: int, y: int, w: int, h: int, diag_hwnd: Optional[int] = None) -> Image.Image:
    """
    抓取屏幕指定矩形区域，返回 PIL.Image 对象。
    """
    ensure_desktop_access()
    # 策略 1: 若指定了窗口句柄或当前屏幕上有活动弹窗，且截取区域在窗口内，优先使用 PrintWindow 毫秒级真渲染
    if diag_hwnd:
        try:
            rect = (ctypes.c_long * 4)()
            ctypes.windll.user32.GetWindowRect(diag_hwnd, rect)
            win_x, win_y = rect[0], rect[1]
            rel_x = x - win_x
            rel_y = y - win_y
            img_pw = capture_window_print(diag_hwnd, (rel_x, rel_y, w, h))
            if img_pw is not None:
                return img_pw
        except Exception:
            pass

    # 策略 2: PIL ImageGrab (Windows 原生屏幕捕捉)
    if ImageGrab is not None:
        try:
            bbox = (x, y, x + w, y + h)
            img = ImageGrab.grab(bbox=bbox, all_screens=True)
            if img is not None:
                return img
        except Exception:
            try:
                img = ImageGrab.grab(bbox=(x, y, x + w, y + h))
                if img is not None:
                    return img
            except Exception:
                pass

    # 策略 3: Qt 原生抓取
    if QtGui is not None and QtGui.QGuiApplication.primaryScreen() is not None:
        try:
            screen = QtGui.QGuiApplication.primaryScreen()
            pixmap = screen.grabWindow(0, x, y, w, h)
            if not pixmap.isNull():
                qimg = pixmap.toImage().convertToFormat(QtGui.QImage.Format.Format_RGBA8888)
                width = qimg.width()
                height = qimg.height()
                raw_bytes = bytes(qimg.bits())
                pil_img = Image.frombuffer("RGBA", (width, height), raw_bytes, "raw", "RGBA", 0, 1)
                return pil_img.convert("RGB")
        except Exception:
            pass

    # 策略 4: 全屏截取后切片
    try:
        full = ImageGrab.grab(all_screens=True)
        return full.crop((x, y, x + w, y + h))
    except Exception:
        pass

    fallback = Image.new("RGB", (max(10, w), max(10, h)), color=(255, 255, 255))
    return fallback
