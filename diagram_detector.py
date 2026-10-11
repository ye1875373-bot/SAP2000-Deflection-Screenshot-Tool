# -*- coding: utf-8 -*-
"""
SAP2000 智能逆向检测引擎 (Diagram & Viewport Detector)
功能:
1. 一键自动识别“框架内力图”弹窗内部全部 UI 区域 (挠曲线图、OCR数值、工况下拉框、完成按钮)，彻底免去人工标定。
2. 自动扫描 SAP2000 视口中的所有框架构件编号及其中点屏幕像素坐标，实现自动对准构件位置。
"""

import os
import re
from typing import Optional, Dict, Tuple, List, Any
from PIL import Image
import numpy as np

from window_helper import find_diagram_window, find_sap2000_main_window
from screen_capture_helper import capture_screen_region
from ocr_engine import get_ocr_engine


def auto_detect_diagram_ui() -> Optional[Dict[str, Any]]:
    """
    自动发现当前屏幕上的'框架内力图'弹窗，并根据内力图标准化控件拓扑与 OCR 特征
    高精度自动计算出:
      - deflection_region: 挠曲线图区域 [x, y, w, h]
      - ocr_region: 挠度值数值文本区域 [x, y, w, h]
      - case_pos: 工况切换下拉框点击点 [x, y]
      - close_btn_pos: 完成按钮点击点 [x, y]
      - 对应的 relative 相对偏移
    """
    diag_win = find_diagram_window()
    if not diag_win:
        return None

    hwnd, (win_x, win_y, win_w, win_h) = diag_win

    # 1. 内力图窗口标准几何拓扑模型 (基于 SAP2000 官方标准视窗及自适应缩放)
    # 挠度图区域: 包含“挠曲线”曲线图框、单选按钮及右侧挠度数值与方向 (红框 565×125)
    rel_dw = 565 if abs(win_w - 609) < 60 else int(win_w * 0.930)
    rel_dh = 125 if abs(win_h - 647) < 60 else int(win_h * 0.195)
    rel_dx = 26 if abs(win_w - 609) < 60 else int(win_w * 0.040)
    rel_dy = 467 if abs(win_h - 647) < 60 else int(win_h * 0.722)

    # OCR 数值文本区: 精准锁定 "0.600713 mm"
    # 标准 609 视窗: ox=445, oy=509; 缩放 907 视窗: ox=593 (0.654), oy=573 (0.764)
    rel_ow = 115 if abs(win_w - 609) < 60 else max(115, int(win_w * 0.160))
    rel_oh = 26
    rel_ox = 445 if abs(win_w - 609) < 60 else int(win_w * 0.654)
    rel_oy = 509 if abs(win_h - 647) < 60 else int(win_h * 0.764)

    # 工况下拉框位置: 严格对准工况 ComboBox 区域中心 (rel_x=172, rel_y=72)
    rel_cx = 172 if abs(win_w - 609) < 60 else int(win_w * 0.282)
    rel_cy = 72 if abs(win_h - 647) < 60 else int(win_h * 0.111)

    # 完成按钮位置: 位于弹窗底部正中偏上
    rel_close_x = int(win_w * 0.50)
    rel_close_y = int(win_h * 0.935)

    # 优先尝试从 Win32 子控件树直接读取工况 ComboBox 与完成按钮的物理几何坐标
    try:
        import win32gui
        cb_candidates = []
        def _enum_child(h, _):
            cls = win32gui.GetClassName(h)
            rect = win32gui.GetWindowRect(h)
            if 'ComboBox' in cls and (win_y + 20 <= rect[1] <= win_y + int(win_h * 0.35)) and (rect[0] < win_x + win_w * 0.7):
                cb_candidates.append((rect[1], rect))
            if 'Button' in cls:
                t = win32gui.GetWindowText(h)
                if '完成' in t or 'Done' in t or (rect[1] > win_y + win_h * 0.85 and abs((rect[0]+rect[2])//2 - (win_x + win_w//2)) < 80):
                    nonlocal rel_close_x, rel_close_y
                    rel_close_x = (rect[0] + rect[2]) // 2 - win_x
                    rel_close_y = (rect[1] + rect[3]) // 2 - win_y
            return True
        win32gui.EnumChildWindows(hwnd, _enum_child, None)
        if cb_candidates:
            cb_candidates.sort(key=lambda item: item[0])
            top_cb_rect = cb_candidates[0][1]
            rel_cx = (top_cb_rect[0] + top_cb_rect[2]) // 2 - win_x
            rel_cy = (top_cb_rect[1] + top_cb_rect[3]) // 2 - win_y
            print(f"[DiagramDetector] 成功从 Win32 控件树零误差锁定工况 ComboBox 中心: rel_cx={rel_cx}, rel_cy={rel_cy}")
    except Exception as e:
        pass

    # 2. 尝试使用 RapidOCR 在弹窗图像内进行关键锚点特征微调与二次确认
    try:
        dialog_img = capture_screen_region(win_x, win_y, win_w, win_h)
        engine = get_ocr_engine()
        if engine and engine._ocr:
            arr = np.array(dialog_img)
            ocr_res, _ = engine._ocr(arr)
            found_numeric_val = False

            if ocr_res:
                # 第一轮优先扫描：直接在右下侧挠度数值区域 (X>win_w*0.55, Y:win_h*0.70~0.88) 寻找真正浮点数值
                for box, text, score in ocr_res:
                    clean_text = text.replace(" ", "")
                    bx_mid = sum(p[0] for p in box) / 4
                    by_mid = sum(p[1] for p in box) / 4

                    # 排除非挠度区域与非数值干扰项 (必须排除“挠度值”、“向”、“值”以防误判“挠度值(2向)”)
                    if any(k in clean_text for k in ["沿", "为正", "方向为正", "at", "剪力", "弯矩", "分布", "单位", "挠度值", "向", "值", "显示", "最大", "最小"]):
                        continue

                    # 判断是否为挠度数值区域内的纯数值行 (例如 0.600713 mm 或 -1.25 等)
                    if (bx_mid > win_w * 0.55) and (win_h * 0.70 < by_mid < win_h * 0.88):
                        if re.search(r'[-+]?\d+\.\d+|\d+', clean_text):
                            tx_min = int(min(p[0] for p in box))
                            ty_min = int(min(p[1] for p in box))
                            tx_max = int(max(p[0] for p in box))
                            ty_max = int(max(p[1] for p in box))

                            # 稍微向外扩展 4~6 像素，确保正负号与单位不被截断
                            rel_ox = max(10, tx_min - 4)
                            rel_oy = max(10, ty_min - 3)
                            rel_ow = max(115, (tx_max - tx_min) + 20)
                            rel_oh = max(26, (ty_max - ty_min) + 6)
                            found_numeric_val = True
                            print(f"[DiagramDetector] 极速精准命中挠度实际数值框: text='{clean_text}', rel_x={rel_ox}, rel_y={rel_oy}, w={rel_ow}, h={rel_oh}")
                            break

                # 第二轮辅助扫描：微调挠曲线图表锚点、工况框中心与完成按钮
                for box, text, score in ocr_res:
                    clean_text = text.replace(" ", "")

                    # 匹配 "挠曲线" 标签微调
                    if "挠曲线" in clean_text or "Deflection" in clean_text:
                        tx = int(min(p[0] for p in box))
                        ty = int(min(p[1] for p in box))
                        rel_dx = max(10, tx - 4)
                        rel_dy = ty
                        print(f"[DiagramDetector] 发现'挠曲线'标签锚点: rel_x={rel_dx}, rel_y={rel_dy}")

                    # 匹配工况标签辅助锁定下拉框
                    if ("工况" in clean_text or "Case" in clean_text) and not cb_candidates:
                        bx = int(max(p[0] for p in box)) + 35
                        by = int(sum(p[1] for p in box) / 4)
                        if by < win_h * 0.35:
                            rel_cx = bx
                            rel_cy = by
                            print(f"[DiagramDetector] 通过'工况'标签锁定下拉框: rel_cx={rel_cx}, rel_cy={rel_cy}")

                    # 若第一轮未直接命中数值框，通过“挠度值”标题定位 (严格排除“沿-2方向为正”)
                    if not found_numeric_val:
                        if "挠度值" in clean_text and not any(k in clean_text for k in ["剪力", "弯矩", "分布", "沿", "为正"]):
                            ty_max = int(max(p[1] for p in box))
                            calc_oy = ty_max + 10  # 数值框位于标题基线下方约 10px
                            rel_oy = calc_oy
                            print(f"[DiagramDetector] 通过'挠度值'标题微调 OCR Y坐标: rel_oy={rel_oy}")

                    # 匹配 "完成" 或 "Done" 按钮
                    if "完成" in clean_text or clean_text == "Done":
                        bx = int(sum(p[0] for p in box) / 4)
                        by = int(sum(p[1] for p in box) / 4)
                        rel_close_x = bx
                        rel_close_y = by
    except Exception as e:
        print(f"[DiagramDetector] 图像特征微调警告: {e}，将采用基准拓扑几何模型")

    # 3. 组装绝对屏幕坐标与相对坐标
    deflection_region = [win_x + rel_dx, win_y + rel_dy, rel_dw, rel_dh]
    ocr_region = [win_x + rel_ox, win_y + rel_oy, rel_ow, rel_oh]
    case_pos = [win_x + rel_cx, win_y + rel_cy]
    close_btn_pos = [win_x + rel_close_x, win_y + rel_close_y]

    return {
        "hwnd": hwnd,
        "win_rect": [win_x, win_y, win_w, win_h],
        "deflection_region": deflection_region,
        "ocr_region": ocr_region,
        "case_pos": case_pos,
        "close_btn_pos": close_btn_pos,
        "rel_deflection_region": [rel_dx, rel_dy, rel_dw, rel_dh],
        "rel_ocr_region": [rel_ox, rel_oy, rel_ow, rel_oh],
        "rel_case_pos": [rel_cx, rel_cy],
        "rel_close_pos": [rel_close_x, rel_close_y],
        "diagram_win_size": [win_w, win_h]
    }


def auto_detect_viewport_frames() -> Dict[str, Tuple[int, int]]:
    """
    扫描 SAP2000 主视口中所有可见的杆件编号及其屏幕像素坐标。
    返回: { "构件编号": (screen_x, screen_y), ... }
    """
    sap_win = find_sap2000_main_window()
    if not sap_win:
        return {}

    hwnd, (win_x, win_y, win_w, win_h) = sap_win
    # 视口通常在主窗口中央区域，排除顶部菜单工具栏 (约 100px) 和左侧模型树 (约 280px)
    vx = win_x + int(win_w * 0.16)
    vy = win_y + 110
    vw = int(win_w * 0.82)
    vh = int(win_h * 0.82)

    try:
        vp_img = capture_screen_region(vx, vy, vw, vh)
        engine = get_ocr_engine()
        if not engine or not engine._ocr:
            return {}

        arr = np.array(vp_img)
        ocr_res, _ = engine._ocr(arr)
        if not ocr_res:
            return {}

        results: Dict[str, Tuple[int, int]] = {}
        for box, text, score in ocr_res:
            t = text.strip()
            # 过滤出符合杆件编号特征的字符串 (如 28, 37-1, 10-1, B1 等)
            if re.match(r"^[A-Za-z0-9]+(-[A-Za-z0-9]+)?$", t):
                cx = vx + int(sum(p[0] for p in box) / 4)
                cy = vy + int(sum(p[1] for p in box) / 4)
                results[t] = (cx, cy)

        return results
    except Exception as e:
        print(f"[DiagramDetector] 视口杆件扫描异常: {e}")
        return {}


def find_frame_screen_pos(target_id: str) -> Optional[Tuple[int, int]]:
    """
    在 SAP2000 视口中查找指定杆件编号 target_id 的屏幕像素坐标 (x, y)。
    支持精确匹配与前缀/包含模糊匹配。
    """
    target = str(target_id).strip()
    if not target:
        return None
    frames = auto_detect_viewport_frames()
    if target in frames:
        return frames[target]
    for fid, pos in frames.items():
        if fid.lower() == target.lower() or fid.startswith(target + "-") or target.startswith(fid + "-"):
            return pos
    return None

