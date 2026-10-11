# -*- coding: utf-8 -*-
"""
OCR 识别模块：基于 RapidOCR 实现屏幕截屏区域的高精度文字识别与挠度数值智能提取。
支持多层环境隔离修补、精准错误追踪与双重备用回退。
"""

import os
import sys
import re
from typing import Dict, Optional, Tuple, Any
import numpy as np
from PIL import Image

# 1. 确保在任何父进程启动环境下都能找到 site-packages 和 DLL
python_base = r"C:\Users\35345\AppData\Local\Programs\Python\Python314"
site_packages = os.path.join(python_base, "Lib", "site-packages")
dlls_dir = os.path.join(python_base, "DLLs")

for p in [site_packages, dlls_dir, python_base]:
    if os.path.exists(p) and p not in sys.path:
        sys.path.insert(0, p)

if hasattr(os, "add_dll_directory"):
    for d in [dlls_dir, site_packages]:
        if os.path.exists(d):
            try:
                os.add_dll_directory(d)
            except Exception:
                pass

# 2. 导入图像处理与 OCR 库并捕获详细错误
cv2 = None
cv2_error = None
try:
    import cv2
except Exception as e:
    cv2_error = str(e)

RapidOCR = None
rapidocr_import_error = None
try:
    from rapidocr_onnxruntime import RapidOCR
except Exception as e:
    rapidocr_import_error = str(e)


class OCREngine:
    """OCR 识别与挠度值解析引擎"""

    def __init__(self):
        self._ocr = None
        self.init_error = None
        self._init_engine()

    def _init_engine(self):
        """初始化 RapidOCR 引擎"""
        if RapidOCR is not None:
            try:
                self._ocr = RapidOCR()
                self.init_error = None
            except Exception as e:
                self.init_error = f"RapidOCR 模型加载异常: {e}"
                print(f"[OCREngine] {self.init_error}")
                self._ocr = None
        else:
            self.init_error = f"rapidocr_onnxruntime 导入失败: {rapidocr_import_error}"
            print(f"[OCREngine] {self.init_error}")

    def is_available(self) -> bool:
        return self._ocr is not None

    def preprocess_image(self, img_input: Any) -> np.ndarray:
        """
        图像预处理：
        1. 统一转换支持 PIL Image、OpenCV numpy array、文件路径
        2. 自适应对比度拉伸 (Min-Max Normalization)，彻底解决浅灰抗锯齿小字体检不出文字的问题
        3. 智能等比例双三次插值放大 (针对小于 60 像素的小文本区域放大至最佳识别尺寸)
        """
        if isinstance(img_input, str):
            if not os.path.exists(img_input):
                raise FileNotFoundError(f"文件不存在: {img_input}")
            img_pil = Image.open(img_input)
            img_np = np.array(img_pil)
        elif isinstance(img_input, Image.Image):
            img_np = np.array(img_input)
        elif isinstance(img_input, np.ndarray):
            img_np = img_input
        else:
            raise ValueError("不支持的图像格式")

        if cv2 is not None:
            if len(img_np.shape) == 2:
                img_bgr = cv2.cvtColor(img_np, cv2.COLOR_GRAY2BGR)
            elif img_np.shape[2] == 4:
                img_bgr = cv2.cvtColor(img_np, cv2.COLOR_RGBA2BGR)
            else:
                img_bgr = cv2.cvtColor(img_np, cv2.COLOR_RGB2BGR)

            # 对比度归一化拉伸 (解决低对比度字体)
            gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
            norm = cv2.normalize(gray, None, alpha=0, beta=255, norm_type=cv2.NORM_MINMAX)
            img_bgr = cv2.cvtColor(norm, cv2.COLOR_GRAY2BGR)

            h, w = img_bgr.shape[:2]
            # 如果高度低于 65 像素，进行双三次放大
            if h < 65:
                scale = max(2.5, 75.0 / max(1, h))
                new_w = int(w * scale)
                new_h = int(h * scale)
                img_bgr = cv2.resize(img_bgr, (new_w, new_h), interpolation=cv2.INTER_CUBIC)

            # 加上 10px 的安全白色边距，防止字贴边缘导致 DBNet 漏检
            img_bgr = cv2.copyMakeBorder(img_bgr, 10, 10, 10, 10, cv2.BORDER_CONSTANT, value=[255, 255, 255])
            return img_bgr
        else:
            # cv2 备用回退分支
            if isinstance(img_input, np.ndarray):
                img_pil = Image.fromarray(img_np)
            elif not isinstance(img_input, Image.Image):
                img_pil = Image.open(img_input)
            else:
                img_pil = img_input

            if img_pil.mode != "RGB":
                img_pil = img_pil.convert("RGB")
            w, h = img_pil.size
            if h < 65:
                scale = int(max(2.5, 75.0 / max(1, h)))
                img_pil = img_pil.resize((w * scale, h * scale), Image.Resampling.BICUBIC)
            return np.array(img_pil)

    def recognize(self, img_input: Any) -> Dict[str, Any]:
        """
        文字识别与挠度提取
        """
        result = {
            "success": False,
            "raw_text": "",
            "lines": [],
            "value_str": "",
            "value_float": None,
            "unit": "",
            "full_extracted": "",
            "confidence": 0.0,
            "error": None
        }

        if not self.is_available():
            # 尝试重新初始化一次
            self._init_engine()
            if not self.is_available():
                result["error"] = self.init_error or "RapidOCR 引擎不可用"
                return result

        try:
            # 统一经过高质量预处理
            cv_img = self.preprocess_image(img_input)

            # 执行 OCR
            ocr_res, elapse = self._ocr(cv_img)

            if not ocr_res:
                result["raw_text"] = ""
                result["error"] = "未能识别出文字"
                return result

            lines = []
            scores = []
            for item in ocr_res:
                txt = item[1].strip()
                if txt:
                    lines.append(txt)
                    try:
                        scores.append(float(item[2]))
                    except (ValueError, TypeError):
                        pass

            result["lines"] = lines
            result["raw_text"] = "\n".join(lines)
            if scores:
                result["confidence"] = sum(scores) / len(scores)

            # 智能提取挠度数值
            val_info = self._extract_deflection_value(lines)
            result.update(val_info)
            result["success"] = True

        except Exception as e:
            result["error"] = str(e)

        return result

    def _clean_numeric_string(self, text: str) -> str:
        """针对 OCR 数字串常见误识别字符进行智能纠正 (如 0.600T13 -> 0.600713)"""
        # 将紧挨着数字的易混淆字符还原为数字
        # T/t -> 7 (当处于数字中间或末尾时)
        t = re.sub(r'(\d)[Tt](\d)', r'\g<1>7\g<2>', text)
        t = re.sub(r'(\d\.\d+)[Tt](\d*)', r'\g<1>7\g<2>', t)
        # O/o -> 0 (当处于数字中时)
        t = re.sub(r'(\d)[Oo](\d)', r'\g<1>0\g<2>', t)
        t = re.sub(r'(\d\.)[Oo](\d)', r'\g<1>0\g<2>', t)
        # l/I -> 1 (当处于数字中时)
        t = re.sub(r'(\d)[lI](\d)', r'\g<1>1\g<2>', t)
        # S/s -> 5 (当处于数字中时)
        t = re.sub(r'(\d)[Ss](\d)', r'\g<1>5\g<2>', t)
        return t

    def _extract_deflection_value(self, lines: list) -> Dict[str, Any]:
        """
        从文本行中提取挠度数值和单位。
        """
        parsed = {
            "value_str": "",
            "value_float": None,
            "unit": "mm",
            "full_extracted": ""
        }

        # 浮点数正则，支持正负号、小数、科学计数法
        num_pattern = re.compile(r'([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)')

        for raw_line in lines:
            line = self._clean_numeric_string(raw_line)
            lower_line = line.lower()
            # 排除干扰行：例如位置 "at 1350. mm" 或 "沿-2方向为正"
            if lower_line.startswith("at ") or "方向" in line:
                continue

            match = num_pattern.search(line)
            if match:
                num_str = match.group(1)
                unit = "mm" if "mm" in lower_line else ("m" if "m" in lower_line else "")
                if not unit and any("mm" in l.lower() for l in lines):
                    unit = "mm"
                try:
                    num_val = float(num_str)
                    parsed["value_str"] = num_str
                    parsed["value_float"] = num_val
                    parsed["unit"] = unit
                    parsed["full_extracted"] = f"{num_str} {unit}".strip()
                    return parsed
                except ValueError:
                    continue

        # 退化匹配
        for raw_line in lines:
            line = self._clean_numeric_string(raw_line)
            match = num_pattern.search(line)
            if match:
                num_str = match.group(1)
                try:
                    parsed["value_str"] = num_str
                    parsed["value_float"] = float(num_str)
                    parsed["full_extracted"] = num_str
                    return parsed
                except ValueError:
                    pass

        return parsed


_global_engine: Optional[OCREngine] = None

def get_ocr_engine() -> OCREngine:
    global _global_engine
    if _global_engine is None:
        _global_engine = OCREngine()
    return _global_engine
