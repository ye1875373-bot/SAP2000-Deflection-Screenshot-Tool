# -*- coding: utf-8 -*-
"""
配置管理模块：负责持久化存储与加载用户的标定坐标、截图区域、构件列表和运行参数。
"""

import json
import os
from typing import Any, Dict, List, Optional


DEMO_COMPONENTS = [
    {
        "id": 1,
        "name": "导轨跨中",
        "frame_id": "28",
        "pos": None,  # [x, y]
        "display_mode": "相对于两端",  # 跨中默认 相对于两端
        "enabled": True
    },
    {
        "id": 2,
        "name": "导轨悬臂",
        "frame_id": "37-1",
        "pos": None,
        "display_mode": "相对最小值",  # 悬臂默认 相对最小值
        "enabled": True
    },
    {
        "id": 3,
        "name": "承重梁跨中",
        "frame_id": "10-1",
        "pos": None,
        "display_mode": "相对于两端",  # 跨中默认 相对于两端
        "enabled": True
    },
    {
        "id": 4,
        "name": "承重梁悬臂",
        "frame_id": "24-1",
        "pos": None,
        "display_mode": "相对最小值",  # 悬臂默认 相对最小值
        "enabled": True
    },
    {
        "id": 5,
        "name": "杭",
        "frame_id": "19-1",
        "pos": None,
        "display_mode": "相对最小值",  # 悬臂默认 相对最小值
        "enabled": True
    }
]

# 默认构件列表：初始为空，由用户按需点击录入或从 SAP2000 同步，避免多出虚假构件
DEFAULT_COMPONENTS: List[Dict[str, Any]] = []

DEFAULT_CONFIG: Dict[str, Any] = {
    # 目标计算书文件路径及自动回填配置
    "calc_book_path": r"C:\Users\35345\Desktop\新建文件夹\单立柱 铁 SAP计算书 4x4 260907（C桩) .xlsx",
    "fill_mode": "all",  # "all": 全部回填(详细版+截图区), "detail": 仅详细版, "summary": 仅截图区

    # 截屏区域 [x, y, w, h] (已精准对齐用户红框图: 565×125 与 115×26)
    "deflection_region": [682, 743, 565, 125],  # 挠度图完整区域 (含曲线图、单选框、挠度值与方向)
    "rel_deflection_region": [26, 467, 565, 125],
    "ocr_region": [1101, 785, 115, 26],         # 挠度数值OCR区域 (精准截取 0.600713 mm)
    "rel_ocr_region": [445, 509, 115, 26],

    # 工况切换坐标 [x, y] (对准工况 ComboBox 居中位置)
    "case_pos": [828, 348],
    "rel_case_pos": [172, 72],
    "case_switch_method": "right",  # "right" (方向键向右，SAP2000 原生切换下一工况标准方式), "down" (方向键向下)

    # 弹窗完成/关闭按钮坐标 [x, y]
    "close_btn_pos": [955, 888],
    "rel_close_pos": [299, 612],
    "close_method": "enter",    # "enter", "click", "both"
    "diagram_win_size": [609, 647],

    # 静默运行模式
    "silent_mode": False,  # 默认使用精准前台聚焦，确保 100% 成功切换工况与获取焦点

    # 工况数量
    "case_count": 8,            # 默认8个工况，切换 8-1=7 次

    # 键盘控制参数
    "tab_count": 10,            # 弹窗打开后 Tab 次数到达"相对于两端"

    # 延时参数 (秒)
    "delays": {
        "countdown": 3,              # 启动倒计时
        "window_open": 1.0,          # 右键点击构件后等待弹窗出现的延时
        "key_interval": 0.06,        # Tab按键之间间隔
        "mode_switch": 0.35,         # 模式切换后等待图形刷新
        "case_switch": 0.45,         # 工况双击+右键切换后等待刷新
        "window_close": 0.5          # 弹窗关闭等待
    },

    # 构件列表
    "components": DEFAULT_COMPONENTS,

    # 输出目录
    "output_dir": "output",

    # 是否在运行前自动最小化主窗口
    "minimize_on_run": True
}


class ConfigManager:
    """配置文件管理器"""

    def __init__(self, config_path: str = "sap2000_config.json"):
        self.config_path = os.path.abspath(config_path)
        self.config: Dict[str, Any] = {}
        self.load()

    def load(self) -> Dict[str, Any]:
        """从文件加载配置，若文件不存在则初始化默认配置"""
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                # 合并默认值，防止缺失新增键
                self.config = json.loads(json.dumps(DEFAULT_CONFIG))
                self._deep_update(self.config, data)
            except Exception as e:
                print(f"[ConfigManager] 加载配置失败，使用默认配置: {e}")
                self.config = json.loads(json.dumps(DEFAULT_CONFIG))
        else:
            self.config = json.loads(json.dumps(DEFAULT_CONFIG))
            self.save()
        return self.config

    def save(self) -> bool:
        """保存当前配置到文件"""
        try:
            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"[ConfigManager] 保存配置失败: {e}")
            return False

    def _deep_update(self, target: dict, src: dict):
        for k, v in src.items():
            if isinstance(v, dict) and k in target and isinstance(target[k], dict):
                self._deep_update(target[k], v)
            else:
                target[k] = v

    def get(self, key: str, default: Any = None) -> Any:
        return self.config.get(key, default)

    def set(self, key: str, value: Any):
        self.config[key] = value
        self.save()

    def reset_to_default(self):
        self.config = json.loads(json.dumps(DEFAULT_CONFIG))
        self.save()
