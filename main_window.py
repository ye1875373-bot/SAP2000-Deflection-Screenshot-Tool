# -*- coding: utf-8 -*-
"""
SAP2000 挠度截图与OCR提取工具 - 现代化桌面 UI 主界面
基于 PySide6 构建，包含区域框选、构件配置、键盘自动化控制、实时数据表格展示及 Excel 导出。
"""

import os
import sys
import subprocess
from typing import Optional, List, Dict, Any

from PySide6 import QtCore, QtGui, QtWidgets
from PySide6.QtCore import Qt, QRect, QPoint, Signal, Slot
from PySide6.QtGui import QColor, QFont, QIcon, QPixmap
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QGroupBox, QLabel, QPushButton, QLineEdit, QSpinBox,
    QDoubleSpinBox, QComboBox, QCheckBox, QTableWidget, QTableWidgetItem,
    QHeaderView, QTextEdit, QProgressBar, QMessageBox, QFileDialog,
    QSplitter, QFrame, QDialog
)

import time
import ctypes

try:
    import win32api
    import win32con
    import win32gui
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

from config import ConfigManager, DEFAULT_COMPONENTS, DEMO_COMPONENTS
from screen_snipper import RegionSnipper, PointPicker
from automation_worker import AutomationWorker
from ocr_engine import get_ocr_engine
from excel_filler import ExcelFillWorker, ExcelCalculationReporter
from window_helper import (
    find_diagram_window,
    find_sap2000_main_window,
    extract_diagram_frame_id,
    close_diagram_window,
    activate_sap2000_window,
    send_silent_click,
    send_silent_key
)

try:
    from pynput import keyboard
    HAS_PYNPUT = True
except ImportError:
    HAS_PYNPUT = False


class InteractivePickBanner(QWidget):
    """
    非侵入式顶部悬浮提示条：
    在交互录入构件时停靠于屏幕顶部中央，实时提示操作步骤并提供取消按钮。
    """
    cancelled = QtCore.Signal()

    def __init__(self, target_label: str = ""):
        super().__init__()
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 8, 16, 8)
        layout.setSpacing(12)

        title = f"🎯【交互录入{target_label}】请在 SAP2000 中点击目标杆件并按【回车(Enter)】（或直接右键打开内力图）"
        self.lbl_text = QLabel(title)
        self.lbl_text.setStyleSheet("color: #ffffff; font-size: 13px; font-weight: bold;")
        layout.addWidget(self.lbl_text)

        btn_cancel = QPushButton("❌ 取消 (Esc)")
        btn_cancel.setStyleSheet("""
            QPushButton {
                background-color: #ef4444;
                color: white;
                font-weight: bold;
                border: none;
                border-radius: 4px;
                padding: 4px 12px;
            }
            QPushButton:hover {
                background-color: #dc2626;
            }
        """)
        btn_cancel.clicked.connect(self.cancelled.emit)
        layout.addWidget(btn_cancel)

        self.setStyleSheet("""
            InteractivePickBanner {
                background-color: rgba(15, 23, 42, 0.94);
                border: 2px solid #38bdf8;
                border-radius: 8px;
            }
        """)
        self.adjustSize()
        screen = QtGui.QGuiApplication.primaryScreen().geometry()
        w = max(700, self.width() + 30)
        h = max(45, self.height())
        self.setGeometry((screen.width() - w) // 2, 24, w, h)


class ImagePreviewDialog(QDialog):
    """查看截图大图对话框"""
    def __init__(self, image_path: str, title: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(750, 500)
        layout = QVBoxLayout(self)

        label = QLabel(self)
        label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pix = QPixmap(image_path)
        if not pix.isNull():
            label.setPixmap(pix.scaled(720, 440, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            label.setText("无法加载图片")
        layout.addWidget(label)

        btn_box = QHBoxLayout()
        btn_open = QPushButton("用系统看图软件打开", self)
        btn_open.clicked.connect(lambda: os.startfile(image_path))
        btn_close = QPushButton("关闭", self)
        btn_close.clicked.connect(self.close)
        btn_box.addWidget(btn_open)
        btn_box.addStretch()
        btn_box.addWidget(btn_close)
        layout.addLayout(btn_box)


class MainWindow(QMainWindow):
    """主窗口"""

    # 热键信号，用于从后台 pynput 线程安全转发至 Qt 主线程
    hotkey_stop_signal = Signal()

    def __init__(self):
        super().__init__()
        self.setWindowTitle("SAP2000 挠度截图与OCR提取工具 v1.0")
        self.resize(1280, 850)
        self.setMinimumSize(1024, 680)

        # 核心管理器与数据
        self.cfg_mgr = ConfigManager()
        self.worker: Optional[AutomationWorker] = None
        self.fill_worker: Optional[ExcelFillWorker] = None
        self.last_excel_path = ""
        self.last_output_dir = ""

        # 标定与拾取工具强引用 (防止被 Python GC 回收导致闪退)
        self.current_snipper: Optional[RegionSnipper] = None
        self.current_picker: Optional[PointPicker] = None

        # 热键监听器
        self.keyboard_listener = None
        self.hotkey_stop_signal.connect(self.on_emergency_stop)

        # 初始化界面与事件
        self._init_ui()
        self._apply_style()
        self._load_config_to_ui()
        self._start_global_hotkey()

    def closeEvent(self, event: QtGui.QCloseEvent):
        """窗口关闭时保存配置并停止热键"""
        self._save_ui_to_config()
        if self.keyboard_listener:
            try:
                self.keyboard_listener.stop()
            except Exception:
                pass
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(1000)
        event.accept()
        QtWidgets.QApplication.quit()

    def _start_global_hotkey(self):
        """启动后台全局热键监听 (F10 紧急停止)"""
        if not HAS_PYNPUT:
            return

        def on_press(key):
            try:
                if key == keyboard.Key.f10:
                    self.hotkey_stop_signal.emit()
            except Exception:
                pass

        try:
            self.keyboard_listener = keyboard.Listener(on_press=on_press)
            self.keyboard_listener.daemon = True
            self.keyboard_listener.start()
        except Exception as e:
            print(f"[MainWindow] 无法启动全局热键监听: {e}")

    # ================= UI 布局 =================

    def _init_ui(self):
        central_widget = QWidget(self)
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(12, 12, 12, 12)
        main_layout.setSpacing(10)

        # 1. 顶部操作与状态栏
        top_bar = self._create_top_bar()
        main_layout.addLayout(top_bar)

        # 2. 中间左右分栏 (左：配置和构件录入；右：实时日志和数据结果)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)

        left_panel = self._create_left_panel()
        right_panel = self._create_right_panel()

        splitter.addWidget(left_panel)
        splitter.addWidget(right_panel)
        splitter.setStretchFactor(0, 5)  # 左边比例
        splitter.setStretchFactor(1, 6)  # 右边比例

        main_layout.addWidget(splitter, 1)

        # 3. 底部进度条与状态说明
        bottom_bar = self._create_bottom_bar()
        main_layout.addLayout(bottom_bar)

    def _create_top_bar(self) -> QHBoxLayout:
        bar = QHBoxLayout()
        bar.setSpacing(12)

        # 标题与版本
        title_label = QLabel("🔷 SAP2000 挠度截图 & OCR 工具")
        title_label.setFont(QFont("Microsoft YaHei", 13, QFont.Weight.Bold))
        bar.addWidget(title_label)

        # 运行/停止按钮
        self.btn_run = QPushButton("🚀 开始自动截图 (F9)")
        self.btn_run.setObjectName("btnRun")
        self.btn_run.setFixedHeight(38)
        self.btn_run.setFont(QFont("Microsoft YaHei", 10, QFont.Weight.Bold))
        self.btn_run.clicked.connect(self.start_automation)
        bar.addWidget(self.btn_run)

        self.btn_stop = QPushButton("⏹️ 停止运行 (F10)")
        self.btn_stop.setObjectName("btnStop")
        self.btn_stop.setFixedHeight(38)
        self.btn_stop.setFont(QFont("Microsoft YaHei", 10, QFont.Weight.Bold))
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self.stop_automation)
        bar.addWidget(self.btn_stop)

        bar.addStretch()

        # OCR 引擎状态显示
        self.lbl_ocr_status = QLabel()
        self._update_ocr_status_ui()
        bar.addWidget(self.lbl_ocr_status)

        # 置顶与最小化选项
        self.cb_topmost = QCheckBox("窗口置顶")
        self.cb_topmost.toggled.connect(self._toggle_topmost)
        bar.addWidget(self.cb_topmost)

        self.cb_minimize_on_run = QCheckBox("运行前自动最小化")
        self.cb_minimize_on_run.setChecked(True)
        bar.addWidget(self.cb_minimize_on_run)

        return bar

    def _update_ocr_status_ui(self):
        engine = get_ocr_engine()
        if engine.is_available():
            self.lbl_ocr_status.setText("🟢 OCR引擎: 就绪")
            self.lbl_ocr_status.setStyleSheet("color: #28a745; font-weight: bold; background: #e8f5e9; border: 1px solid #c8e6c9; border-radius: 4px; padding: 4px 8px;")
        else:
            err = engine.init_error or "未就绪"
            self.lbl_ocr_status.setText(f"🔴 OCR未就绪: {err[:20]}")
            self.lbl_ocr_status.setStyleSheet("color: #c62828; font-weight: bold; background: #ffebee; border: 1px solid #ffcdd2; border-radius: 4px; padding: 4px 8px;")

    def _create_left_panel(self) -> QWidget:
        """左侧面板：标定区 + 构件列表区"""
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(10)

        # --- 区域与工况标定卡片 ---
        grp_calib = QGroupBox("步骤 1：区域与工况标定")
        calib_layout = QGridLayout(grp_calib)
        calib_layout.setHorizontalSpacing(10)
        calib_layout.setVerticalSpacing(8)

        # 0. 一键自动识别内力图 UI 按钮
        btn_auto_detect_ui = QPushButton("⚡ 一键自动识别内力图UI (免手动标定)")
        btn_auto_detect_ui.setStyleSheet("background-color: #0969da; color: white; font-weight: bold; padding: 7px 12px; font-size: 13px; border-radius: 4px;")
        btn_auto_detect_ui.clicked.connect(self._auto_detect_diagram_ui_action)
        calib_layout.addWidget(btn_auto_detect_ui, 0, 0, 1, 3)

        # 1. 挠度图区域
        btn_snip_deflection = QPushButton("🎯 框选挠度图区域")
        btn_snip_deflection.clicked.connect(self._snip_deflection_region)
        self.lbl_deflection_region = QLabel("未标定")
        self.lbl_deflection_region.setStyleSheet("color: #d9534f; font-weight: bold;")
        btn_preview_deflection = QPushButton("👁️ 预览截图")
        btn_preview_deflection.setMinimumWidth(85)
        btn_preview_deflection.clicked.connect(self._preview_deflection_current)
        calib_layout.addWidget(btn_snip_deflection, 1, 0)
        calib_layout.addWidget(self.lbl_deflection_region, 1, 1)
        calib_layout.addWidget(btn_preview_deflection, 1, 2)

        # 2. OCR 区域
        btn_snip_ocr = QPushButton("🎯 框选OCR数值区域")
        btn_snip_ocr.clicked.connect(self._snip_ocr_region)
        self.lbl_ocr_region = QLabel("未标定")
        self.lbl_ocr_region.setStyleSheet("color: #d9534f; font-weight: bold;")
        btn_test_ocr = QPushButton("🔍 测试OCR")
        btn_test_ocr.setMinimumWidth(85)
        btn_test_ocr.clicked.connect(self._test_ocr_current)
        calib_layout.addWidget(btn_snip_ocr, 2, 0)
        calib_layout.addWidget(self.lbl_ocr_region, 2, 1)
        calib_layout.addWidget(btn_test_ocr, 2, 2)

        # 3. 工况位置
        btn_pick_case = QPushButton("📍 录入工况位置 (双击处)")
        btn_pick_case.clicked.connect(self._pick_case_pos)
        self.lbl_case_pos = QLabel("未标定")
        self.lbl_case_pos.setStyleSheet("color: #d9534f; font-weight: bold;")
        self.lbl_anchor_status = QLabel("⚪ 未锚定弹窗")
        self.lbl_anchor_status.setStyleSheet("color: #666; font-size: 11px;")
        calib_layout.addWidget(btn_pick_case, 3, 0)
        calib_layout.addWidget(self.lbl_case_pos, 3, 1)
        calib_layout.addWidget(self.lbl_anchor_status, 3, 2)

        # 4. 工况数量
        lbl_case_cnt = QLabel("工况数量:")
        self.spin_case_cnt = QSpinBox()
        self.spin_case_cnt.setRange(1, 100)
        self.spin_case_cnt.setValue(8)
        self.spin_case_cnt.valueChanged.connect(self._update_case_hint)
        self.lbl_case_hint = QLabel("需切换 7 次")
        self.lbl_case_hint.setStyleSheet("color: #666;")
        case_cnt_box = QHBoxLayout()
        case_cnt_box.addWidget(lbl_case_cnt)
        case_cnt_box.addWidget(self.spin_case_cnt)
        case_cnt_box.addWidget(self.lbl_case_hint)
        case_cnt_box.addStretch()
        calib_layout.addLayout(case_cnt_box, 4, 0, 1, 3)

        calib_layout.setColumnStretch(0, 0)
        calib_layout.setColumnStretch(1, 1)
        calib_layout.setColumnStretch(2, 0)

        layout.addWidget(grp_calib)

        # --- 框架构件录入卡片 ---
        grp_comp = QGroupBox("步骤 2：框架构件录入与显示模式配置")
        comp_layout = QVBoxLayout(grp_comp)
        comp_layout.setSpacing(6)

        # 表格上方小操作栏
        comp_bar = QHBoxLayout()
        btn_interactive_pick = QPushButton("🎯 选杆件交互录入 (按回车)")
        btn_interactive_pick.setStyleSheet("color: white; background-color: #2da44e; font-weight: bold; padding: 4px 10px;")
        btn_interactive_pick.setToolTip("点击后在 SAP2000 中点击目标构件并按【回车】（或直接右键打开内力图），系统自动提取杆件ID与坐标，无需手动输入！")
        btn_interactive_pick.clicked.connect(lambda: self._start_interactive_pick_component(None))

        btn_load_selected = QPushButton("🔄 同步SAP2000已选杆件")
        btn_load_selected.setStyleSheet("color: #0969da; font-weight: bold;")
        btn_load_selected.setToolTip("从 SAP2000 插件导出的选择集中直接同步已选构件（选几个录几个，不产生多余构件）")
        btn_load_selected.clicked.connect(self._load_selected_sap2000_frames_action)

        btn_add_comp = QPushButton("➕ 手动添加")
        btn_add_comp.clicked.connect(self._add_component_row)
        btn_del_comp = QPushButton("🗑️ 删除选中")
        btn_del_comp.clicked.connect(self._delete_selected_component)
        btn_reset_comp = QPushButton("↺ 演示预设")
        btn_reset_comp.clicked.connect(self._reset_default_components)

        comp_bar.addWidget(btn_interactive_pick)
        comp_bar.addWidget(btn_load_selected)
        comp_bar.addWidget(btn_add_comp)
        comp_bar.addWidget(btn_del_comp)
        comp_bar.addStretch()
        comp_bar.addWidget(btn_reset_comp)
        comp_layout.addLayout(comp_bar)

        # 构件配置表格 (6列: 启用, 构件名称, 杆件ID/编号, 挠度显示模式, 屏幕坐标(备用), 操作)
        self.table_comp = QTableWidget()
        self.table_comp.setColumnCount(6)
        self.table_comp.setHorizontalHeaderLabels(["启用", "构件名称", "杆件ID/编号", "挠度显示模式", "屏幕坐标(备用)", "操作"])
        self.table_comp.horizontalHeader().setMinimumSectionSize(60)
        self.table_comp.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table_comp.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self.table_comp.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Interactive)
        self.table_comp.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        self.table_comp.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.table_comp.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.table_comp.setColumnWidth(1, 105)
        self.table_comp.setColumnWidth(2, 95)
        self.table_comp.setColumnWidth(3, 115)
        self.table_comp.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        comp_layout.addWidget(self.table_comp)

        layout.addWidget(grp_comp, 1)

        # --- 高级参数折叠卡片 ---
        grp_params = QGroupBox("步骤 3：键盘与静默运行高级设置")
        params_layout = QGridLayout(grp_params)
        params_layout.setHorizontalSpacing(8)
        params_layout.setVerticalSpacing(4)

        params_layout.addWidget(QLabel("Tab 到相对于两端次数:"), 0, 0)
        self.spin_tab_cnt = QSpinBox()
        self.spin_tab_cnt.setRange(1, 30)
        self.spin_tab_cnt.setValue(10)
        params_layout.addWidget(self.spin_tab_cnt, 0, 1)

        params_layout.addWidget(QLabel("右键开窗延时 (秒):"), 0, 2)
        self.spin_win_open_delay = QDoubleSpinBox()
        self.spin_win_open_delay.setRange(0.2, 5.0)
        self.spin_win_open_delay.setSingleStep(0.1)
        self.spin_win_open_delay.setValue(1.0)
        params_layout.addWidget(self.spin_win_open_delay, 0, 3)

        params_layout.addWidget(QLabel("工况切换等待 (秒):"), 1, 0)
        self.spin_case_switch_delay = QDoubleSpinBox()
        self.spin_case_switch_delay.setRange(0.1, 3.0)
        self.spin_case_switch_delay.setSingleStep(0.05)
        self.spin_case_switch_delay.setValue(0.45)
        params_layout.addWidget(self.spin_case_switch_delay, 1, 1)

        params_layout.addWidget(QLabel("关闭弹窗方式:"), 1, 2)
        self.combo_close_method = QComboBox()
        self.combo_close_method.addItems(["按 Enter 键", "点击完成按钮(需录入)", "两者同时执行"])
        params_layout.addWidget(self.combo_close_method, 1, 3)

        btn_pick_close = QPushButton("📍 录入完成按钮")
        btn_pick_close.clicked.connect(self._pick_close_btn_pos)
        self.lbl_close_pos = QLabel("未标定")
        params_layout.addWidget(btn_pick_close, 2, 0)
        params_layout.addWidget(self.lbl_close_pos, 2, 1)

        params_layout.addWidget(QLabel("工况切换按键:"), 2, 2)
        self.combo_case_switch_method = QComboBox()
        self.combo_case_switch_method.addItem("方向键向下 (Down - 推荐标准)", "down")
        self.combo_case_switch_method.addItem("方向键向右 (Right - 兼容)", "right")
        self.combo_case_switch_method.addItem("鼠标向下滚轮 (Scroll Down)", "scroll_down")
        self.combo_case_switch_method.currentIndexChanged.connect(self._save_ui_to_config)
        params_layout.addWidget(self.combo_case_switch_method, 2, 3)

        # 静默运行模式复选框
        self.chk_silent_mode = QCheckBox("🤫 静默后台运行 (不抢占鼠标键盘光标，允许同时处理其他工作)")
        self.chk_silent_mode.setChecked(self.cfg_mgr.get("silent_mode", True))
        self.chk_silent_mode.setStyleSheet("color: #0969da; font-weight: bold; font-size: 12px;")
        self.chk_silent_mode.stateChanged.connect(self._on_silent_mode_changed)
        params_layout.addWidget(self.chk_silent_mode, 3, 0, 1, 4)

        layout.addWidget(grp_params)

        return panel

    def _create_right_panel(self) -> QWidget:
        """右侧面板：实时采集结果表格 + 日志控制台"""
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(8, 0, 0, 0)
        layout.setSpacing(10)

        # 结果表格
        grp_results = QGroupBox("采集结果数据表 (双击查看大图)")
        res_layout = QVBoxLayout(grp_results)

        self.table_results = QTableWidget()
        self.table_results.setColumnCount(7)
        self.table_results.setHorizontalHeaderLabels([
            "序号", "构件名称", "工况", "模式", "挠度值(mm)", "原始OCR文本", "截图"
        ])
        self.table_results.horizontalHeader().setMinimumSectionSize(50)
        self.table_results.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table_results.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self.table_results.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table_results.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        self.table_results.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Interactive)
        self.table_results.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.table_results.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeMode.ResizeToContents)
        self.table_results.setColumnWidth(1, 110)
        self.table_results.setColumnWidth(3, 105)
        self.table_results.setColumnWidth(4, 95)
        self.table_results.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table_results.cellDoubleClicked.connect(self._on_result_table_double_click)
        res_layout.addWidget(self.table_results)

        # 结果导出控制栏
        export_bar = QHBoxLayout()
        self.btn_export_excel = QPushButton("📊 导出 Excel")
        self.btn_export_excel.clicked.connect(self._export_excel_manual)
        self.btn_export_csv = QPushButton("📄 导出 CSV")
        self.btn_export_csv.clicked.connect(self._export_csv_manual)
        self.btn_open_folder = QPushButton("📂 打开输出文件夹")
        self.btn_open_folder.clicked.connect(self._open_output_folder)
        btn_clear_results = QPushButton("🗑️ 清空表格")
        btn_clear_results.clicked.connect(lambda: self.table_results.setRowCount(0))

        export_bar.addWidget(self.btn_export_excel)
        export_bar.addWidget(self.btn_export_csv)
        export_bar.addWidget(self.btn_open_folder)
        export_bar.addStretch()
        export_bar.addWidget(btn_clear_results)
        res_layout.addLayout(export_bar)

        # 📋 SAP2000 计算书回填控制面板
        grp_calc = QGroupBox("📋 SAP2000 计算书自动回填 (原生单元格图片 & 极值回填)")
        calc_layout = QVBoxLayout(grp_calc)
        calc_layout.setSpacing(6)
        calc_layout.setContentsMargins(10, 8, 10, 8)

        # 路径选择行
        row_path = QHBoxLayout()
        row_path.setSpacing(6)
        row_path.addWidget(QLabel("计算书路径:"))
        self.txt_calc_book_path = QLineEdit()
        self.txt_calc_book_path.setText(self.cfg_mgr.get("calc_book_path", ""))
        self.txt_calc_book_path.setPlaceholderText("选择或输入 SAP2000 计算书 (.xlsx) 路径...")
        self.txt_calc_book_path.textChanged.connect(self._on_calc_path_changed)
        row_path.addWidget(self.txt_calc_book_path, 1)

        self.btn_browse_calc = QPushButton("📂 浏览...")
        self.btn_browse_calc.setMinimumWidth(80)
        self.btn_browse_calc.clicked.connect(self._browse_calc_book_path)
        row_path.addWidget(self.btn_browse_calc)

        self.btn_detect_excel = QPushButton("🔍 检测活动Excel")
        self.btn_detect_excel.setMinimumWidth(110)
        self.btn_detect_excel.clicked.connect(self._detect_running_excel_book)
        row_path.addWidget(self.btn_detect_excel)
        calc_layout.addLayout(row_path)

        # 回填范围与一键执行行
        row_act = QHBoxLayout()
        row_act.setSpacing(6)
        row_act.addWidget(QLabel("回填范围:"))
        self.combo_fill_mode = QComboBox()
        self.combo_fill_mode.addItem("✨ 全部回填 (《详细版》5构件分项 + 《截图区》各工况汇总)", "all")
        self.combo_fill_mode.addItem("📑 仅回填《详细版》(5个构件分项图与校核数值)", "detail")
        self.combo_fill_mode.addItem("📊 仅回填《截图区》(8个工况控制挠度图与数值汇总)", "summary")
        current_mode = self.cfg_mgr.get("fill_mode", "all")
        idx = self.combo_fill_mode.findData(current_mode)
        if idx >= 0:
            self.combo_fill_mode.setCurrentIndex(idx)
        self.combo_fill_mode.currentIndexChanged.connect(self._on_fill_mode_changed)
        row_act.addWidget(self.combo_fill_mode, 1)

        self.btn_fill_calc = QPushButton("📥 一键回填到计算书")
        self.btn_fill_calc.setObjectName("btnFillCalc")
        self.btn_fill_calc.setMinimumWidth(150)
        self.btn_fill_calc.clicked.connect(lambda: self._start_excel_fill_action())
        row_act.addWidget(self.btn_fill_calc)
        calc_layout.addLayout(row_act)

        res_layout.addWidget(grp_calc)

        layout.addWidget(grp_results, 6)

        # 日志控制台
        grp_log = QGroupBox("实时运行日志")
        log_layout = QVBoxLayout(grp_log)
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setObjectName("txtLog")
        log_layout.addWidget(self.txt_log)

        layout.addWidget(grp_log, 4)

        return panel

    def _create_bottom_bar(self) -> QHBoxLayout:
        bar = QHBoxLayout()
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFixedHeight(22)

        self.lbl_status = QLabel("就绪 (按 F9 或点击'开始自动截图'运行，按 F10 紧急停止)")
        self.lbl_status.setFont(QFont("Microsoft YaHei", 9))

        bar.addWidget(self.lbl_status, 1)
        bar.addWidget(self.progress_bar, 1)
        return bar

    # ================= 样式美化 =================

    def _apply_style(self):
        """应用现代化质感样式表"""
        qss = """
        QWidget {
            font-family: "Microsoft YaHei", "Segoe UI", sans-serif;
            font-size: 13px;
            color: #2b2b2b;
        }
        QMainWindow {
            background-color: #f7f9fa;
        }
        QGroupBox {
            font-weight: bold;
            border: 1px solid #d0d7de;
            border-radius: 6px;
            margin-top: 10px;
            padding-top: 14px;
            background-color: #ffffff;
        }
        QGroupBox::title {
            subcontrol-origin: margin;
            subcontrol-position: top left;
            left: 10px;
            padding: 0 4px;
            color: #0969da;
        }
        QPushButton {
            background-color: #f6f8fa;
            border: 1px solid #d0d7de;
            border-radius: 4px;
            padding: 5px 12px;
            font-weight: 500;
        }
        QPushButton:hover {
            background-color: #f3f4f6;
            border-color: #0969da;
        }
        QPushButton:pressed {
            background-color: #ebecf0;
        }
        QPushButton#btnRun {
            background-color: #2da44e;
            color: white;
            border: 1px solid #2c974b;
        }
        QPushButton#btnRun:hover {
            background-color: #2c974b;
        }
        QPushButton#btnRun:disabled {
            background-color: #94d3a2;
            color: #f0f0f0;
        }
        QPushButton#btnStop {
            background-color: #cf222e;
            color: white;
            border: 1px solid #b62324;
        }
        QPushButton#btnStop:hover {
            background-color: #b62324;
        }
        QPushButton#btnStop:disabled {
            background-color: #e89ea2;
        }
        QPushButton#btnFillCalc {
            background-color: #1a7f37;
            color: white;
            font-weight: bold;
            border: 1px solid #116327;
        }
        QPushButton#btnFillCalc:hover {
            background-color: #2da44e;
        }
        QPushButton#btnFillCalc:disabled {
            background-color: #94d3a2;
            color: #f0f0f0;
        }
        QTableWidget {
            background-color: #ffffff;
            border: 1px solid #d0d7de;
            gridline-color: #f0f2f5;
            border-radius: 4px;
        }
        QHeaderView::section {
            background-color: #f6f8fa;
            border: none;
            border-bottom: 1px solid #d0d7de;
            padding: 4px 6px;
            font-weight: bold;
            color: #57606a;
        }
        QTextEdit#txtLog {
            background-color: #1e1e1e;
            color: #d4d4d4;
            font-family: "Consolas", monospace;
            font-size: 12px;
            border: 1px solid #333333;
            border-radius: 4px;
        }
        QProgressBar {
            border: 1px solid #d0d7de;
            border-radius: 4px;
            text-align: center;
            background-color: #ffffff;
        }
        QProgressBar::chunk {
            background-color: #2da44e;
            border-radius: 3px;
        }
        """
        self.setStyleSheet(qss)

    def _toggle_topmost(self, checked: bool):
        flags = self.windowFlags()
        if checked:
            self.setWindowFlags(flags | Qt.WindowType.WindowStaysOnTopHint)
        else:
            self.setWindowFlags(flags & ~Qt.WindowType.WindowStaysOnTopHint)
        self.show()

    # ================= 配置加载与保存 =================

    def _load_config_to_ui(self):
        """将配置文件数据加载到界面控件"""
        cfg = self.cfg_mgr.config

        # 挠度图区域
        d_reg = cfg.get("deflection_region")
        rel_d = cfg.get("rel_deflection_region")
        if d_reg:
            txt = f"X:{d_reg[0]}, Y:{d_reg[1]}, {d_reg[2]}×{d_reg[3]}"
            if rel_d:
                txt += f" (相对: +{rel_d[0]},+{rel_d[1]})"
            self.lbl_deflection_region.setText(txt)
            self.lbl_deflection_region.setStyleSheet("color: #28a745; font-weight: bold;")
        else:
            self.lbl_deflection_region.setText("未标定")
            self.lbl_deflection_region.setStyleSheet("color: #d9534f; font-weight: bold;")

        # OCR 区域
        o_reg = cfg.get("ocr_region")
        rel_o = cfg.get("rel_ocr_region")
        if o_reg:
            txt = f"X:{o_reg[0]}, Y:{o_reg[1]}, {o_reg[2]}×{o_reg[3]}"
            if rel_o:
                txt += f" (相对: +{rel_o[0]},+{rel_o[1]})"
            self.lbl_ocr_region.setText(txt)
            self.lbl_ocr_region.setStyleSheet("color: #28a745; font-weight: bold;")
        else:
            self.lbl_ocr_region.setText("未标定")
            self.lbl_ocr_region.setStyleSheet("color: #d9534f; font-weight: bold;")

        # 工况位置
        c_pos = cfg.get("case_pos")
        rel_c = cfg.get("rel_case_pos")
        if c_pos:
            txt = f"X:{c_pos[0]}, Y:{c_pos[1]}"
            if rel_c:
                txt += f" (相对: +{rel_c[0]},+{rel_c[1]})"
            self.lbl_case_pos.setText(txt)
            self.lbl_case_pos.setStyleSheet("color: #28a745; font-weight: bold;")
        else:
            self.lbl_case_pos.setText("未标定")
            self.lbl_case_pos.setStyleSheet("color: #d9534f; font-weight: bold;")

        # 完成按钮位置
        cl_pos = cfg.get("close_btn_pos")
        rel_cl = cfg.get("rel_close_pos")
        if cl_pos:
            txt = f"X:{cl_pos[0]}, Y:{cl_pos[1]}"
            if rel_cl:
                txt += f" (相对: +{rel_cl[0]},+{rel_cl[1]})"
            self.lbl_close_pos.setText(txt)
        else:
            self.lbl_close_pos.setText("未标定 (按Enter)")

        self._update_anchor_status_ui()

        # 工况数
        self.spin_case_cnt.setValue(int(cfg.get("case_count", 8)))
        self._update_case_hint(self.spin_case_cnt.value())

        # 高级设置
        self.spin_tab_cnt.setValue(int(cfg.get("tab_count", 10)))
        delays = cfg.get("delays", {})
        self.spin_win_open_delay.setValue(float(delays.get("window_open", 1.0)))
        self.spin_case_switch_delay.setValue(float(delays.get("case_switch", 0.45)))
        self.cb_minimize_on_run.setChecked(cfg.get("minimize_on_run", True))
        if hasattr(self, "chk_silent_mode"):
            self.chk_silent_mode.setChecked(bool(cfg.get("silent_mode", False)))
        if hasattr(self, "combo_case_switch_method"):
            cur_m = cfg.get("case_switch_method", "down")
            idx = self.combo_case_switch_method.findData(cur_m)
            if idx >= 0:
                self.combo_case_switch_method.setCurrentIndex(idx)

        # 加载构件列表
        comps = cfg.get("components", DEFAULT_COMPONENTS)
        self._populate_component_table(comps)

    def _save_ui_to_config(self):
        """将界面当前状态保存到配置文件"""
        cfg = self.cfg_mgr.config
        cfg["case_count"] = self.spin_case_cnt.value()
        cfg["tab_count"] = self.spin_tab_cnt.value()
        cfg["delays"]["window_open"] = self.spin_win_open_delay.value()
        cfg["delays"]["case_switch"] = self.spin_case_switch_delay.value()
        cfg["minimize_on_run"] = self.cb_minimize_on_run.isChecked()
        if hasattr(self, "chk_silent_mode"):
            cfg["silent_mode"] = self.chk_silent_mode.isChecked()
        if hasattr(self, "combo_case_switch_method"):
            cfg["case_switch_method"] = self.combo_case_switch_method.currentData() or "down"

        # 构件列表
        comps = []
        for r in range(self.table_comp.rowCount()):
            cb_item = self.table_comp.item(r, 0)
            enabled = (cb_item.checkState() == Qt.CheckState.Checked) if cb_item else True

            name_item = self.table_comp.item(r, 1)
            name = name_item.text().strip() if name_item else f"构件_{r+1}"

            id_item = self.table_comp.item(r, 2)
            frame_id = id_item.text().strip() if id_item else ""

            combo_mode: QComboBox = self.table_comp.cellWidget(r, 3)
            display_mode = combo_mode.currentText() if combo_mode else "相对于两端"

            coord_item = self.table_comp.item(r, 4)
            pos = coord_item.data(Qt.ItemDataRole.UserRole) if coord_item else None

            comps.append({
                "id": r + 1,
                "name": name,
                "frame_id": frame_id,
                "pos": pos,
                "display_mode": display_mode,
                "enabled": enabled
            })
        cfg["components"] = comps
        self.cfg_mgr.save()

    def _on_silent_mode_changed(self, state: int):
        is_silent = bool(state == Qt.CheckState.Checked.value or state == 2)
        self.cfg_mgr.set("silent_mode", is_silent)
        self.log_info(f"静默运行模式已切换为: {'【开启】(后台无感点击/按键，不干扰鼠标键盘)' if is_silent else '【关闭】(前台常规执行)'}")

    def _update_case_hint(self, val: int):
        self.lbl_case_hint.setText(f"需切换 {val - 1} 次")

    # ================= 构件表格操作 =================

    def _populate_component_table(self, comps: List[Dict[str, Any]]):
        self.table_comp.setRowCount(0)
        for comp in comps:
            self._add_component_row(comp)

    def _add_component_row(self, comp_data: Optional[Dict[str, Any]] = None):
        r = self.table_comp.rowCount()
        self.table_comp.insertRow(r)

        if comp_data is None:
            comp_data = {
                "name": "新框架构件",
                "frame_id": "",
                "display_mode": "相对于两端",
                "pos": None,
                "enabled": True
            }

        # 0. 启用 CheckBox
        item_check = QTableWidgetItem()
        item_check.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
        item_check.setCheckState(Qt.CheckState.Checked if comp_data.get("enabled", True) else Qt.CheckState.Unchecked)
        self.table_comp.setItem(r, 0, item_check)

        # 1. 构件名称
        item_name = QTableWidgetItem(comp_data.get("name", f"构件_{r+1}"))
        self.table_comp.setItem(r, 1, item_name)

        # 2. 杆件ID/编号
        fid = str(comp_data.get("frame_id", "") or "").strip()
        item_id = QTableWidgetItem(fid)
        item_id.setToolTip("输入 SAP2000 中该杆件的编号 (例如 28, 37-1)。系统将优先按此ID自动对准构件！")
        self.table_comp.setItem(r, 2, item_id)

        # 3. 挠度显示模式下拉框
        combo_mode = QComboBox()
        combo_mode.addItems(["相对于两端", "相对最小值", "绝对"])
        current_mode = comp_data.get("display_mode", "相对于两端")
        idx = combo_mode.findText(current_mode)
        if idx >= 0:
            combo_mode.setCurrentIndex(idx)
        self.table_comp.setCellWidget(r, 3, combo_mode)

        # 4. 屏幕坐标显示 (备用)
        pos = comp_data.get("pos")
        item_pos = QTableWidgetItem()
        item_pos.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        if pos:
            item_pos.setText(f"({pos[0]}, {pos[1]})")
            item_pos.setForeground(QtGui.QBrush(QColor("#28a745")))
            item_pos.setData(Qt.ItemDataRole.UserRole, pos)
        else:
            if fid:
                item_pos.setText(f"未录入 (按ID【{fid}】自动定位)")
                item_pos.setForeground(QtGui.QBrush(QColor("#0969da")))
            else:
                item_pos.setText("未录入坐标")
                item_pos.setForeground(QtGui.QBrush(QColor("#d9534f")))
            item_pos.setData(Qt.ItemDataRole.UserRole, None)
        item_pos.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
        self.table_comp.setItem(r, 4, item_pos)

        # 5. 操作按钮：交互录入
        btn_pick = QPushButton("🎯 交互录入")
        btn_pick.setStyleSheet("padding: 2px 8px; font-size: 12px; color: #0969da; font-weight: bold;")
        btn_pick.setToolTip("点击后在 SAP2000 中点击该杆件按回车（或直接右键），系统自动提取其ID与坐标，无需手动输入！")
        btn_pick.clicked.connect(self._on_comp_pick_btn_clicked)
        self.table_comp.setCellWidget(r, 5, btn_pick)

    def _on_comp_pick_btn_clicked(self):
        """动态查找到被点击按钮所在的实时行号并启动交互录入"""
        btn = self.sender()
        if not btn:
            return
        for r in range(self.table_comp.rowCount()):
            if self.table_comp.cellWidget(r, 5) == btn:
                self._start_interactive_pick_component(row=r)
                return

    def _delete_selected_component(self):
        curr_row = self.table_comp.currentRow()
        if curr_row >= 0:
            self.table_comp.removeRow(curr_row)
            self._save_ui_to_config()

    def _reset_default_components(self):
        reply = QMessageBox.question(
            self, "确认加载演示预设",
            "是否加载系统默认 5 个经典演示构件预设？(包含导轨跨中、悬臂，承重梁跨中、悬臂，桁悬臂)",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self._populate_component_table(DEMO_COMPONENTS)
            self._save_ui_to_config()

    # ================= 智能一键识别与构件定位 =================

    def _auto_detect_diagram_ui_action(self):
        """一键自动识别'框架内力图'弹窗内的全部 UI 区域并高精度锚定"""
        from diagram_detector import auto_detect_diagram_ui
        res = auto_detect_diagram_ui()
        if not res:
            QMessageBox.information(
                self, "未检测到内力图弹窗",
                "请先在 SAP2000 中右键点击任意构件打开【框架内力图】弹窗！\n\n"
                "只要弹窗打开在屏幕上，点击此按钮系统将自动 1 秒识别全部 4 项区域并完成高精度锚定。"
            )
            return

        cfg = self.cfg_mgr.config
        cfg["deflection_region"] = res["deflection_region"]
        cfg["rel_deflection_region"] = res["rel_deflection_region"]
        cfg["ocr_region"] = res["ocr_region"]
        cfg["rel_ocr_region"] = res["rel_ocr_region"]
        cfg["case_pos"] = res["case_pos"]
        cfg["rel_case_pos"] = res["rel_case_pos"]
        cfg["close_btn_pos"] = res["close_btn_pos"]
        cfg["rel_close_pos"] = res["rel_close_pos"]
        cfg["diagram_win_size"] = res["diagram_win_size"]
        self.cfg_mgr.save()

        self._load_config_to_ui()
        self.log_info(
            f"⚡ [一键识别成功] 已精准锁定内力图弹窗 (HWND: {res['hwnd']})！\n"
            f"  - 挠度图区域: {res['deflection_region']} (相对: +{res['rel_deflection_region'][0]},+{res['rel_deflection_region'][1]})\n"
            f"  - OCR数值区域: {res['ocr_region']} (相对: +{res['rel_ocr_region'][0]},+{res['rel_ocr_region'][1]})\n"
            f"  - 工况位置: {res['case_pos']}, 完成按钮: {res['close_btn_pos']}"
        )

        QMessageBox.information(
            self, "一键识别成功",
            f"已自动识别并锁定内力图弹窗！\n\n"
            f"• 挠度图区域: X={res['deflection_region'][0]}, Y={res['deflection_region'][1]} ({res['deflection_region'][2]}×{res['deflection_region'][3]})\n"
            f"• OCR数值区域: X={res['ocr_region'][0]}, Y={res['ocr_region'][1]}\n"
            f"• 工况位置: X={res['case_pos'][0]}, Y={res['case_pos'][1]}\n"
            f"• 完成按钮: X={res['close_btn_pos'][0]}, Y={res['close_btn_pos'][1]}\n\n"
            f"点击确定后将立即弹出截图核对框供您确认。"
        )
        self._preview_deflection_current()

    def _load_selected_sap2000_frames_action(self):
        """从 SAP2000 插件导出的选择集中直接同步选中的杆件编号 (选几个录几个，绝不多出构件)"""
        import json
        model_data_file = os.path.abspath("sap2000_model_data.json")
        selected_frames = []

        if os.path.exists(model_data_file):
            try:
                with open(model_data_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    selected_frames = data.get("selected_frames", [])
            except Exception as e:
                self.log_info(f"读取 sap2000_model_data.json 警告: {e}")

        if not selected_frames:
            QMessageBox.information(
                self, "读取选中杆件提示",
                "未检测到 SAP2000 插件导出的选中杆件。\n\n"
                "推荐使用以下操作录入：\n"
                "1. 点击上方【🎯 选杆件交互录入 (按回车)】：直接在 SAP2000 中点击目标杆件并按回车（或直接右键），系统自动提取杆件ID与坐标！\n"
                "2. 或在 SAP2000 中框选目标杆件，点击菜单【工具(Tools)】->【挠度截图工具】启动，将自动同步所选杆件。"
            )
            return

        # 清空已有列表，确保仅保留用户实际选择的杆件（彻底解决'多出很多个'的问题！）
        self.table_comp.setRowCount(0)

        for fid in selected_frames:
            fid_str = str(fid).strip()
            if not fid_str:
                continue
            new_comp = {
                "name": f"杆件_{fid_str}",
                "frame_id": fid_str,
                "display_mode": "相对于两端",
                "pos": None,
                "enabled": True
            }
            self._add_component_row(new_comp)

        self._save_ui_to_config()
        self.log_info(f"✓ 成功同步 SAP2000 选中杆件！共 {len(selected_frames)} 个杆件编号: {selected_frames}")
        QMessageBox.information(
            self, "同步成功",
            f"已成功同步 {len(selected_frames)} 个选中杆件：{', '.join([str(x) for x in selected_frames[:10]])}...\n\n"
            f"当前构件清单已与 SAP2000 保持一致！\n"
            f"您可直接点击【开始自动截图 (F9)】或使用【🎯 交互录入】标定坐标。"
        )

    def _auto_detect_viewport_frames_action(self):
        """自动扫描视口中可见的构件编号及其中点屏幕坐标"""
        from diagram_detector import auto_detect_viewport_frames
        self.hide()
        QtCore.QThread.msleep(200)
        frames = auto_detect_viewport_frames()
        self.show()
        self.activateWindow()

        if not frames:
            QMessageBox.information(
                self, "视口扫描提示",
                "未在 SAP2000 视口中自动扫描到清晰的杆件编号。\n\n"
                "可能原因与建议：\n"
                "1. 请确保 SAP2000 主窗口未被最小化且处于结构视图显示状态；\n"
                "2. 若构件编号未开启显示，可在 SAP2000 中按快捷键 Ctrl+W 勾选'Labels(标签)'；\n"
                "3. 您可以点击【按编号自动定位】输入杆件编号直接匹配；\n"
                "4. 您也可以随时使用右侧【📍 录入坐标】按钮手动在屏幕上点击构件。"
            )
            return

        detected_list = list(frames.keys())
        msg = f"成功在视口中识别到 {len(frames)} 个构件标签: " + ", ".join(detected_list[:12])
        if len(detected_list) > 12:
            msg += "..."
        self.log_info(f"⚡ [视口识别] 发现构件: {detected_list}")

        # 尝试与表格中的构件进行智能名称匹配
        matched_count = 0
        for r in range(self.table_comp.rowCount()):
            name = self.table_comp.item(r, 1).text().strip()
            id_item = self.table_comp.item(r, 2)
            cur_id = id_item.text().strip() if id_item else ""

            matched_id = None
            matched_pos = None

            if cur_id and cur_id in frames:
                matched_id = cur_id
                matched_pos = frames[cur_id]
            elif name in frames:
                matched_id = name
                matched_pos = frames[name]
            else:
                for k, pos in frames.items():
                    if k in name or name in k:
                        matched_id = k
                        matched_pos = pos
                        break

            if matched_pos:
                if id_item and not cur_id and matched_id:
                    id_item.setText(matched_id)
                coord_item = self.table_comp.item(r, 4)
                if coord_item:
                    coord_item.setText(f"X:{matched_pos[0]}, Y:{matched_pos[1]} (自动)")
                    coord_item.setData(Qt.ItemDataRole.UserRole, list(matched_pos))
                    coord_item.setForeground(QtGui.QColor("#0969da"))
                matched_count += 1

        self._save_ui_to_config()
        QMessageBox.information(
            self, "视口构件识别完成",
            f"{msg}\n\n已自动匹配并填入表格中 {matched_count} 个构件的屏幕坐标与编号！\n"
            f"对于未自动匹配的构件，您可以点击【按编号自动定位】或手动点击录入。"
        )

    def _locate_by_label_action(self):
        """让用户输入构件编号，自动在视口中查找并定位"""
        curr_row = self.table_comp.currentRow()
        if curr_row < 0:
            QMessageBox.warning(self, "提示", "请先在表格中点击选中一行要定位的构件！")
            return

        comp_name = self.table_comp.item(curr_row, 1).text().strip()
        label, ok = QtWidgets.QInputDialog.getText(
            self, "按构件编号定位", f"请输入【{comp_name}】在 SAP2000 中的杆件编号 (例如: 28, 37-1):",
            text=""
        )
        if not ok or not label.strip():
            return

        label = label.strip()
        from diagram_detector import auto_detect_viewport_frames
        self.hide()
        QtCore.QThread.msleep(200)
        frames = auto_detect_viewport_frames()
        self.show()
        self.activateWindow()

        if label in frames:
            pos = frames[label]
            id_item = self.table_comp.item(curr_row, 2)
            if id_item:
                id_item.setText(label)
            coord_item = self.table_comp.item(curr_row, 4)
            if coord_item:
                coord_item.setText(f"X:{pos[0]}, Y:{pos[1]} (编号{label})")
                coord_item.setData(Qt.ItemDataRole.UserRole, list(pos))
                coord_item.setForeground(QtGui.QColor("#0969da"))
            self._save_ui_to_config()
            self.log_info(f"已按编号【{label}】自动定位到坐标: X={pos[0]}, Y={pos[1]}")
            QMessageBox.information(self, "定位成功", f"构件【{comp_name}】已成功自动匹配到编号【{label}】坐标: X={pos[0]}, Y={pos[1]}")
        else:
            avail = ", ".join(list(frames.keys())[:10]) if frames else "无"
            QMessageBox.warning(
                self, "未找到该编号",
                f"在当前视口中未检测到编号【{label}】。\n"
                f"已检测到的编号有: {avail}...\n"
                f"您可以点击【📍 录入坐标】手动在屏幕上单击该构件。"
            )

    # ================= 交互式标定与拾取 =================

    def _snip_deflection_region(self):
        """开始框选挠度图区域"""
        self.hide()
        QtCore.QTimer.singleShot(250, self._do_snip_deflection)

    def _do_snip_deflection(self):
        self.current_snipper = RegionSnipper("请框选 SAP2000 内力图中的【挠度曲线图】红色区域")
        self.current_snipper.region_selected.connect(self._on_deflection_region_selected)
        self.current_snipper.snipper_cancelled.connect(self._on_snipper_cancelled)
        self.current_snipper.start_snip()

    def _on_snipper_cancelled(self):
        self.current_snipper = None
        self.show()
        self.activateWindow()

    def _update_anchor_status_ui(self):
        """更新弹窗锚定状态标签"""
        if not hasattr(self, "lbl_anchor_status"):
            return
        diag_win = find_diagram_window()
        rel_d = self.cfg_mgr.get("rel_deflection_region")
        rel_o = self.cfg_mgr.get("rel_ocr_region")

        if diag_win:
            hwnd, (wx, wy, ww, wh) = diag_win
            self.lbl_anchor_status.setText(f"🟢 弹窗已捕获 ({wx},{wy})")
            self.lbl_anchor_status.setStyleSheet("color: #28a745; font-weight: bold; font-size: 11px;")
        elif rel_d or rel_o:
            self.lbl_anchor_status.setText("🔵 相对偏移已保存")
            self.lbl_anchor_status.setStyleSheet("color: #0969da; font-weight: bold; font-size: 11px;")
        else:
            self.lbl_anchor_status.setText("⚪ 未锚定弹窗")
            self.lbl_anchor_status.setStyleSheet("color: #666; font-size: 11px;")

    def _on_deflection_region_selected(self, x: int, y: int, w: int, h: int):
        self.current_snipper = None
        self.show()
        self.activateWindow()
        self.cfg_mgr.set("deflection_region", [x, y, w, h])

        diag_win = find_diagram_window()
        if diag_win:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            rel_box = [x - win_x, y - win_y, w, h]
            self.cfg_mgr.set("rel_deflection_region", rel_box)
            self.cfg_mgr.set("diagram_win_size", [win_w, win_h])
            self.lbl_deflection_region.setText(f"X:{x}, Y:{y}, {w}×{h} (相对: +{rel_box[0]},+{rel_box[1]})")
            self.lbl_deflection_region.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【挠度图区域】并锚定内力图弹窗: 相对偏移 (+{rel_box[0]}, +{rel_box[1]}), 尺寸 {w}×{h}")
        else:
            self.lbl_deflection_region.setText(f"X:{x}, Y:{y}, {w}×{h}")
            self.lbl_deflection_region.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【挠度图区域】(绝对屏幕坐标): X={x}, Y={y}, 宽={w}, 高={h}")
        self._update_anchor_status_ui()

    def _preview_deflection_current(self):
        """测试并预览当前标定的挠度图区域截图"""
        d_reg = self.cfg_mgr.get("deflection_region")
        if not d_reg:
            QMessageBox.warning(self, "提示", "请先点击【框选挠度图区域】完成标定！")
            return

        from screen_capture_helper import capture_screen_region

        diag_win = find_diagram_window()
        rel_d = self.cfg_mgr.get("rel_deflection_region")
        dx, dy, dw, dh = d_reg
        mode_note = "【绝对屏幕坐标】模式"

        if diag_win and rel_d:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            dx = win_x + rel_d[0]
            dy = win_y + rel_d[1]
            dw, dh = rel_d[2], rel_d[3]
            mode_note = f"【智能弹窗相对锚定】模式 (HWND:{hwnd}, 弹窗原点:{win_x},{win_y})"

        try:
            img = capture_screen_region(dx, dy, dw, dh)
            preview_path = os.path.abspath("current_deflection_crop.png")
            img.save(preview_path, format="PNG")

            dialog = QDialog(self)
            dialog.setWindowTitle("挠度图截图预览与位置确认")
            dialog.resize(620, 380)
            d_layout = QVBoxLayout(dialog)

            lbl_info = QLabel(
                f"当前截取区域: X={dx}, Y={dy}, 宽={dw}, 高={dh}\n"
                f"定位模式: {mode_note}\n\n"
                f"👉 请仔细核对下方图像：确认是否为【框架内力图】最底部的红色【挠曲线】区域！\n"
                f"（若截取的是其他位置，请先在 SAP2000 中右键打开内力图，再点击【框选挠度图区域】重新框选）"
            )
            lbl_info.setStyleSheet("font-size: 12px; color: #24292f; line-height: 1.4;")
            d_layout.addWidget(lbl_info)

            lbl_img = QLabel()
            lbl_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl_img.setStyleSheet("background: #f6f8fa; border: 1px solid #d0d7de; border-radius: 6px; padding: 6px;")
            pix = QPixmap(preview_path)
            if not pix.isNull():
                lbl_img.setPixmap(pix.scaled(580, 220, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            else:
                lbl_img.setText("截图失败")
            d_layout.addWidget(lbl_img)

            btn_box = QHBoxLayout()
            btn_box.addStretch()
            btn_ok = QPushButton("确认无误")
            btn_ok.setMinimumWidth(80)
            btn_ok.clicked.connect(dialog.accept)
            btn_box.addWidget(btn_ok)
            d_layout.addLayout(btn_box)

            dialog.exec()
            self.log_info(f"[截图预览] 挠度区域已验证: X={dx}, Y={dy}, {dw}×{dh} ({mode_note})")
        except Exception as e:
            QMessageBox.critical(self, "预览失败", f"截取挠度图异常: {e}")

    def _snip_ocr_region(self):
        """开始框选 OCR 挠度数值区域"""
        self.hide()
        QtCore.QTimer.singleShot(250, self._do_snip_ocr)

    def _do_snip_ocr(self):
        self.current_snipper = RegionSnipper("请框选【挠度数值】所在文字区域 (例如: 0.600713 mm)")
        self.current_snipper.region_selected.connect(self._on_ocr_region_selected)
        self.current_snipper.snipper_cancelled.connect(self._on_snipper_cancelled)
        self.current_snipper.start_snip()

    def _on_ocr_region_selected(self, x: int, y: int, w: int, h: int):
        self.current_snipper = None
        self.show()
        self.activateWindow()
        self.cfg_mgr.set("ocr_region", [x, y, w, h])

        diag_win = find_diagram_window()
        if diag_win:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            rel_box = [x - win_x, y - win_y, w, h]
            self.cfg_mgr.set("rel_ocr_region", rel_box)
            self.lbl_ocr_region.setText(f"X:{x}, Y:{y}, {w}×{h} (相对: +{rel_box[0]},+{rel_box[1]})")
            self.lbl_ocr_region.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【OCR数值区域】并锚定内力图弹窗: 相对偏移 (+{rel_box[0]}, +{rel_box[1]}), 尺寸 {w}×{h}")
        else:
            self.lbl_ocr_region.setText(f"X:{x}, Y:{y}, {w}×{h}")
            self.lbl_ocr_region.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【OCR数值区域】(绝对屏幕坐标): X={x}, Y={y}, 宽={w}, 高={h}")
        self._update_anchor_status_ui()

    def _test_ocr_current(self):
        """测试对当前已标定 OCR 区域的识别效果并弹出原图核对"""
        o_reg = self.cfg_mgr.get("ocr_region")
        if not o_reg:
            QMessageBox.warning(self, "提示", "请先点击【框选OCR数值区域】完成标定！")
            return

        from screen_capture_helper import capture_screen_region

        diag_win = find_diagram_window()
        rel_o = self.cfg_mgr.get("rel_ocr_region")
        ox, oy, ow, oh = o_reg
        mode_note = "【绝对屏幕坐标】"

        if diag_win and rel_o:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            ox = win_x + rel_o[0]
            oy = win_y + rel_o[1]
            ow, oh = rel_o[2], rel_o[3]
            mode_note = f"【智能弹窗相对锚定】(弹窗原点:{win_x},{win_y})"

        try:
            img = capture_screen_region(ox, oy, ow, oh)
            crop_path = os.path.abspath("current_ocr_crop.png")
            img.save(crop_path, format="PNG")

            engine = get_ocr_engine()
            res = engine.recognize(img)

            dialog = QDialog(self)
            dialog.setWindowTitle("OCR 识别测试结果与图像比对")
            dialog.resize(540, 330)
            d_layout = QVBoxLayout(dialog)

            lbl_title = QLabel(f"截取区域: X={ox}, Y={oy}, {ow}×{oh} ({mode_note})\n截取的数值图像 (请确认是否为挠度值):")
            lbl_title.setStyleSheet("font-size: 12px; font-weight: bold; color: #24292f;")
            d_layout.addWidget(lbl_title)

            lbl_img = QLabel()
            lbl_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl_img.setStyleSheet("background: #ffffff; border: 1px solid #d0d7de; padding: 8px; border-radius: 6px;")
            pix = QPixmap(crop_path)
            if not pix.isNull():
                lbl_img.setPixmap(pix.scaled(500, 90, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            d_layout.addWidget(lbl_img)

            val = res.get("value_str", "")
            unit = res.get("unit", "mm")
            raw = res.get("raw_text", "")
            success = res.get("success", False)

            if success and val:
                res_box = QLabel(f"🟢 识别成功！\n提取数值: {val} {unit}\n原始识别文本: '{raw}'")
                res_box.setStyleSheet("background: #dafbe1; color: #1a7f37; border: 1px solid #4ac26b; border-radius: 6px; padding: 10px; font-size: 13px; font-weight: bold;")
            else:
                err = res.get("error", "未能提取到有效浮点数值")
                res_box = QLabel(f"⚠️ 识别提示:\n原始文本: '{raw}'\n说明: {err}\n（提示：请确认所截取的小框是否包含类似 0.600713 mm 文字）")
                res_box.setStyleSheet("background: #fff8c5; color: #9a6700; border: 1px solid #d4a72c; border-radius: 6px; padding: 10px; font-size: 12px;")

            d_layout.addWidget(res_box)

            btn_box = QHBoxLayout()
            btn_box.addStretch()
            btn_ok = QPushButton("确认")
            btn_ok.setMinimumWidth(80)
            btn_ok.clicked.connect(dialog.accept)
            btn_box.addWidget(btn_ok)
            d_layout.addLayout(btn_box)

            dialog.exec()
            self.log_info(f"[OCR测试] 区域 X={ox}, Y={oy}, {ow}×{oh} -> 数值: {val} {unit} (原始: '{raw}')")

        except Exception as e:
            QMessageBox.critical(self, "OCR 错误", f"识别过程异常: {e}")

    def _on_picker_cancelled(self):
        self.current_picker = None
        self.show()
        self.activateWindow()

    def _pick_case_pos(self):
        """录入工况位置"""
        self.hide()
        QtCore.QTimer.singleShot(250, self._do_pick_case)

    def _do_pick_case(self):
        self.current_picker = PointPicker("请单击 SAP2000 内力图窗口的【工况选择框】位置 (双击切换处)")
        self.current_picker.point_selected.connect(self._on_case_pos_selected)
        self.current_picker.picker_cancelled.connect(self._on_picker_cancelled)
        self.current_picker.start_pick()

    def _on_case_pos_selected(self, x: int, y: int):
        self.current_picker = None
        self.show()
        self.activateWindow()
        self.cfg_mgr.set("case_pos", [x, y])

        diag_win = find_diagram_window()
        if diag_win:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            rel_pos = [x - win_x, y - win_y]
            self.cfg_mgr.set("rel_case_pos", rel_pos)
            self.lbl_case_pos.setText(f"X:{x}, Y:{y} (相对: +{rel_pos[0]},+{rel_pos[1]})")
            self.lbl_case_pos.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【工况切换位置】并锚定内力图弹窗: 相对偏移 (+{rel_pos[0]}, +{rel_pos[1]})")
        else:
            self.lbl_case_pos.setText(f"X:{x}, Y:{y}")
            self.lbl_case_pos.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已成功标定【工况切换位置】: X={x}, Y={y}")
        self._update_anchor_status_ui()

    def _pick_close_btn_pos(self):
        """录入完成按钮位置"""
        self.hide()
        QtCore.QTimer.singleShot(250, self._do_pick_close)

    def _do_pick_close(self):
        self.current_picker = PointPicker("请单击内力图窗口底部的【完成】按钮位置")
        self.current_picker.point_selected.connect(self._on_close_btn_selected)
        self.current_picker.picker_cancelled.connect(self._on_picker_cancelled)
        self.current_picker.start_pick()

    def _on_close_btn_selected(self, x: int, y: int):
        self.current_picker = None
        self.show()
        self.activateWindow()
        self.cfg_mgr.set("close_btn_pos", [x, y])

        diag_win = find_diagram_window()
        if diag_win:
            hwnd, (win_x, win_y, win_w, win_h) = diag_win
            rel_pos = [x - win_x, y - win_y]
            self.cfg_mgr.set("rel_close_pos", rel_pos)
            self.lbl_close_pos.setText(f"X:{x}, Y:{y} (相对: +{rel_pos[0]},+{rel_pos[1]})")
            self.lbl_close_pos.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已标定【完成按钮位置】并锚定内力图弹窗: 相对偏移 (+{rel_pos[0]}, +{rel_pos[1]})")
        else:
            self.lbl_close_pos.setText(f"X:{x}, Y:{y}")
            self.lbl_close_pos.setStyleSheet("color: #28a745; font-weight: bold;")
            self.log_info(f"已标定【完成按钮位置】: X={x}, Y={y}")

    def _do_pick_comp(self, row: int, comp_name: str = ""):
        """程序化/单步录入构件坐标 (支持直接拾取与自动化测试)"""
        self.current_picker = PointPicker(f"请单击构件【{comp_name or row+1}】在屏幕上的位置")
        self.current_picker.point_selected.connect(lambda x, y, r=row: self._on_comp_pos_selected(r, x, y))
        self.current_picker.picker_cancelled.connect(self._on_picker_cancelled)
        self.current_picker.start_pick()

    def _on_comp_pos_selected(self, row: int, x: int, y: int):
        self.current_picker = None
        self.show()
        self.activateWindow()
        if row < self.table_comp.rowCount():
            coord_item = self.table_comp.item(row, 4)
            if coord_item:
                coord_item.setText(f"({x}, {y})")
                coord_item.setData(Qt.ItemDataRole.UserRole, [x, y])
                coord_item.setForeground(QtGui.QBrush(QColor("#28a745")))
        self._save_ui_to_config()

    # ================= 交互录入构件ID与坐标 (核心功能) =================

    def _start_interactive_pick_component(self, row: Optional[int] = None):
        """
        核心功能：交互录入杆件ID与坐标 (用户点击杆件按回车，自动录入ID与坐标)
        完全免去手动输入ID！
        """
        target_desc = f"【第{row+1}行构件】" if row is not None else ""
        self.log_info(f"🎯 启动构件交互录入模式 {target_desc}...")

        # 隐藏主窗口，激活并前置 SAP2000
        self.hide()
        activate_sap2000_window()

        self.pick_banner = InteractivePickBanner(target_desc)
        self.pick_banner.show()

        # 监听状态变量
        self.pick_target_row = row
        self.last_mouse_click_pos = None
        self.pick_start_time = time.time()

        # 使用 QTimer 进行高频无锁轮询检测 (30ms)
        self.pick_timer = QtCore.QTimer(self)
        self.pick_timer.setInterval(30)

        def on_tick():
            # 1. 检查取消键 ESC
            if HAS_WIN32 and (win32api.GetAsyncKeyState(win32con.VK_ESCAPE) & 0x8000):
                self._stop_interactive_pick(success=False, msg="用户按 Esc 取消录入")
                return

            # 2. 监听左键点击，记录用户点击的目标杆件坐标
            if HAS_WIN32 and (win32api.GetAsyncKeyState(win32con.VK_LBUTTON) & 0x8000):
                try:
                    pt = (ctypes.c_long * 2)()
                    ctypes.windll.user32.GetCursorPos(pt)
                    self.last_mouse_click_pos = (pt[0], pt[1])
                except Exception:
                    pass

            # 3. 监听回车键 ENTER (当用户选中/点击杆件后按回车，自动发送右键以唤起内力图)
            if HAS_WIN32 and (win32api.GetAsyncKeyState(win32con.VK_RETURN) & 0x8000):
                click_pt = self.last_mouse_click_pos
                if not click_pt:
                    try:
                        pt = (ctypes.c_long * 2)()
                        ctypes.windll.user32.GetCursorPos(pt)
                        click_pt = (pt[0], pt[1])
                        self.last_mouse_click_pos = click_pt
                    except Exception:
                        pass

                if click_pt:
                    sap = find_sap2000_main_window()
                    sap_hwnd = sap[0] if sap else 0
                    send_silent_click(sap_hwnd, click_pt[0], click_pt[1], "right")

            # 4. 检测是否已弹出“框架内力图”
            diag = find_diagram_window()
            if diag:
                diag_hwnd, (dx, dy, dw, dh) = diag
                fid = extract_diagram_frame_id(diag_hwnd)
                if fid:
                    click_pt = self.last_mouse_click_pos
                    if not click_pt:
                        try:
                            pt = (ctypes.c_long * 2)()
                            ctypes.windll.user32.GetCursorPos(pt)
                            click_pt = (pt[0], pt[1])
                        except Exception:
                            click_pt = (dx + dw // 2, dy + dh // 2)

                    # 自动安全关闭内力图弹窗
                    close_diagram_window(diag_hwnd)
                    try:
                        ctypes.windll.user32.MessageBeep(0)
                    except Exception:
                        pass

                    self._on_interactive_pick_success(fid, click_pt)

        self.pick_timer.timeout.connect(on_tick)
        self.pick_banner.cancelled.connect(lambda: self._stop_interactive_pick(success=False, msg="用户取消录入"))
        self.pick_timer.start()

    def _stop_interactive_pick(self, success: bool = False, msg: str = ""):
        """停止交互录入并恢复主界面"""
        if hasattr(self, "pick_timer") and self.pick_timer and self.pick_timer.isActive():
            self.pick_timer.stop()
            self.pick_timer.deleteLater()
            self.pick_timer = None

        if hasattr(self, "pick_banner") and self.pick_banner:
            self.pick_banner.close()
            self.pick_banner = None

        self.show()
        self.activateWindow()
        if not success and msg:
            self.log_info(f"交互录入已结束: {msg}")

    def _on_interactive_pick_success(self, fid: str, click_pos: Tuple[int, int]):
        """交互录入成功回调"""
        self._stop_interactive_pick(success=True)

        row = self.pick_target_row
        pos_list = [click_pos[0], click_pos[1]]

        if row is not None and row < self.table_comp.rowCount():
            # 更新指定行
            it_id = self.table_comp.item(row, 2)
            if it_id:
                it_id.setText(fid)
            it_name = self.table_comp.item(row, 1)
            # 严格保留已有自定义构件名称（如"导轨跨中"、"导轨悬臂"等），仅当名称为空或默认"新框架构件"时才填充
            if it_name:
                cur_name = it_name.text().strip()
                if not cur_name or cur_name == "新框架构件" or cur_name == f"构件_{row+1}":
                    it_name.setText(f"杆件_{fid}")
            it_pos = self.table_comp.item(row, 4)
            if it_pos:
                it_pos.setText(f"({pos_list[0]}, {pos_list[1]})")
                it_pos.setData(Qt.ItemDataRole.UserRole, pos_list)
                it_pos.setForeground(QtGui.QBrush(QColor("#28a745")))
            comp_display_name = it_name.text().strip() if it_name else f"杆件_{fid}"
            self.log_info(f"✓ [已更新第{row+1}行【{comp_display_name}】] 杆件ID: 【{fid}】，坐标: ({pos_list[0]}, {pos_list[1]})")
        else:
            # 检查当前表格是否仅为演示数据，如果是则先清空，防止多出无关构件
            if self._is_table_default_demo():
                self.table_comp.setRowCount(0)

            # 新增构件行
            new_comp = {
                "name": f"杆件_{fid}",
                "frame_id": fid,
                "display_mode": "相对于两端",
                "pos": pos_list,
                "enabled": True
            }
            self._add_component_row(new_comp)
            self.log_info(f"✓ [已自动录入] 新增杆件ID: 【{fid}】，坐标: ({pos_list[0]}, {pos_list[1]})")

        self._save_ui_to_config()
        QMessageBox.information(
            self, "录入成功",
            f"已成功自动识别并录入杆件！\n\n"
            f"• 杆件ID/编号: {fid}\n"
            f"• 屏幕像素坐标: X={pos_list[0]}, Y={pos_list[1]}\n"
            f"• 显示模式: 相对于两端\n\n"
            f"已自动填入清单，无需手动输入！"
        )

    def _is_table_default_demo(self) -> bool:
        """检查当前表格中是否全是系统默认的5个预设演示构件"""
        demo_names = {"导轨跨中", "导轨悬臂", "承重梁跨中", "承重梁悬臂", "桁悬臂"}
        if self.table_comp.rowCount() != 5:
            return False
        for r in range(self.table_comp.rowCount()):
            it = self.table_comp.item(r, 1)
            it_pos = self.table_comp.item(r, 4)
            if not it or it.text() not in demo_names:
                return False
            if it_pos and it_pos.data(Qt.ItemDataRole.UserRole) is not None:
                return False
        return True

    def _pick_component_pos(self, row: int):
        """兼容旧调用入口：直接转入智能交互录入"""
        self._start_interactive_pick_component(row=row)

    # ================= 自动化执行与控制 =================

    def start_automation(self):
        """开始自动化任务"""
        self._save_ui_to_config()

        # 启动前检查
        cfg = self.cfg_mgr.config
        if not cfg.get("case_pos"):
            QMessageBox.warning(self, "缺少配置", "请先在【步骤 1】中录入工况位置！")
            return
        if not cfg.get("deflection_region"):
            QMessageBox.warning(self, "缺少配置", "请先在【步骤 1】中框选挠度图区域！")
            return
        if not cfg.get("ocr_region"):
            QMessageBox.warning(self, "缺少配置", "请先在【步骤 1】中框选OCR数值区域！")
            return

        enabled_comps = [c for c in cfg.get("components", []) if c.get("enabled", True) and (c.get("pos") or c.get("frame_id"))]
        if not enabled_comps:
            QMessageBox.warning(self, "缺少配置", "请确保至少有 1 个已启用的构件（已输入杆件ID或录入了备用坐标）！")
            return

        # 禁用开始按钮，启用停止按钮
        self.btn_run.setEnabled(False)
        self.btn_stop.setEnabled(True)
        self.table_results.setRowCount(0)
        self.progress_bar.setValue(0)

        # 启动工作线程
        self.worker = AutomationWorker(cfg)
        self.worker.signals.log_message.connect(self._on_worker_log)
        self.worker.signals.countdown_tick.connect(self._on_countdown_tick)
        self.worker.signals.progress_updated.connect(self._on_progress_updated)
        self.worker.signals.item_completed.connect(self._on_item_completed)
        self.worker.signals.finished.connect(self._on_worker_finished)
        self.worker.signals.stopped.connect(self._on_worker_stopped)
        self.worker.signals.error_occurred.connect(self._on_worker_error)

        if self.cb_minimize_on_run.isChecked():
            self.showMinimized()

        self.worker.start()

    def stop_automation(self):
        """用户点击停止按钮"""
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.lbl_status.setText("正在停止中...")
            self.log_info("已发送停止指令，正在安全中断...")

    @Slot()
    def on_emergency_stop(self):
        """全局热键 F10 触发紧急停止"""
        print("[HOTKEY] F10 紧急停止触发！")
        self.stop_automation()

    # ================= 自动化工作线程回调 =================

    @Slot(str, str)
    def _on_worker_log(self, ts: str, text: str):
        self.txt_log.append(f"[{ts}] {text}")
        # 自动滚动到底部
        sb = self.txt_log.verticalScrollBar()
        sb.setValue(sb.maximum())

    @Slot(int)
    def _on_countdown_tick(self, sec: int):
        if sec > 0:
            self.lbl_status.setText(f"将在 {sec} 秒后开始... 请激活 SAP2000 窗口 (按 F10 取消)")
        else:
            self.lbl_status.setText("自动化运行中... (按 F10 紧急停止)")

    @Slot(int, int)
    def _on_progress_updated(self, curr: int, total: int):
        pct = int(curr / total * 100) if total > 0 else 0
        self.progress_bar.setValue(pct)
        self.lbl_status.setText(f"运行中: 正在处理第 {curr}/{total} 项工况 ({pct}%)")

    @Slot(dict)
    def _on_item_completed(self, item: dict):
        """单项采集完成，插入结果表格"""
        r = self.table_results.rowCount()
        self.table_results.insertRow(r)

        self.table_results.setItem(r, 0, QTableWidgetItem(str(item.get("序号"))))
        self.table_results.setItem(r, 1, QTableWidgetItem(str(item.get("构件名称"))))
        self.table_results.setItem(r, 2, QTableWidgetItem(str(item.get("工况序号"))))
        self.table_results.setItem(r, 3, QTableWidgetItem(str(item.get("显示模式"))))

        val_item = QTableWidgetItem(str(item.get("挠度值(mm)")))
        val_item.setFont(QFont("Microsoft YaHei", 9, QFont.Weight.Bold))
        val_item.setForeground(QtGui.QBrush(QColor("#0969da")))
        self.table_results.setItem(r, 4, val_item)

        self.table_results.setItem(r, 5, QTableWidgetItem(str(item.get("OCR原始文本"))))

        # 截图缩略图 / 查看按钮
        img_path = item.get("截图完整路径", "")
        btn_view = QPushButton("查看图片")
        btn_view.setStyleSheet("padding: 2px 6px; font-size: 11px;")
        btn_view.clicked.connect(lambda _, path=img_path, title=f"{item.get('构件名称')}_工况{item.get('工况序号')}": self._preview_image(path, title))
        self.table_results.setCellWidget(r, 6, btn_view)

        # 记录路径到 item
        self.table_results.item(r, 0).setData(Qt.ItemDataRole.UserRole, item)
        self.table_results.scrollToBottom()

    @Slot(str, str)
    def _on_worker_finished(self, excel_path: str, msg: str):
        self.btn_run.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.lbl_status.setText("运行完成！已生成统计报表。")
        self.last_excel_path = excel_path
        if excel_path:
            self.last_output_dir = os.path.dirname(excel_path)

        if self.isMinimized():
            self.showNormal()
        self.activateWindow()

        msg_box = QMessageBox(self)
        msg_box.setWindowTitle("自动化截图与提取完成")
        msg_box.setText(f"{msg}\n\n挠度报表已成功生成:\n{excel_path}")
        msg_box.setInformativeText("是否立即将提取的挠度截图与数值自动回填到 SAP2000 计算书？")
        btn_fill = msg_box.addButton("📥 立即回填到计算书", QMessageBox.ButtonRole.ActionRole)
        btn_open = msg_box.addButton("📂 打开结果文件夹", QMessageBox.ButtonRole.ActionRole)
        btn_close = msg_box.addButton("稍后手动处理", QMessageBox.ButtonRole.RejectRole)
        msg_box.setDefaultButton(btn_fill)
        msg_box.exec()

        if msg_box.clickedButton() == btn_fill:
            self._start_excel_fill_action(excel_path)
        elif msg_box.clickedButton() == btn_open and self.last_output_dir:
            os.startfile(self.last_output_dir)

    @Slot(str)
    def _on_worker_stopped(self, msg: str):
        self.btn_run.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.lbl_status.setText(msg)
        if self.isMinimized():
            self.showNormal()
        QMessageBox.information(self, "任务已中止", msg)

    @Slot(str)
    def _on_worker_error(self, err_msg: str):
        self.btn_run.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.lbl_status.setText(f"发生错误: {err_msg}")
        if self.isMinimized():
            self.showNormal()
        QMessageBox.critical(self, "运行出错", err_msg)

    # ================= 结果交互与导出 =================

    def _on_result_table_double_click(self, row: int, col: int):
        item0 = self.table_results.item(row, 0)
        if item0:
            item_data = item0.data(Qt.ItemDataRole.UserRole)
            if item_data and "截图完整路径" in item_data:
                path = item_data["截图完整路径"]
                title = f"{item_data.get('构件名称')}_工况{item_data.get('工况序号')}"
                self._preview_image(path, title)

    def _preview_image(self, path: str, title: str):
        if os.path.exists(path):
            dlg = ImagePreviewDialog(path, title, self)
            dlg.exec()
        else:
            QMessageBox.warning(self, "提示", f"图片不存在: {path}")

    def _export_excel_manual(self):
        """手动将当前表格数据导出为 Excel"""
        if self.table_results.rowCount() == 0:
            QMessageBox.warning(self, "提示", "当前结果表格中无数据！")
            return

        file_path, _ = QFileDialog.getSaveFileName(self, "导出 Excel 文件", "挠度提取汇总表.xlsx", "Excel Files (*.xlsx)")
        if file_path:
            import pandas as pd
            data = []
            for r in range(self.table_results.rowCount()):
                item0 = self.table_results.item(r, 0)
                item_data = item0.data(Qt.ItemDataRole.UserRole)
                if item_data:
                    data.append(item_data)
            if data:
                df = pd.DataFrame(data)
                df.to_excel(file_path, index=False)
                QMessageBox.information(self, "导出成功", f"数据已成功导出至:\n{file_path}")

    def _export_csv_manual(self):
        """手动导出 CSV"""
        if self.table_results.rowCount() == 0:
            QMessageBox.warning(self, "提示", "当前结果表格中无数据！")
            return

        file_path, _ = QFileDialog.getSaveFileName(self, "导出 CSV 文件", "挠度提取汇总表.csv", "CSV Files (*.csv)")
        if file_path:
            import pandas as pd
            data = []
            for r in range(self.table_results.rowCount()):
                item0 = self.table_results.item(r, 0)
                item_data = item0.data(Qt.ItemDataRole.UserRole)
                if item_data:
                    data.append(item_data)
            if data:
                df = pd.DataFrame(data)
                df.to_csv(file_path, index=False, encoding="utf-8-sig")
                QMessageBox.information(self, "导出成功", f"数据已成功导出至:\n{file_path}")

    def _open_output_folder(self):
        out_dir = self.last_output_dir if self.last_output_dir else os.path.abspath(self.cfg_mgr.get("output_dir", "output"))
        if not os.path.exists(out_dir):
            os.makedirs(out_dir, exist_ok=True)
        os.startfile(out_dir)

    def log_info(self, text: str):
        from datetime import datetime
        ts = datetime.now().strftime("%H:%M:%S")
        self._on_worker_log(ts, text)

    # ================= SAP2000 计算书自动回填 =================

    def _on_calc_path_changed(self, text: str):
        self.cfg_mgr.set("calc_book_path", text.strip())

    def _on_fill_mode_changed(self, idx: int):
        mode = self.combo_fill_mode.currentData()
        if mode:
            self.cfg_mgr.set("fill_mode", mode)

    def _browse_calc_book_path(self):
        curr = self.txt_calc_book_path.text().strip()
        start_dir = os.path.dirname(curr) if curr and os.path.exists(os.path.dirname(curr)) else os.path.expanduser("~\\Desktop")
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择 SAP2000 计算书 Excel 文件", start_dir, "Excel 工作簿 (*.xlsx *.xls)"
        )
        if file_path:
            self.txt_calc_book_path.setText(file_path)
            self._on_calc_path_changed(file_path)

    def _detect_running_excel_book(self):
        """检测当前正在运行的 Excel 实例中是否有已打开的计算书"""
        try:
            reporter = ExcelCalculationReporter()
            wb = reporter.connect_workbook(None)
            if wb:
                try:
                    full_name = str(wb.FullName)
                except Exception:
                    full_name = str(wb.Name)
                self.txt_calc_book_path.setText(full_name)
                self._on_calc_path_changed(full_name)
                self.log_info(f"成功识别到活动 Excel 工作簿: {wb.Name}")
                QMessageBox.information(
                    self, "识别成功",
                    f"已连接到正在运行的 Excel 计算书:\n{wb.Name}\n\n路径: {full_name}\n"
                    f"回填时将直接操作该活动窗口，您可实时查看回填过程！"
                )
                return
        except Exception:
            pass

        QMessageBox.information(
            self, "未检测到活动计算书",
            "未能自动检测到活动 Excel 窗口中的计算书。\n\n"
            "请确认已打开 Excel 计算书，或点击【浏览...】按钮直接选择计算书文件路径。"
        )

    def _start_excel_fill_action(self, data_source: Optional[str] = None):
        """执行 Excel 计算书一键回填"""
        if self.fill_worker and self.fill_worker.isRunning():
            QMessageBox.warning(self, "提示", "计算书回填任务正在执行中，请稍候...")
            return

        # 1. 确定数据来源
        source = data_source or self.last_excel_path
        if not source or not os.path.exists(source):
            # 尝试从表格中临时导出
            if self.table_results.rowCount() > 0:
                out_dir = self.last_output_dir if self.last_output_dir else os.path.abspath(self.cfg_mgr.get("output_dir", "output"))
                os.makedirs(out_dir, exist_ok=True)
                temp_csv = os.path.join(out_dir, "挠度提取汇总表.csv")
                data = []
                for r in range(self.table_results.rowCount()):
                    item0 = self.table_results.item(r, 0)
                    item_data = item0.data(Qt.ItemDataRole.UserRole) if item0 else None
                    if item_data:
                        data.append(item_data)
                if data:
                    import pandas as pd
                    pd.DataFrame(data).to_csv(temp_csv, index=False, encoding="utf-8-sig")
                    source = temp_csv

        if not source or not os.path.exists(source):
            QMessageBox.warning(self, "缺少数据", "当前没有可供回填的挠度提取数据！\n请先执行一次自动化截图采集，或确保表格中已有结果。")
            return

        # 2. 检查计算书路径
        calc_path = self.txt_calc_book_path.text().strip()
        if not calc_path or not os.path.exists(calc_path):
            # 尝试探测活动 Excel
            try:
                reporter = ExcelCalculationReporter()
                wb = reporter.connect_workbook(None)
                if wb:
                    calc_path = str(getattr(wb, "FullName", wb.Name))
                    self.txt_calc_book_path.setText(calc_path)
            except Exception:
                pass

        if not calc_path or not os.path.exists(calc_path):
            QMessageBox.warning(
                self, "缺少计算书路径",
                "请先选择目标 SAP2000 计算书 (.xlsx) 路径，或在 Excel 中打开计算书后点击【检测活动Excel】！"
            )
            return

        fill_mode = self.combo_fill_mode.currentData() or "all"

        self.btn_fill_calc.setEnabled(False)
        self.btn_fill_calc.setText("⏳ 正在回填计算书...")
        self.lbl_status.setText("正在执行 Excel 计算书自动回填...")
        self.progress_bar.setValue(0)
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)

        self.log_info(f"启动计算书回填任务: 来源={os.path.basename(source)}, 目标={os.path.basename(calc_path)}, 模式={fill_mode}")

        self.fill_worker = ExcelFillWorker(
            data_source=source,
            calc_book_path=calc_path,
            fill_mode=fill_mode,
            close_after_fill=False,
            parent=self,
        )
        self.fill_worker.sig_progress.connect(self._on_excel_fill_progress)
        self.fill_worker.sig_finished.connect(self._on_excel_fill_finished)
        self.fill_worker.sig_error.connect(self._on_excel_fill_error)
        self.fill_worker.start()

    @Slot(int, int, str)
    def _on_excel_fill_progress(self, current: int, total: int, msg: str):
        if total > 0:
            pct = int(current / total * 100)
            self.progress_bar.setValue(min(pct, 100))
        self.lbl_status.setText(msg)
        self.log_info(msg)

    @Slot(dict)
    def _on_excel_fill_finished(self, res: dict):
        QApplication.restoreOverrideCursor()
        self.btn_fill_calc.setEnabled(True)
        self.btn_fill_calc.setText("📥 一键回填到计算书")
        self.progress_bar.setValue(100)
        self.lbl_status.setText("计算书回填完成！")

        detail_pics = res.get("detail_pics", 0)
        detail_vals = res.get("detail_vals", 0)
        summary_pics = res.get("summary_pics", 0)
        summary_vals = res.get("summary_vals", 0)
        wb_name = res.get("workbook_name", "")

        msg = (
            f"🎉 成功回填至 SAP2000 计算书: {wb_name}\n\n"
            f"📊 《详细版》: 插入原生单元格图片 {detail_pics} 张，核算数值 {detail_vals} 个\n"
            f"📑 《截图区》: 插入控制挠度图片 {summary_pics} 张，极值数据 {summary_vals} 个\n\n"
            f"所有图片均已嵌入单元格并对齐公式联动，请在 Excel 中检查并保存！"
        )
        self.log_info(f"计算书回填圆满完成: {wb_name}")
        QMessageBox.information(self, "回填完成", msg)

    @Slot(str)
    def _on_excel_fill_error(self, err_msg: str):
        QApplication.restoreOverrideCursor()
        self.btn_fill_calc.setEnabled(True)
        self.btn_fill_calc.setText("📥 一键回填到计算书")
        self.lbl_status.setText(f"计算书回填失败: {err_msg}")
        self.log_info(f"计算书回填失败: {err_msg}")
        QMessageBox.critical(self, "计算书回填失败", f"回填过程中发生异常:\n{err_msg}")



def run_app():
    # 针对 Windows 高 DPI 屏幕优化
    QtCore.QCoreApplication.setAttribute(Qt.ApplicationAttribute.AA_EnableHighDpiScaling, True)
    QtCore.QCoreApplication.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)

    app = QApplication(sys.argv)
    # 核心：禁止因临时隐藏主窗口而误退出程序
    app.setQuitOnLastWindowClosed(False)

    window = MainWindow()
    window.show()

    ret = app.exec()
    sys.exit(ret)


if __name__ == "__main__":
    run_app()
