# -*- coding: utf-8 -*-
"""
端到端自动化功能测试与校验套件 (E2E Test Suite)
严格检验：
1. SAP2000 CSiAPIv1 插件 DLL 结构与反射
2. 界面坐标拾取器/框选器生命周期（防闪退验证）
3. 真实/高清 OCR 挠度数值解析与算法
4. 构件全流程多工况自动化运行与 Excel 报表产出
"""

import os
import sys
import time
import unittest
import pandas as pd
import pyautogui
from PIL import Image, ImageDraw, ImageFont

# 导入模块
from config import ConfigManager, DEFAULT_COMPONENTS
from ocr_engine import OCREngine, get_ocr_engine
from automation_worker import AutomationWorker

# PySide6
from PySide6 import QtWidgets, QtCore, QtGui
from main_window import MainWindow


class SAP2000ToolE2ETest(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.app = QtWidgets.QApplication.instance()
        if cls.app is None:
            cls.app = QtWidgets.QApplication(sys.argv)
        cls.app.setQuitOnLastWindowClosed(False)

        # 备份用户的实际配置文件，确保测试用例绝对不污染或覆盖用户的真实标定数据
        cls.cfg_backup = None
        if os.path.exists("sap2000_config.json"):
            with open("sap2000_config.json", "r", encoding="utf-8") as f:
                cls.cfg_backup = f.read()

        # 确保鼠标不在边缘
        sw, sh = pyautogui.size()
        pyautogui.FAILSAFE = False
        pyautogui.moveTo(sw // 2, sh // 2)
        pyautogui.FAILSAFE = True

    @classmethod
    def tearDownClass(cls):
        if cls.cfg_backup is not None:
            with open("sap2000_config.json", "w", encoding="utf-8") as f:
                f.write(cls.cfg_backup)

    def test_01_plugin_dll_reflection(self):
        """测试 1: 验证插件 DLL 结构与 CSiAPIv1 接口完全兼容"""
        print("\n--- [测试 1] 验证 SAP2000 CSiAPIv1 插件 DLL ---")
        import subprocess
        ps_cmd = """
        $null = [System.Reflection.Assembly]::LoadFrom("D:\\Program Files\\Computers and Structures\\SAP2000 26\\CSiAPIv1.dll")
        $asm = [System.Reflection.Assembly]::LoadFrom("d:\\SR自动化\\SAP2000 挠度截图工具\\挠度截图工具.dll")
        $type = $asm.GetType("挠度截图工具.cPlugin")
        if ($type -eq $null) { exit 1 }
        $inst = [System.Activator]::CreateInstance($type)
        if ($inst -eq $null) { exit 2 }
        $infoMethod = $type.GetMethod("Info")
        $argsArr = [object[]]@("")
        $ret = $infoMethod.Invoke($inst, $argsArr)
        Write-Output "PluginInfo: $($argsArr[0])"
        """
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_cmd],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore"
        )
        self.assertEqual(proc.returncode, 0, f"DLL 反射失败: {proc.stderr}")
        self.assertIn("SAP2000", proc.stdout)
        safe_out = proc.stdout.encode('gbk', errors='ignore').decode('gbk')
        print("  -> 插件 DLL 反射与接口创建验证成功:", safe_out.strip())

    def test_02_ui_lifecycle_no_crash(self):
        """测试 2: 验证主窗口隐藏、拾取器与框选器生命周期，确认绝对不闪退"""
        print("\n--- [测试 2] 验证界面交互生命周期（防闪退测试） ---")
        win = MainWindow()
        win.show()
        self.assertTrue(win.isVisible())

        # 模拟触发录入工况位置
        win._do_pick_case()
        self.assertIsNotNone(win.current_picker, "current_picker 应被强引用持有")
        win.current_picker.point_selected.emit(500, 300)
        self.assertIsNone(win.current_picker)
        self.assertTrue(win.isVisible(), "完成拾取后主窗口应重新显示")
        self.assertEqual(win.cfg_mgr.get("case_pos"), [500, 300])

        # 模拟触发框选挠度图区域
        win._do_snip_deflection()
        self.assertIsNotNone(win.current_snipper, "current_snipper 应被强引用持有")
        win.current_snipper.region_selected.emit(100, 200, 350, 180)
        self.assertIsNone(win.current_snipper)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.cfg_mgr.get("deflection_region"), [100, 200, 350, 180])

        # 确保表格有测试行并模拟触发构件坐标拾取 (第 0 行: 导轨跨中)
        if win.table_comp.rowCount() == 0:
            win._add_component_row({"name": "导轨跨中", "frame_id": "28", "display_mode": "相对于两端", "pos": None, "enabled": True})
        win._do_pick_comp(0, "导轨跨中")
        self.assertIsNotNone(win.current_picker)
        win.current_picker.point_selected.emit(650, 420)
        self.assertIsNone(win.current_picker)
        self.assertTrue(win.isVisible())

        coord_item = win.table_comp.item(0, 4)
        self.assertEqual(coord_item.text(), "(650, 420)")
        id_item = win.table_comp.item(0, 2)
        self.assertIsNotNone(id_item)
        print("  -> 框选、拾取器与6列表格结构生命周期测试通过，无崩溃无闪退！")
        win.close()

    def test_03_ocr_recognition_accuracy(self):
        """测试 3: 验证真实图像/高清文本的 OCR 识别与挠度提取准确度"""
        print("\n--- [测试 3] 验证 OCR 引擎识别精度 ---")
        engine = get_ocr_engine()
        self.assertTrue(engine.is_available(), "RapidOCR 引擎必须可用")

        # 1. 验证挠度数值解析算法
        test_lines = ["0.600713 mm", "at 1350. mm", "沿-2方向为正"]
        extracted = engine._extract_deflection_value(test_lines)
        self.assertEqual(extracted["value_str"], "0.600713")
        self.assertAlmostEqual(extracted["value_float"], 0.600713, places=5)
        self.assertEqual(extracted["unit"], "mm")
        print("  -> 挠度数值解析算法验证通过: 0.600713 mm")

        # 2. 模拟真实 SAP2000 清晰弹窗文本生成图像并 OCR 识别
        img = Image.new("RGB", (200, 60), color=(255, 255, 255))
        d = ImageDraw.Draw(img)
        d.text((10, 10), "0.600713 mm", fill=(0, 0, 0))
        d.text((10, 35), "at 1350. mm", fill=(50, 50, 50))
        res = engine.recognize(img)
        self.assertTrue(res["success"], f"OCR识别失败: {res.get('error')}")
        self.assertEqual(res["value_str"], "0.600713")
        self.assertEqual(res["unit"], "mm")
        print(f"  -> 高清图像 OCR 识别与提取完全准确: {res['full_extracted']}")

    def test_04_full_automation_simulation(self):
        """测试 4: 仿真运行完整自动化流程 (5个构件 × 多工况，生成真实图片与 Excel)"""
        print("\n--- [测试 4] 自动化端到端运行仿真 (5构件多工况) ---")

        # 确保鼠标居中，避免触发 FailSafe
        sw, sh = pyautogui.size()
        pyautogui.FAILSAFE = False
        pyautogui.moveTo(sw // 2, sh // 2)
        pyautogui.FAILSAFE = True

        test_dir = os.path.abspath("test_output")
        os.makedirs(test_dir, exist_ok=True)

        config = {
            "case_pos": [sw // 2, sh // 2 - 50],
            "deflection_region": [sw // 4, sh // 4, 300, 150],
            "ocr_region": [sw // 4 + 310, sh // 4, 150, 50],
            "close_btn_pos": [sw // 2, sh // 2 + 100],
            "close_method": "enter",
            "case_count": 3,  # 测试跑 3 个工况，切换 2 次
            "tab_count": 5,   # 测试模式减少按键次数提速
            "delays": {
                "countdown": 0,
                "window_open": 0.05,
                "key_interval": 0.01,
                "mode_switch": 0.05,
                "case_switch": 0.05,
                "window_close": 0.05
            },
            "components": [
                {"id": 1, "name": "导轨跨中", "pos": [sw // 2 - 100, sh // 2], "display_mode": "相对于两端", "enabled": True},
                {"id": 2, "name": "导轨悬臂", "pos": [sw // 2 - 50, sh // 2], "display_mode": "相对最小值", "enabled": True},
                {"id": 3, "name": "承重梁跨中", "pos": [sw // 2, sh // 2], "display_mode": "相对于两端", "enabled": True},
                {"id": 4, "name": "承重梁悬臂", "pos": [sw // 2 + 50, sh // 2], "display_mode": "相对最小值", "enabled": True},
                {"id": 5, "name": "桁悬臂", "pos": [sw // 2 + 100, sh // 2], "display_mode": "相对最小值", "enabled": True}
            ],
            "output_dir": test_dir,
            "minimize_on_run": False,
            "enable_failsafe": False
        }

        worker = AutomationWorker(config)
        completed_records = []
        worker.signals.item_completed.connect(lambda r: completed_records.append(r))

        print("  -> 正在执行 5 组构件 × 3 工况的自动化流程...")
        worker.run()

        expected_count = 5 * 3
        self.assertEqual(len(worker.results), expected_count, f"应采集 {expected_count} 条，实际: {len(worker.results)}")
        print(f"  -> 成功采集全部 {len(worker.results)} 组数据！")

        task_folders = [f for f in os.listdir(test_dir) if f.startswith("task_")]
        self.assertTrue(len(task_folders) > 0, "必须生成 task 结果文件夹")
        latest_task = os.path.join(test_dir, sorted(task_folders)[-1])
        excel_file = os.path.join(latest_task, "挠度提取汇总表.xlsx")
        csv_file = os.path.join(latest_task, "挠度提取汇总表.csv")

        self.assertTrue(os.path.exists(excel_file), "必须生成 Excel 汇总表")
        self.assertTrue(os.path.exists(csv_file), "必须生成 CSV 汇总表备份")

        df = pd.read_excel(excel_file)
        self.assertEqual(len(df), expected_count)
        self.assertIn("构件名称", df.columns)
        self.assertIn("工况序号", df.columns)
        self.assertIn("显示模式", df.columns)
        self.assertIn("挠度值(mm)", df.columns)
        self.assertIn("截图文件名", df.columns)

        print("  -> Excel 汇总表内容校验通过，字段与记录完整！")

        img_dir = os.path.join(latest_task, "images")
        images = os.listdir(img_dir)
        self.assertEqual(len(images), expected_count, f"截图数量应为 {expected_count} 张，实际: {len(images)}")
        print(f"  -> 截图文件校验通过，已生成 {len(images)} 张 PNG 曲线截图！")

    def test_05_excel_filler_calculation_book(self):
        """测试 5: 验证 Excel 计算书自动回填引擎 (《详细版》与《截图区》)"""
        print("\n--- [测试 5] 验证 Excel 计算书自动回填引擎 ---")
        real_calc = r"C:\Users\35345\Desktop\新建文件夹\单立柱 铁 SAP计算书 4x4 260907（C桩) .xlsx"
        if not os.path.exists(real_calc):
            print("  -> 未检测到桌面计算书原件，跳过计算书回填物理测试。")
            return

        import shutil
        from excel_filler import ExcelCalculationReporter

        test_copy = os.path.abspath("test_output/calc_book_test.xlsx")
        os.makedirs("test_output", exist_ok=True)
        shutil.copy2(real_calc, test_copy)

        # 构造 8 工况 × 5 构件的模拟回填数据
        dummy_img = os.path.abspath("current_deflection_crop.png")
        if not os.path.exists(dummy_img):
            dummy_img = os.path.abspath("test_clean_ocr.png")

        from config import DEMO_COMPONENTS
        records = []
        for c_idx in range(1, 3):
            for comp in DEMO_COMPONENTS:
                records.append({
                    "构件名称": comp["name"],
                    "工况序号": c_idx,
                    "显示模式": comp["display_mode"],
                    "挠度值(mm)": 1.25 * c_idx,
                    "单位": "mm",
                    "截图完整路径": dummy_img,
                })

        reporter = ExcelCalculationReporter(test_copy)
        res = reporter.fill_all(
            data_source=records,
            calc_book_path=test_copy,
            fill_mode="all",
            close_after_fill=True
        )

        self.assertTrue(res["success"], "计算书回填必须执行成功")
        self.assertGreater(res["detail_pics"], 0, "详细版必须成功插入图片")
        self.assertGreater(res["summary_pics"], 0, "截图区必须成功插入图片")
        print(f"  -> 计算书回填验证通过: 《详细版》插入 {res['detail_pics']} 张, 《截图区》插入 {res['summary_pics']} 张！")

        if os.path.exists(test_copy):
            try:
                os.remove(test_copy)
            except Exception:
                pass


if __name__ == "__main__":
    unittest.main()

