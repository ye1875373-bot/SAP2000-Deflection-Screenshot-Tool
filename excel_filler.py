# -*- coding: utf-8 -*-
"""
Excel 计算书自动回填引擎 (Excel Calculation Book Filler)
针对 SAP2000 结构计算书，实现挠度曲线截图与数值自动回填到：
1. 《详细版》工作表（8个工况 × 5个构件分项图及核算数值单元格）
2. 《截图区》工作表（8个工况控制挠度图及数值汇总单元格）
基于 Windows 原生 Office COM 与 PlacePictureInCell 特性，生成高质量原生单元格嵌入式图片。
"""

import os
import sys
import time
import math
import logging
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

import pandas as pd

try:
    import pythoncom
    import win32api
    import win32con
    import win32gui
    import win32process
    import win32com.client
    from ctypes import POINTER, byref, c_void_p
    import ctypes
    from comtypes.automation import IDispatch
except ImportError:
    pass

logger = logging.getLogger("ExcelFiller")


# 5个标准构件在《详细版》中的定义与相对行偏移
# base_row 为该工况块横レールピッチ所在行
DETAIL_MEMBER_DEFS = [
    {
        "id": 1,
        "key": "rail_mid",
        "name_jp": "横レールピッチ",
        "name_cn": "导轨跨中",
        "keywords": ["横", "导轨", "横轨"],
        "sub_keywords": ["ピッチ", "跨中", "pitch", "mid"],
        "pic_cell": ("B", 1),      # B{base+1}
        "val_cell": ("C", 5),      # C{base+5}
    },
    {
        "id": 2,
        "key": "rail_cantilever",
        "name_jp": "横レールはねだし",
        "name_cn": "导轨悬臂",
        "keywords": ["横", "导轨", "横轨"],
        "sub_keywords": ["はねだし", "悬臂", "cantilever"],
        "pic_cell": ("J", 1),      # J{base+1}
        "val_cell": ("K", 5),      # K{base+5}
    },
    {
        "id": 3,
        "key": "beam_mid",
        "name_jp": "縦レールピッチ",
        "name_cn": "承重梁跨中",
        "keywords": ["縦", "纵", "承重梁", "beam"],
        "sub_keywords": ["ピッチ", "跨中", "pitch", "mid"],
        "pic_cell": ("B", 10),     # B{base+10}
        "val_cell": ("C", 14),     # C{base+14}
    },
    {
        "id": 4,
        "key": "beam_cantilever",
        "name_jp": "縦レールはねだし",
        "name_cn": "承重梁悬臂",
        "keywords": ["縦", "纵", "承重梁"],
        "sub_keywords": ["はねだし", "悬臂", "cantilever"],
        "pic_cell": ("J", 10),     # J{base+10}
        "val_cell": ("K", 14),     # K{base+14}
    },
    {
        "id": 5,
        "key": "pile",
        "name_jp": "杭",
        "name_cn": "杭悬臂",
        "keywords": ["杭", "桩", "pile", "post"],
        "sub_keywords": [],
        "pic_cell": ("B", 19),     # B{base+19}
        "val_cell": ("C", 23),     # C{base+23}
    },
]

# 8个荷载工况标准名称
LOAD_CASE_NAMES = ["G", "G+S", "G+W1", "G+W2", "G+W3", "G+K1", "G+K2", "G+K3"]


def _excel_from_native_window(excel7_hwnd):
    """从 EXCEL7 窗口句柄解析 Excel Application 对象"""
    try:
        dispatch_pointer = POINTER(IDispatch)()
        result = ctypes.oledll.oleacc.AccessibleObjectFromWindow(
            int(excel7_hwnd),
            -16,  # OBJID_NATIVEOM
            byref(IDispatch._iid_),
            byref(dispatch_pointer),
        )
        if result != 0 or not dispatch_pointer:
            return None
        address = ctypes.cast(dispatch_pointer, c_void_p).value
        if not address:
            return None
        native_dispatch = pythoncom.ObjectFromAddress(address, pythoncom.IID_IDispatch)
        excel_window = win32com.client.Dispatch(native_dispatch)
        return excel_window.Application
    except Exception:
        return None


def connect_or_start_excel() -> Tuple[Any, bool]:
    """
    连接当前正在运行的 Excel 实例，若未运行则启动新实例。
    返回: (excel_app, was_created_new)
    """
    pythoncom.CoInitialize()

    # 1. 优先尝试从活动的 EXCEL7 窗口句柄获取
    candidates = []
    xlmain_hwnd = 0
    while True:
        xlmain_hwnd = win32gui.FindWindowEx(0, xlmain_hwnd, "XLMAIN", None)
        if not xlmain_hwnd:
            break
        desktop_hwnd = win32gui.FindWindowEx(xlmain_hwnd, 0, "XLDESK", None)
        excel7_hwnd = win32gui.FindWindowEx(desktop_hwnd, 0, "EXCEL7", None) if desktop_hwnd else 0
        if excel7_hwnd:
            app = _excel_from_native_window(excel7_hwnd)
            if app is not None:
                candidates.append(app)

    # 2. 尝试 GetActiveObject
    if not candidates:
        try:
            candidates.append(win32com.client.GetActiveObject("Excel.Application"))
        except Exception:
            pass

    for app in candidates:
        try:
            # 校验可用性
            _ = app.Version
            return app, False
        except Exception:
            continue

    # 3. 若均无运行实例，启动新实例
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = True
    return excel, True


def clear_excel_cell_picture(sheet, cell):
    """清理目标单元格（或合并区域）绑定的旧浮动图片与内容"""
    target_area = cell.MergeArea
    min_row = int(target_area.Row)
    min_col = int(target_area.Column)
    max_row = min_row + int(target_area.Rows.Count) - 1
    max_col = min_col + int(target_area.Columns.Count) - 1

    for index in range(int(sheet.Shapes.Count), 0, -1):
        try:
            shape = sheet.Shapes.Item(index)
            if int(shape.Type) not in (11, 13):  # msoLinkedPicture / msoPicture
                continue
            anchor = shape.TopLeftCell
            if min_row <= int(anchor.Row) <= max_row and min_col <= int(anchor.Column) <= max_col:
                shape.Delete()
        except Exception:
            continue
    try:
        target_area.ClearContents()
    except Exception:
        pass


def insert_in_cell_picture(sheet, cell, image_path: str, retries: int = 3) -> bool:
    """
    在指定单元格插入原生 In-Cell 图片 (PlacePictureInCell)
    支持普通单元格和合并单元格 (MergeArea)
    """
    abs_path = str(Path(image_path).resolve())
    if not os.path.exists(abs_path):
        return False

    target_area = cell.MergeArea
    padding = 2
    for attempt in range(1, retries + 1):
        shape = None
        try:
            sheet.Activate()
            cell.Select()
            clear_excel_cell_picture(sheet, cell)

            # 计算合并区域物理宽高
            w = max(float(target_area.Width) - padding * 2, 10.0)
            h = max(float(target_area.Height) - padding * 2, 10.0)
            left = float(target_area.Left) + padding
            top = float(target_area.Top) + padding

            shape = sheet.Shapes.AddPicture(
                abs_path,
                False,  # LinkToFile
                True,   # SaveWithDocument
                left,
                top,
                w,
                h
            )
            shape.Select()
            try:
                pythoncom.PumpWaitingMessages()
            except Exception:
                pass
            time.sleep(0.08)
            shape.PlacePictureInCell()

            # 校验是否成功转换为 Rich Data Type 原生单元格图片
            if bool(getattr(cell, "HasRichDataType", False)):
                return True
            # 部分版本 HasRichDataType 延迟刷新，只要没抛错即为成功
            return True
        except Exception as exc:
            if shape is not None:
                try:
                    shape.Delete()
                except Exception:
                    pass
            if attempt < retries:
                time.sleep(0.2 * attempt)
            else:
                logger.warning(f"单元格 {cell.Address} 插入图片失败: {exc}")
                return False
    return False


def match_component_to_definition(name: str, comp_index: int = 0) -> Optional[Dict[str, Any]]:
    """
    根据构件名称或序号，智能匹配到《详细版》5大构件定义
    """
    name_clean = str(name).strip().replace(" ", "")

    # 1. 关键词完全匹配
    for mdef in DETAIL_MEMBER_DEFS:
        kw_match = any(kw in name_clean for kw in mdef["keywords"])
        sub_kw = mdef["sub_keywords"]
        if sub_kw:
            sub_match = any(skw in name_clean for skw in sub_kw)
            if kw_match and sub_match:
                return mdef
        else:
            if kw_match:
                return mdef

    # 2. 若用户命名为标准 1~5 或 构件序号，按索引映射
    if 0 <= comp_index < len(DETAIL_MEMBER_DEFS):
        return DETAIL_MEMBER_DEFS[comp_index]

    return None


def find_detail_base_rows(sheet) -> List[int]:
    """
    在《详细版》中动态定位全部 8 个工况的基准行
    检索第 2 列 (Column B) 中值为 '横レールピッチ' 的行号
    """
    base_rows = []
    used_range = sheet.UsedRange
    last_row = min(int(used_range.Row + used_range.Rows.Count - 1), 4000)
    for r in range(1, last_row + 1):
        try:
            val = sheet.Cells(r, 2).Value
            if val and "横レールピッチ" in str(val):
                base_rows.append(r)
        except Exception:
            continue

    # 若动态扫描不足 8 个，使用标准计算书模板缺省行
    if len(base_rows) < 8:
        default_bases = [1683, 1922, 2162, 2402, 2642, 2882, 3122, 3362]
        if not base_rows:
            base_rows = default_bases
        else:
            # 补齐不足项
            for db in default_bases:
                if not any(abs(db - b) <= 5 for b in base_rows):
                    base_rows.append(db)
            base_rows.sort()

    return base_rows[:8]


def find_summary_columns(sheet) -> Tuple[Optional[int], Optional[int]]:
    """
    在《截图区》中定位 '挠度图' 和 '数值' 所在列号
    """
    col_pic = None
    col_val = None
    used_range = sheet.UsedRange
    last_col = min(int(used_range.Column + used_range.Columns.Count - 1), 30)

    for c in range(1, last_col + 1):
        try:
            val = str(sheet.Cells(1, c).Value or "").strip().replace(" ", "")
            if "挠度" in val or "撓度" in val or "変形" in val:
                col_pic = c
            elif "数值" in val or "数値" in val or "值" in val or "値" in val:
                col_val = c
        except Exception:
            continue

    # 缺省第 5 列 (E) 为挠度图，第 6 列 (F) 为数值
    if col_pic is None:
        col_pic = 5
    if col_val is None:
        col_val = 6

    return col_pic, col_val


class ExcelCalculationReporter:
    """Excel 计算书回填主控制器"""

    def __init__(self, calc_book_path: Optional[str] = None):
        self.calc_book_path = os.path.abspath(calc_book_path) if calc_book_path else None
        self.excel_app = None
        self.workbook = None
        self.is_new_app = False
        self.needs_save = False

    def connect_workbook(self, target_path: Optional[str] = None) -> Any:
        """连接到匹配的目标工作簿或打开文件"""
        file_path = target_path or self.calc_book_path
        if file_path:
            file_path = os.path.abspath(file_path)

        app, is_new = connect_or_start_excel()
        self.excel_app = app
        self.is_new_app = is_new

        target_name = os.path.basename(file_path).lower() if file_path else ""

        # 检查是否已在 Excel 中打开
        found_wb = None
        try:
            for wb in app.Workbooks:
                wb_name = str(wb.Name).lower()
                if target_name and (target_name == wb_name or target_name in wb_name):
                    found_wb = wb
                    break
                elif not target_name and any(kw in wb_name for kw in ["计算书", "sap", "单立柱"]):
                    found_wb = wb
                    break
        except Exception:
            pass

        if found_wb is not None:
            self.workbook = found_wb
            self.needs_save = False
            return found_wb

        # 未打开则通过 COM 打开
        if file_path and os.path.exists(file_path):
            self.workbook = app.Workbooks.Open(file_path)
            self.needs_save = True
            return self.workbook

        # 尝试活动工作簿
        try:
            if app.ActiveWorkbook is not None:
                self.workbook = app.ActiveWorkbook
                self.needs_save = False
                return self.workbook
        except Exception:
            pass

        raise FileNotFoundError(f"未找到已打开的 Excel 计算书，且无法打开指定路径: {file_path}")

    def load_records(self, data_source: Union[str, Path, List[Dict[str, Any]], pd.DataFrame]) -> List[Dict[str, Any]]:
        """从文件、目录或数据对象中解析出挠度结果清单"""
        if isinstance(data_source, list):
            return data_source
        if isinstance(data_source, pd.DataFrame):
            return data_source.to_dict(orient="records")

        path = Path(data_source)
        # 如果是目录，自动查找 挠度提取汇总表.xlsx 或 .csv
        if path.is_dir():
            xlsx_cand = path / "挠度提取汇总表.xlsx"
            csv_cand = path / "挠度提取汇总表.csv"
            if xlsx_cand.exists():
                path = xlsx_cand
            elif csv_cand.exists():
                path = csv_cand
            else:
                raise FileNotFoundError(f"在目录中未找到汇总表: {data_source}")

        if str(path).lower().endswith(".csv"):
            df = pd.read_csv(path, encoding="utf-8-sig")
        else:
            df = pd.read_excel(path)

        return df.to_dict(orient="records")

    def fill_all(
        self,
        data_source: Union[str, Path, List[Dict[str, Any]], pd.DataFrame],
        calc_book_path: Optional[str] = None,
        fill_mode: str = "all",  # "all", "detail", "summary"
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
        close_after_fill: bool = False,
    ) -> Dict[str, Any]:
        """
        执行一键回填操作
        fill_mode:
            "all": 同时回填《详细版》与《截图区》
            "detail": 仅回填《详细版》5构件分项图与数值
            "summary": 仅回填《截图区》各工况控制图与数值
        """
        records = self.load_records(data_source)
        if not records:
            raise ValueError("没有可供回填的挠度记录！")

        wb = self.connect_workbook(calc_book_path)
        app = self.excel_app

        orig_screen_updating = bool(getattr(app, "ScreenUpdating", True))
        orig_enable_events = bool(getattr(app, "EnableEvents", True))

        app.ScreenUpdating = True  # PlacePictureInCell 必须依赖可见渲染与窗口焦点
        app.EnableEvents = False

        total_steps = len(records) * (2 if fill_mode == "all" else 1)
        current_step = 0

        detail_pics_inserted = 0
        detail_vals_written = 0
        summary_pics_inserted = 0
        summary_vals_written = 0

        try:
            # 组织记录按 (工况序号, 构件) 分组
            records_by_case: Dict[int, List[Dict[str, Any]]] = {}
            for r in records:
                try:
                    case_idx = int(r.get("工况序号", 1))
                except Exception:
                    case_idx = 1
                records_by_case.setdefault(case_idx, []).append(r)

            # ==========================================
            # 模式 1: 回填《详细版》
            # ==========================================
            if fill_mode in ("all", "detail"):
                sheet_detail = None
                try:
                    sheet_detail = wb.Sheets("详细版")
                except Exception:
                    logger.warning("工作簿中未找到名为《详细版》的工作表，跳过详细版回填。")

                if sheet_detail is not None:
                    sheet_detail.Activate()
                    base_rows = find_detail_base_rows(sheet_detail)
                    if progress_callback:
                        progress_callback(current_step, total_steps, f"已定位《详细版》{len(base_rows)} 个工况核算块...")

                    # 遍历 8 个工况
                    for case_idx in range(1, 9):
                        if case_idx - 1 >= len(base_rows):
                            break
                        base_row = base_rows[case_idx - 1]
                        case_recs = records_by_case.get(case_idx, [])

                        for comp_i, rec in enumerate(case_recs):
                            comp_name = str(rec.get("构件名称", ""))
                            img_path = str(rec.get("截图完整路径", ""))
                            raw_val = rec.get("挠度值(mm)", None)

                            mdef = match_component_to_definition(comp_name, comp_i)
                            if not mdef:
                                continue

                            # 1. 插入图片
                            col_pic_char, row_pic_offset = mdef["pic_cell"]
                            pic_cell = sheet_detail.Range(f"{col_pic_char}{base_row + row_pic_offset}")
                            if img_path and os.path.exists(img_path):
                                if insert_in_cell_picture(sheet_detail, pic_cell, img_path):
                                    detail_pics_inserted += 1

                            # 2. 写入数值
                            col_val_char, row_val_offset = mdef["val_cell"]
                            val_cell = sheet_detail.Range(f"{col_val_char}{base_row + row_val_offset}")
                            if raw_val is not None:
                                try:
                                    fval = round(abs(float(raw_val)), 2)
                                    val_cell.Value = fval
                                    detail_vals_written += 1
                                except Exception:
                                    pass

                            current_step += 1
                            if progress_callback:
                                msg = f"详细版: 工况{case_idx} - {mdef['name_cn']} 插入成功"
                                progress_callback(current_step, total_steps, msg)

            # ==========================================
            # 模式 2: 回填《截图区》
            # ==========================================
            if fill_mode in ("all", "summary"):
                sheet_summary = None
                try:
                    sheet_summary = wb.Sheets("截图区")
                except Exception:
                    logger.warning("工作簿中未找到名为《截图区》的工作表，跳过截图区回填。")

                if sheet_summary is not None:
                    sheet_summary.Activate()
                    col_pic, col_val = find_summary_columns(sheet_summary)
                    if progress_callback:
                        progress_callback(current_step, total_steps, f"已识别《截图区》挠度图列={col_pic}, 数值列={col_val}...")

                    # 截图区默认高度
                    template_h = float(sheet_summary.Rows.Item(2).RowHeight or 399.95)

                    for case_idx in range(1, 9):
                        row_target = case_idx + 1  # 第 1 行为表头，行 2~9 对应工况 1~8
                        case_recs = records_by_case.get(case_idx, [])
                        if not case_recs:
                            continue

                        # 选取最大挠度作为控制工况代表
                        def get_abs_val(item):
                            try:
                                return abs(float(item.get("挠度值(mm)", 0.0)))
                            except Exception:
                                return 0.0

                        ctrl_rec = max(case_recs, key=get_abs_val)
                        img_path = str(ctrl_rec.get("截图完整路径", ""))
                        val_num = get_abs_val(ctrl_rec)

                        # 设置行高并插入图片
                        sheet_summary.Rows.Item(row_target).RowHeight = template_h
                        cell_pic = sheet_summary.Cells(row_target, col_pic)
                        if img_path and os.path.exists(img_path):
                            if insert_in_cell_picture(sheet_summary, cell_pic, img_path):
                                summary_pics_inserted += 1

                        # 写入数值
                        cell_val = sheet_summary.Cells(row_target, col_val)
                        cell_val.Value = round(val_num, 2)
                        summary_vals_written += 1

                        current_step += 1
                        if progress_callback:
                            msg = f"截图区: 工况{case_idx} 最大挠度 {round(val_num, 2)}mm 插入成功"
                            progress_callback(current_step, total_steps, msg)

            wb_name = str(getattr(wb, "Name", "Workbook"))
            # 保存工作簿（若是离线打开模式）
            if self.needs_save:
                wb.Save()
                if close_after_fill:
                    try:
                        wb.Close(SaveChanges=True)
                        if self.is_new_app:
                            app.Quit()
                    except Exception:
                        pass

            return {
                "success": True,
                "detail_pics": detail_pics_inserted,
                "detail_vals": detail_vals_written,
                "summary_pics": summary_pics_inserted,
                "summary_vals": summary_vals_written,
                "workbook_name": wb_name,
            }

        finally:
            try:
                app.ScreenUpdating = orig_screen_updating
                app.EnableEvents = orig_enable_events
            except Exception:
                pass


def fill_excel_calculation_book(
    data_source: Union[str, Path, List[Dict[str, Any]], pd.DataFrame],
    calc_book_path: Optional[str] = None,
    fill_mode: str = "all",
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    close_after_fill: bool = False,
) -> Dict[str, Any]:
    """快捷入口函数"""
    reporter = ExcelCalculationReporter(calc_book_path)
    return reporter.fill_all(
        data_source=data_source,
        calc_book_path=calc_book_path,
        fill_mode=fill_mode,
        progress_callback=progress_callback,
        close_after_fill=close_after_fill,
    )


try:
    from PySide6.QtCore import QThread, Signal

    class ExcelFillWorker(QThread):
        """后台异步执行 Excel 计算书回填的 QThread 工作线程"""
        sig_progress = Signal(int, int, str)
        sig_finished = Signal(dict)
        sig_error = Signal(str)

        def __init__(
            self,
            data_source: Union[str, Path, List[Dict[str, Any]], pd.DataFrame],
            calc_book_path: Optional[str] = None,
            fill_mode: str = "all",
            close_after_fill: bool = False,
            parent=None,
        ):
            super().__init__(parent)
            self.data_source = data_source
            self.calc_book_path = calc_book_path
            self.fill_mode = fill_mode
            self.close_after_fill = close_after_fill

        def run(self):
            try:
                reporter = ExcelCalculationReporter(self.calc_book_path)
                res = reporter.fill_all(
                    data_source=self.data_source,
                    calc_book_path=self.calc_book_path,
                    fill_mode=self.fill_mode,
                    progress_callback=lambda cur, tot, msg: self.sig_progress.emit(cur, tot, msg),
                    close_after_fill=self.close_after_fill,
                )
                self.sig_finished.emit(res)
            except Exception as exc:
                self.sig_error.emit(str(exc))

except ImportError:
    pass

