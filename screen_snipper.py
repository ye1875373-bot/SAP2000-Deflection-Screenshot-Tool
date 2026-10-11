# -*- coding: utf-8 -*-
"""
交互式屏幕区域框选器与坐标拾取器模块。
基于 PySide6 实现现代美观、顺滑的全屏半透明遮罩与十字瞄准交互。
经深度加固：动态自适应计算所有提示气泡尺寸，彻底杜绝高 DPI 缩放下的文字截断。
"""

from typing import Optional
from PySide6 import QtCore, QtGui, QtWidgets
from PySide6.QtCore import Qt, QPoint, QRect, Signal


class RegionSnipper(QtWidgets.QWidget):
    """
    全屏矩形区域框选工具 (支持高亮选区、尺寸提示、Enter确认、Esc取消)
    """
    region_selected = Signal(int, int, int, int)  # x, y, w, h
    snipper_cancelled = Signal()

    def __init__(self, title_hint: str = "请拖动鼠标框选目标区域 (Enter确认，Esc取消)", parent=None):
        super().__init__(parent)
        self.title_hint = title_hint
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.WindowStaysOnTopHint |
            Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, False)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, False)
        self.setCursor(Qt.CursorShape.CrossCursor)

        self.start_pos: Optional[QPoint] = None
        self.current_pos: Optional[QPoint] = None
        self.selected_rect: Optional[QRect] = None
        self.is_dragging = False

        self.background_pixmap: Optional[QtGui.QPixmap] = None

    def start_snip(self):
        """开始框选"""
        try:
            screen = QtGui.QGuiApplication.primaryScreen()
            geo = screen.geometry()
            self.setGeometry(geo)

            self.background_pixmap = screen.grabWindow(0)
            self.start_pos = None
            self.current_pos = None
            self.selected_rect = None
            self.is_dragging = False

            self.showFullScreen()
            self.raise_()
            self.activateWindow()
        except Exception as e:
            print(f"[RegionSnipper] 启动框选异常: {e}")
            self.snipper_cancelled.emit()
            self.close()

    def paintEvent(self, event: QtGui.QPaintEvent):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)

        # 1. 绘制底图
        if self.background_pixmap and not self.background_pixmap.isNull():
            painter.drawPixmap(0, 0, self.background_pixmap)
        else:
            painter.fillRect(self.rect(), QtGui.QColor(30, 30, 30))

        # 2. 绘制深色半透明蒙版
        painter.fillRect(self.rect(), QtGui.QColor(0, 0, 0, 110))

        # 3. 如果有选区，高亮并扣出选区
        if self.selected_rect and self.selected_rect.isValid() and self.selected_rect.width() > 1 and self.selected_rect.height() > 1:
            if self.background_pixmap and not self.background_pixmap.isNull():
                painter.drawPixmap(self.selected_rect, self.background_pixmap, self.selected_rect)

            # 绘制边框
            pen = QtGui.QPen(QtGui.QColor(230, 40, 40), 2)  # 醒目红框
            painter.setPen(pen)
            painter.drawRect(self.selected_rect)

            # 动态计算尺寸文字气泡 (按文本真实宽度自适应，杜绝截断)
            w = self.selected_rect.width()
            h = self.selected_rect.height()
            x = self.selected_rect.x()
            y = self.selected_rect.y()
            dim_text = f"选区: {w} × {h}  (X: {x}, Y: {y})"

            font = QtGui.QFont("Microsoft YaHei", 9, QtGui.QFont.Weight.Bold)
            painter.setFont(font)
            fm = painter.fontMetrics()
            bubble_w = fm.horizontalAdvance(dim_text) + 24
            bubble_h = 26

            info_rect = QRect(x, max(12, y - bubble_h - 4), bubble_w, bubble_h)
            painter.fillRect(info_rect, QtGui.QColor(0, 0, 0, 200))
            painter.setPen(QtGui.QColor(255, 255, 255))
            painter.drawText(info_rect, Qt.AlignmentFlag.AlignCenter, dim_text)

        # 4. 动态计算顶部常驻提示栏
        tip_msg = f"{self.title_hint} | 双击/Enter确认 | Esc取消"
        tip_font = QtGui.QFont("Microsoft YaHei", 10)
        painter.setFont(tip_font)
        fm_tip = painter.fontMetrics()
        tip_w = fm_tip.horizontalAdvance(tip_msg) + 36
        tip_h = 36
        hint_rect = QRect((self.width() - tip_w) // 2, 16, tip_w, tip_h)

        painter.fillRect(hint_rect, QtGui.QColor(20, 24, 32, 230))
        painter.setPen(QtGui.QPen(QtGui.QColor(0, 180, 255), 1))
        painter.drawRect(hint_rect)

        painter.setPen(QtGui.QColor(255, 255, 255))
        painter.drawText(hint_rect, Qt.AlignmentFlag.AlignCenter, tip_msg)

    def mousePressEvent(self, event: QtGui.QMouseEvent):
        if event.button() == Qt.MouseButton.LeftButton:
            self.start_pos = event.pos()
            self.current_pos = event.pos()
            self.is_dragging = True
            self.selected_rect = QRect(self.start_pos, self.current_pos)
            self.update()

    def mouseMoveEvent(self, event: QtGui.QMouseEvent):
        if self.is_dragging and self.start_pos:
            self.current_pos = event.pos()
            self.selected_rect = QRect(self.start_pos, self.current_pos).normalized()
            self.update()

    def mouseReleaseEvent(self, event: QtGui.QMouseEvent):
        if event.button() == Qt.MouseButton.LeftButton and self.is_dragging:
            self.is_dragging = False
            if self.start_pos:
                self.current_pos = event.pos()
                self.selected_rect = QRect(self.start_pos, self.current_pos).normalized()
            self.update()

    def mouseDoubleClickEvent(self, event: QtGui.QMouseEvent):
        self._confirm_selection()

    def keyPressEvent(self, event: QtGui.QKeyEvent):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._confirm_selection()
        elif event.key() == Qt.Key.Key_Escape:
            self.snipper_cancelled.emit()
            self.close()

    def _confirm_selection(self):
        if self.selected_rect and self.selected_rect.isValid() and self.selected_rect.width() > 5 and self.selected_rect.height() > 5:
            geo = self.geometry()
            abs_x = geo.x() + self.selected_rect.x()
            abs_y = geo.y() + self.selected_rect.y()
            w = self.selected_rect.width()
            h = self.selected_rect.height()
            self.region_selected.emit(abs_x, abs_y, w, h)
            self.close()
        else:
            self.snipper_cancelled.emit()
            self.close()


class PointPicker(QtWidgets.QWidget):
    """
    单点坐标拾取工具 (支持在全屏幕点击捕获绝对坐标，带有醒目的准星与提示)
    """
    point_selected = Signal(int, int)  # x, y
    picker_cancelled = Signal()

    def __init__(self, hint_text: str = "请在目标位置单击鼠标左键 (Esc取消)", parent=None):
        super().__init__(parent)
        self.hint_text = hint_text
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.WindowStaysOnTopHint |
            Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, False)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, False)
        self.setCursor(Qt.CursorShape.CrossCursor)

        self.background_pixmap: Optional[QtGui.QPixmap] = None
        self.hover_pos: Optional[QPoint] = None

    def start_pick(self):
        try:
            screen = QtGui.QGuiApplication.primaryScreen()
            geo = screen.geometry()
            self.setGeometry(geo)
            self.background_pixmap = screen.grabWindow(0)
            self.hover_pos = None

            self.setMouseTracking(True)
            self.showFullScreen()
            self.raise_()
            self.activateWindow()
        except Exception as e:
            print(f"[PointPicker] 启动拾取异常: {e}")
            self.picker_cancelled.emit()
            self.close()

    def paintEvent(self, event: QtGui.QPaintEvent):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)

        if self.background_pixmap and not self.background_pixmap.isNull():
            painter.drawPixmap(0, 0, self.background_pixmap)
        else:
            painter.fillRect(self.rect(), QtGui.QColor(30, 30, 30))

        painter.fillRect(self.rect(), QtGui.QColor(0, 0, 0, 50))

        # 绘制准星跟随
        if self.hover_pos:
            hx, hy = self.hover_pos.x(), self.hover_pos.y()
            pen = QtGui.QPen(QtGui.QColor(0, 220, 100, 180), 1, Qt.PenStyle.DashLine)
            painter.setPen(pen)
            painter.drawLine(0, hy, self.width(), hy)
            painter.drawLine(hx, 0, hx, self.height())

            painter.setPen(QtGui.QPen(QtGui.QColor(0, 255, 120), 2))
            painter.drawEllipse(self.hover_pos, 12, 12)

            coord_text = f"X: {hx}, Y: {hy}"
            font = QtGui.QFont("Consolas", 9, QtGui.QFont.Weight.Bold)
            painter.setFont(font)
            fm = painter.fontMetrics()
            tag_w = fm.horizontalAdvance(coord_text) + 20
            tag_h = 24
            tag_rect = QRect(hx + 15, hy + 15, tag_w, tag_h)
            painter.fillRect(tag_rect, QtGui.QColor(0, 0, 0, 200))
            painter.setPen(QtGui.QColor(255, 255, 255))
            painter.drawText(tag_rect, Qt.AlignmentFlag.AlignCenter, coord_text)

        # 顶部提示栏动态计算
        msg = f"{self.hint_text} | 按 Esc 取消"
        tip_font = QtGui.QFont("Microsoft YaHei", 10)
        painter.setFont(tip_font)
        fm_tip = painter.fontMetrics()
        tip_w = fm_tip.horizontalAdvance(msg) + 36
        tip_h = 36
        hint_rect = QRect((self.width() - tip_w) // 2, 16, tip_w, tip_h)

        painter.fillRect(hint_rect, QtGui.QColor(20, 24, 32, 230))
        painter.setPen(QtGui.QPen(QtGui.QColor(0, 220, 120), 1))
        painter.drawRect(hint_rect)

        painter.setPen(QtGui.QColor(255, 255, 255))
        painter.drawText(hint_rect, Qt.AlignmentFlag.AlignCenter, msg)

    def mouseMoveEvent(self, event: QtGui.QMouseEvent):
        self.hover_pos = event.pos()
        self.update()

    def mousePressEvent(self, event: QtGui.QMouseEvent):
        if event.button() == Qt.MouseButton.LeftButton:
            geo = self.geometry()
            abs_x = geo.x() + event.pos().x()
            abs_y = geo.y() + event.pos().y()
            self.point_selected.emit(abs_x, abs_y)
            self.close()

    def keyPressEvent(self, event: QtGui.QKeyEvent):
        if event.key() == Qt.Key.Key_Escape:
            self.picker_cancelled.emit()
            self.close()
