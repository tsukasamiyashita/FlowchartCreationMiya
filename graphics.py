import copy
import html
import math
import uuid

from PyQt6.QtCore import Qt, QRectF, QPointF, QLineF
from PyQt6.QtGui import (
    QPen, QBrush, QColor, QPainter, QPainterPath,
    QPainterPathStroker, QUndoCommand, QPolygonF, QKeySequence, QShortcut
)
from PyQt6.QtWidgets import (
    QGraphicsScene, QGraphicsView, QGraphicsPathItem, QGraphicsTextItem,
    QGraphicsItem, QGraphicsEllipseItem, QGraphicsRectItem, QGraphicsLineItem,
    QGraphicsItemGroup, QStyle, QDialog, QVBoxLayout, QHBoxLayout,
    QLabel, QTextEdit, QPushButton, QMenu
)

from theme import (
    LIGHT_CANVAS_BG, LIGHT_GRID_MINOR, LIGHT_GRID_MAJOR,
    LIGHT_BORDER_COLOR, LIGHT_TEXT_COLOR, LIGHT_ACCENT_COLOR,
    LIGHT_HIGHLIGHT_COLOR, NODE_DEFAULT_COLORS, NODE_DEFAULT_LINE_COLORS
)

GRID_SIZE = 20
MIN_NODE_W = 40
MIN_NODE_H = 30
MIN_ZOOM = 0.15
MAX_ZOOM = 5.0


NODE_DEFAULT_TEXTS = {
    "process": "処理",
    "decision": "分岐",
    "data": "データ",
    "terminal": "開始・終了",
    "text": "テキスト",
}

NODE_TYPE_NAMES_JA = {
    "process": "処理",
    "decision": "分岐",
    "data": "データ",
    "terminal": "端子",
    "text": "テキスト",
}


def snap_to_grid(val: float, enabled: bool = True) -> float:
    if not enabled:
        return val
    return round(val / GRID_SIZE) * GRID_SIZE


class TextEditDialog(QDialog):
    """ノードやエッジのテキスト編集用ダイアログ（Ctrl+Enterで確定可能）"""

    def __init__(self, parent, title, label_text, initial_text):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumSize(420, 280)

        layout = QVBoxLayout(self)
        header_layout = QHBoxLayout()
        header_layout.addWidget(QLabel(label_text))
        hint = QLabel("Ctrl+Enter で決定")
        hint.setStyleSheet("color: #64748B; font-size: 11px;")
        header_layout.addStretch()
        header_layout.addWidget(hint)
        layout.addLayout(header_layout)

        self.editor = QTextEdit()
        self.editor.setPlainText(initial_text)
        self.editor.setStyleSheet(
            "QTextEdit {"
            "  background-color: #FFFFFF;"
            "  color: #1E293B;"
            "  border: 2px solid #2563EB;"
            "  border-radius: 6px;"
            "  font-family: 'Segoe UI', 'Meiryo', sans-serif;"
            "  font-size: 15px;"
            "  padding: 8px;"
            "}"
        )
        layout.addWidget(self.editor)

        btns = QHBoxLayout()
        self.ok_btn = QPushButton("決定")
        self.ok_btn.setStyleSheet(
            "QPushButton { background-color: #2563EB; color: white; border: none; "
            "font-weight: bold; padding: 6px 20px; border-radius: 5px; }"
            "QPushButton:hover { background-color: #1D4ED8; }"
        )
        self.ok_btn.clicked.connect(self.accept)

        self.cancel_btn = QPushButton("キャンセル")
        self.cancel_btn.clicked.connect(self.reject)

        btns.addStretch()
        btns.addWidget(self.ok_btn)
        btns.addWidget(self.cancel_btn)
        layout.addLayout(btns)

        # Ctrl+Enter / Ctrl+Return で確定
        QShortcut(QKeySequence("Ctrl+Return"), self, self.accept)
        QShortcut(QKeySequence("Ctrl+Enter"), self, self.accept)

        self.editor.setFocus()
        self.editor.selectAll()

    def get_text(self) -> str:
        return self.editor.toPlainText()


class SceneStateCommand(QUndoCommand):
    """シーン全体のスナップショットを安全に管理する Undo/Redo コマンド"""

    def __init__(self, main_window, old_state, new_state, description):
        super().__init__(description)
        self.main_window = main_window
        self.old_state = copy.deepcopy(old_state)
        self.new_state = copy.deepcopy(new_state)
        self.is_first_redo = True

    def undo(self):
        self.main_window.load_scene_json(
            self.old_state, clear_scene=True, generate_new_ids=False, is_undo_redo=True
        )
        self.main_window.last_state = copy.deepcopy(self.old_state)

    def redo(self):
        if self.is_first_redo:
            self.is_first_redo = False
            return
        self.main_window.load_scene_json(
            self.new_state, clear_scene=True, generate_new_ids=False, is_undo_redo=True
        )
        self.main_window.last_state = copy.deepcopy(self.new_state)


class FlowchartView(QGraphicsView):
    """高速描画・パン移動・ズーム制御・D&D読込に対応したキャンバスビュー"""

    def __init__(self, scene):
        super().__init__(scene)
        self.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        self.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        self.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        self.setViewportUpdateMode(QGraphicsView.ViewportUpdateMode.SmartViewportUpdate)
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setDragMode(QGraphicsView.DragMode.RubberBandDrag)
        self.setRubberBandSelectionMode(Qt.ItemSelectionMode.IntersectsItemShape)
        self.setMouseTracking(True)
        self.setAcceptDrops(True)

        self.zoom_factor = 1.15
        self._panning = False
        self._space_pressed = False
        self._pan_start = QPointF()
        self._saved_cursor = None

    def current_zoom(self) -> float:
        return self.transform().m11()

    def apply_zoom_factor(self, factor: float):
        current = self.current_zoom()
        target = current * factor
        if target < MIN_ZOOM:
            factor = MIN_ZOOM / current
        elif target > MAX_ZOOM:
            factor = MAX_ZOOM / current
        if abs(factor - 1.0) > 1e-4:
            self.scale(factor, factor)
        self._notify_zoom_changed()

    def set_zoom_level(self, level: float):
        level = max(MIN_ZOOM, min(MAX_ZOOM, level))
        self.resetTransform()
        self.scale(level, level)
        self._notify_zoom_changed()

    def fit_contents(self):
        scene = self.scene()
        if not scene or not hasattr(scene, "get_content_bounding_rect"):
            return
        rect = scene.get_content_bounding_rect()
        if rect.isEmpty():
            self.set_zoom_level(1.0)
            self.centerOn(0, 0)
            return
        padded = rect.adjusted(-60, -60, 60, 60)
        self.fitInView(padded, Qt.AspectRatioMode.KeepAspectRatio)
        # 拡大しすぎないよう上限を 1.5 倍に抑える
        if self.current_zoom() > 1.5:
            self.set_zoom_level(1.5)
            self.centerOn(padded.center())
        self._notify_zoom_changed()

    def _notify_zoom_changed(self):
        scene = self.scene()
        if scene and hasattr(scene, "main_window"):
            scene.main_window.update_zoom_label()

    def wheelEvent(self, event):
        mods = event.modifiers()
        if mods & Qt.KeyboardModifier.ControlModifier:
            if event.angleDelta().y() > 0:
                self.apply_zoom_factor(self.zoom_factor)
            elif event.angleDelta().y() < 0:
                self.apply_zoom_factor(1.0 / self.zoom_factor)
            event.accept()
        elif mods & Qt.KeyboardModifier.ShiftModifier:
            delta = event.angleDelta().y()
            if delta == 0:
                delta = event.angleDelta().x()
            self.horizontalScrollBar().setValue(self.horizontalScrollBar().value() - delta)
            event.accept()
        else:
            super().wheelEvent(event)

    def mousePressEvent(self, event):
        # 中ボタン、またはスペース押下中の左ドラッグでパン移動
        if event.button() == Qt.MouseButton.MiddleButton or (
            self._space_pressed and event.button() == Qt.MouseButton.LeftButton
        ):
            self._panning = True
            self._pan_start = event.position()
            self._saved_cursor = self.viewport().cursor()
            self.viewport().setCursor(Qt.CursorShape.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._panning:
            delta = event.position() - self._pan_start
            self._pan_start = event.position()
            self.horizontalScrollBar().setValue(int(self.horizontalScrollBar().value() - delta.x()))
            self.verticalScrollBar().setValue(int(self.verticalScrollBar().value() - delta.y()))
            event.accept()
            return

        scene = self.scene()
        if scene and hasattr(scene, "main_window"):
            scene_pos = self.mapToScene(event.position().toPoint())
            scene.main_window.update_cursor_pos_label(scene_pos)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._panning and event.button() in (Qt.MouseButton.MiddleButton, Qt.MouseButton.LeftButton):
            self._panning = False
            if self._space_pressed:
                self.viewport().setCursor(Qt.CursorShape.OpenHandCursor)
            elif self._saved_cursor is not None:
                self.viewport().setCursor(self._saved_cursor)
                self._saved_cursor = None
            else:
                self.viewport().unsetCursor()
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def leaveEvent(self, event):
        if hasattr(self.scene(), "hide_preview_node"):
            self.scene().hide_preview_node()
        super().leaveEvent(event)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Space and not event.isAutoRepeat():
            self._space_pressed = True
            if not self._panning:
                self._saved_cursor = self.viewport().cursor()
                self.viewport().setCursor(Qt.CursorShape.OpenHandCursor)
            event.accept()
            return

        if event.key() == Qt.Key.Key_Escape:
            if self.scene() and hasattr(self.scene(), "main_window"):
                self.scene().main_window.cancel_current_action()
                event.accept()
                return

        if (
            event.key() in (
                Qt.Key.Key_1, Qt.Key.Key_2, Qt.Key.Key_3, Qt.Key.Key_4,
                Qt.Key.Key_5, Qt.Key.Key_6, Qt.Key.Key_7,
            )
            and event.modifiers() == Qt.KeyboardModifier.NoModifier
        ):
            if self.scene() and hasattr(self.scene(), "main_window"):
                self.scene().main_window.keyPressEvent(event)
                event.accept()
                return

        if event.key() in (Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down):
            scene = self.scene()
            if scene and hasattr(scene, "main_window"):
                if scene.selectedItems():
                    step = GRID_SIZE if not (event.modifiers() & Qt.KeyboardModifier.ShiftModifier) else 5
                    dx = (-step if event.key() == Qt.Key.Key_Left else (step if event.key() == Qt.Key.Key_Right else 0))
                    dy = (-step if event.key() == Qt.Key.Key_Up else (step if event.key() == Qt.Key.Key_Down else 0))
                    scene.main_window.nudge_selected_items(dx, dy)
                else:
                    scene.main_window.keyPressEvent(event)
                event.accept()
                return

        super().keyPressEvent(event)

    def keyReleaseEvent(self, event):
        if event.key() == Qt.Key.Key_Space and not event.isAutoRepeat():
            self._space_pressed = False
            if not self._panning:
                if self._saved_cursor is not None:
                    self.viewport().setCursor(self._saved_cursor)
                    self._saved_cursor = None
                else:
                    self.viewport().unsetCursor()
            event.accept()
            return
        super().keyReleaseEvent(event)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith((".json", ".xml", ".drawio")):
                    event.acceptProposedAction()
                    return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                local_path = url.toLocalFile()
                if local_path.lower().endswith((".json", ".xml", ".drawio")):
                    scene = self.scene()
                    if scene and hasattr(scene, "main_window"):
                        scene.main_window.open_dropped_file(local_path)
                    event.acceptProposedAction()
                    return
        super().dropEvent(event)


class ResizeHandleItem(QGraphicsRectItem):
    """選択中ノードの四隅に表示されるリサイズ用ハンドル"""

    HANDLE_SIZE = 8

    def __init__(self, corner: str, parent_node):
        half = self.HANDLE_SIZE / 2
        super().__init__(-half, -half, self.HANDLE_SIZE, self.HANDLE_SIZE, parent_node)
        self.corner = corner  # "tl", "tr", "bl", "br"
        self.parent_node = parent_node
        self._dragging = False
        self._start_scene_pos = QPointF()
        self._start_w = 0.0
        self._start_h = 0.0
        self._start_node_pos = QPointF()

        self.setBrush(QBrush(QColor("#FFFFFF")))
        self.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 1.8))
        self.setZValue(50)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIgnoresTransformations, False)
        self.setAcceptedMouseButtons(Qt.MouseButton.LeftButton)

        if corner in ("tl", "br"):
            self.setCursor(Qt.CursorShape.SizeFDiagCursor)
        else:
            self.setCursor(Qt.CursorShape.SizeBDiagCursor)
        self.hide()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._dragging = True
            self._start_scene_pos = event.scenePos()
            self._start_w = self.parent_node.w
            self._start_h = self.parent_node.h
            self._start_node_pos = QPointF(self.parent_node.scenePos())
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if not self._dragging:
            super().mouseMoveEvent(event)
            return

        scene = self.scene()
        snap = scene.snap_enabled if scene and hasattr(scene, "snap_enabled") else True
        delta = event.scenePos() - self._start_scene_pos

        sx = -1 if "l" in self.corner else 1
        sy = -1 if "t" in self.corner else 1

        raw_w = self._start_w + sx * delta.x()
        raw_h = self._start_h + sy * delta.y()

        new_w = max(MIN_NODE_W, snap_to_grid(raw_w, snap))
        new_h = max(MIN_NODE_H, snap_to_grid(raw_h, snap))

        # 反対側の角を基準に中心座標をシフトして自然なリサイズにする
        dw = new_w - self._start_w
        dh = new_h - self._start_h
        new_cx = self._start_node_pos.x() + sx * (dw / 2.0)
        new_cy = self._start_node_pos.y() + sy * (dh / 2.0)

        self.parent_node._bypass_grid_snap = True
        try:
            self.parent_node.setPos(new_cx, new_cy)
            self.parent_node.set_size(new_w, new_h)
        finally:
            self.parent_node._bypass_grid_snap = False

        if scene and hasattr(scene, "main_window"):
            scene.main_window.sync_size_spinboxes(new_w, new_h)
        event.accept()

    def mouseReleaseEvent(self, event):
        if self._dragging and event.button() == Qt.MouseButton.LeftButton:
            self._dragging = False
            scene = self.scene()
            # 中心座標をグリッドに整列（任意）しつつ Undo 記録
            if scene and hasattr(scene, "main_window"):
                if self.parent_node.w != self._start_w or self.parent_node.h != self._start_h:
                    scene.main_window.push_undo_state("図形のサイズ変更")
                    scene.main_window.sync_size_spinboxes(self.parent_node.w, self.parent_node.h)
            event.accept()
            return
        super().mouseReleaseEvent(event)


class NodeGroupItem(QGraphicsItemGroup):
    """移動時にグリッドスナップと子ノードのエッジ追従を正しく行うグループアイテム"""

    def __init__(self):
        super().__init__()
        self._bypass_grid_snap = False
        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
            | QGraphicsItem.GraphicsItemFlag.ItemIsMovable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
        )

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionChange and self.scene():
            if self._bypass_grid_snap:
                return value
            snap = getattr(self.scene(), "snap_enabled", True)
            return QPointF(snap_to_grid(value.x(), snap), snap_to_grid(value.y(), snap))
        elif change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            for child in self.childItems():
                if isinstance(child, NodeItem):
                    child.update_connected_edges()
        return super().itemChange(change, value)

    def paint(self, painter, option, widget=None):
        if self.isSelected():
            painter.save()
            painter.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 1.5, Qt.PenStyle.DashLine))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(self.boundingRect().adjusted(-4, -4, 4, 4), 6, 6)
            painter.restore()


class NodeItem(QGraphicsPathItem):
    """フローチャートの図形・テキストノード"""

    def __init__(
        self,
        x,
        y,
        text="処理",
        node_type="process",
        node_id=None,
        bg_color=None,
        text_color=None,
        w=100,
        h=50,
        line_color=None,
        font_size=9,
        z_value=0.0,
    ):
        super().__init__()
        self.node_type = node_type
        self.node_id = node_id if node_id else str(uuid.uuid4())
        self.raw_text = text
        self.edges = []
        self.orig_x = x
        self.orig_y = y
        self._bypass_grid_snap = False
        self._is_highlighted = False
        self._is_preview = False
        self._local_polygon_cache = []

        # デフォルト背景色（ライトモード固定・種別ごとに見やすく配色）
        if bg_color:
            self.bg_color = QColor(bg_color)
        else:
            default_bg = NODE_DEFAULT_COLORS.get(node_type, "#EBF5FF")
            self.bg_color = QColor(0, 0, 0, 0) if default_bg is None else QColor(default_bg)

        # デフォルト文字色
        if text_color:
            self.text_color = QColor(text_color)
        else:
            self.text_color = QColor(LIGHT_TEXT_COLOR)

        # デフォルト線色
        if line_color:
            self.line_color = QColor(line_color)
        else:
            self.line_color = None

        self.font_family = "ＭＳ ゴシック"
        self.font_size = int(font_size)
        self.w = float(w)
        self.h = float(h)

        self.setPos(x, y)
        self.setZValue(float(z_value))
        self.setBrush(QBrush(self.bg_color))
        self.update_pen()
        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsMovable
            | QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
            | QGraphicsItem.GraphicsItemFlag.ItemSendsScenePositionChanges
        )

        self.text_item = QGraphicsTextItem()
        self.text_item.setParentItem(self)
        self.text_item.setDefaultTextColor(self.text_color)

        f = self.text_item.font()
        f.setFamily(self.font_family)
        f.setPointSize(self.font_size)
        self.text_item.setFont(f)

        # 四隅リサイズハンドル
        self.resize_handles = {
            corner: ResizeHandleItem(corner, self) for corner in ("tl", "tr", "bl", "br")
        }

        self.update_path()
        self.set_text(text)

    def get_local_polygon_points(self):
        return self._local_polygon_cache

    def get_diamond_anchors(self) -> dict:
        """ひし形（decision）の4つの角（上・右・下・左）のシーン座標を返す"""
        pos = self.scenePos()
        dw = self.w / 2.0 + 10.0
        dh = self.h / 2.0 + 10.0
        return {
            "top": QPointF(pos.x(), pos.y() - dh),
            "right": QPointF(pos.x() + dw, pos.y()),
            "bottom": QPointF(pos.x(), pos.y() + dh),
            "left": QPointF(pos.x() - dw, pos.y()),
        }

    def _rebuild_polygon_cache(self):
        hw, hh = self.w / 2.0, self.h / 2.0
        if self.node_type == "decision":
            dw, dh = hw + 10.0, hh + 10.0
            self._local_polygon_cache = [
                QPointF(0, -dh),
                QPointF(dw, 0),
                QPointF(0, dh),
                QPointF(-dw, 0),
            ]
        elif self.node_type == "data":
            skew = min(hh, self.w * 0.4)
            self._local_polygon_cache = [
                QPointF(-hw + skew / 2.0, -hh),
                QPointF(hw + skew / 2.0, -hh),
                QPointF(hw - skew / 2.0, hh),
                QPointF(-hw - skew / 2.0, hh),
            ]
        elif self.node_type == "terminal":
            r = min(hw, hh)
            pts = []
            # 4つの角の円弧を軽量にサンプリング（高速なクリップ計算用）
            corners = [
                (hw - r, -hh + r, -math.pi / 2.0, 0.0),
                (hw - r, hh - r, 0.0, math.pi / 2.0),
                (-hw + r, hh - r, math.pi / 2.0, math.pi),
                (-hw + r, -hh + r, math.pi, 1.5 * math.pi),
            ]
            steps = 4
            for cx, cy, a0, a1 in corners:
                for i in range(steps + 1):
                    ang = a0 + (a1 - a0) * (i / steps)
                    pts.append(QPointF(cx + r * math.cos(ang), cy + r * math.sin(ang)))
            self._local_polygon_cache = pts
        else:
            self._local_polygon_cache = [
                QPointF(-hw, -hh),
                QPointF(hw, -hh),
                QPointF(hw, hh),
                QPointF(-hw, hh),
            ]

    def set_font_family(self, family: str):
        self.font_family = family
        f = self.text_item.font()
        f.setFamily(family)
        self.text_item.setFont(f)
        self._update_text_pos()

    def set_font_size(self, size: int):
        self.font_size = int(size)
        f = self.text_item.font()
        f.setPointSize(self.font_size)
        self.text_item.setFont(f)
        self._update_text_pos()

    def update_path(self):
        path = QPainterPath()
        hw, hh = self.w / 2.0, self.h / 2.0
        if self.node_type in ("process", "text"):
            path.addRoundedRect(QRectF(-hw, -hh, self.w, self.h), 4.0, 4.0) if self.node_type == "process" else path.addRect(QRectF(-hw, -hh, self.w, self.h))
        elif self.node_type == "decision":
            path.moveTo(0, -hh - 10)
            path.lineTo(hw + 10, 0)
            path.lineTo(0, hh + 10)
            path.lineTo(-hw - 10, 0)
            path.closeSubpath()
        elif self.node_type == "data":
            skew = min(hh, self.w * 0.4)
            path.moveTo(-hw + skew / 2.0, -hh)
            path.lineTo(hw + skew / 2.0, -hh)
            path.lineTo(hw - skew / 2.0, hh)
            path.lineTo(-hw - skew / 2.0, hh)
            path.closeSubpath()
        elif self.node_type == "terminal":
            r = min(hw, hh)
            path.addRoundedRect(QRectF(-hw, -hh, self.w, self.h), r, r)
        else:
            path.addRect(QRectF(-hw, -hh, self.w, self.h))

        self.setPath(path)
        self._rebuild_polygon_cache()
        self._update_handles_pos()
        self._update_text_pos()
        self.update_connected_edges()

    def _update_handles_pos(self):
        r = self.path().boundingRect()
        self.resize_handles["tl"].setPos(r.left(), r.top())
        self.resize_handles["tr"].setPos(r.right(), r.top())
        self.resize_handles["bl"].setPos(r.left(), r.bottom())
        self.resize_handles["br"].setPos(r.right(), r.bottom())

    def update_handles_visibility(self):
        if not hasattr(self, "resize_handles"):
            return
        show = self.isSelected() and not self._is_preview and self.parentItem() is None
        for h in self.resize_handles.values():
            h.setVisible(show)

    def set_size(self, w: float, h: float):
        w = max(MIN_NODE_W, float(w))
        h = max(MIN_NODE_H, float(h))
        if self.w != w or self.h != h:
            self.w, self.h = w, h
            self.update_path()

    def fit_size_to_text(self):
        """現在のテキスト量に合わせて図形サイズをグリッド単位で自動調整する"""
        tr = self.text_item.boundingRect()
        pad_x = 36 if self.node_type in ("decision", "data", "terminal") else 24
        pad_y = 28 if self.node_type == "decision" else 18
        if self.node_type == "text":
            pad_x, pad_y = 12, 8
        target_w = max(MIN_NODE_W, math.ceil((tr.width() + pad_x) / GRID_SIZE) * GRID_SIZE)
        target_h = max(MIN_NODE_H, math.ceil((tr.height() + pad_y) / GRID_SIZE) * GRID_SIZE)
        self.set_size(target_w, target_h)

    def _update_text_pos(self):
        self.text_item.setTextWidth(-1)
        ideal_w = self.text_item.document().idealWidth()
        if ideal_w > 0:
            self.text_item.setTextWidth(ideal_w)
        r = self.path().boundingRect()
        tr = self.text_item.boundingRect()
        self.text_item.setPos(r.center().x() - tr.width() / 2.0, r.center().y() - tr.height() / 2.0)

    def set_text(self, text: str):
        self.raw_text = text
        escaped = html.escape(text).replace("\n", "<br>")
        self.text_item.setHtml(f"<div align='center'>{escaped}</div>")
        self._update_text_pos()

    def set_bg_color(self, color: QColor):
        self.bg_color = QColor(color)
        self.setBrush(QBrush(self.bg_color))
        self.update()

    def set_text_color(self, color: QColor):
        self.text_color = QColor(color)
        self.text_item.setDefaultTextColor(self.text_color)
        self.update()

    def set_line_color(self, color: QColor):
        self.line_color = QColor(color)
        self.update_pen()

    def update_style(self):
        self.update_pen()
        self.text_item.setDefaultTextColor(self.text_color)

    def update_pen(self):
        if self.line_color:
            color = self.line_color
        else:
            color = QColor(NODE_DEFAULT_LINE_COLORS.get(self.node_type, LIGHT_BORDER_COLOR))
        self.default_pen = QPen(color, 1.8)
        self.default_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        self.update()

    def set_highlight(self, active: bool):
        if self._is_highlighted != active:
            self._is_highlighted = active
            self.update()

    def add_edge(self, edge):
        if edge not in self.edges:
            self.edges.append(edge)

    def update_connected_edges(self):
        for edge in list(self.edges):
            edge.update_position()

    def boundingRect(self):
        # 影と選択枠を含めて再描画アーティファクトを防止
        return super().boundingRect().adjusted(-5, -5, 7, 7)

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionChange and self.scene():
            if self._bypass_grid_snap or self.parentItem() is not None:
                return value
            snap = getattr(self.scene(), "snap_enabled", True)
            return QPointF(snap_to_grid(value.x(), snap), snap_to_grid(value.y(), snap))
        elif change in (
            QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged,
            QGraphicsItem.GraphicsItemChange.ItemScenePositionHasChanged,
        ):
            self.update_connected_edges()
        elif change == QGraphicsItem.GraphicsItemChange.ItemSelectedHasChanged:
            self.update_handles_visibility()
        elif change == QGraphicsItem.GraphicsItemChange.ItemSceneHasChanged:
            self.update_style()
        return super().itemChange(change, value)

    def paint(self, painter, option, widget=None):
        painter.save()
        # テキストノード以外かつプレビュー以外には軽量な立体影を描画
        if self.node_type != "text" and not self._is_preview:
            painter.save()
            painter.translate(2.0, 3.0)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(15, 23, 42, 22))
            painter.drawPath(self.path())
            painter.restore()

        if self._is_highlighted:
            painter.setPen(QPen(QColor(LIGHT_HIGHLIGHT_COLOR), 2.8, Qt.PenStyle.DashLine))
            painter.setBrush(self.brush())
            painter.drawPath(self.path())
        elif self.isSelected():
            if self.node_type == "text":
                painter.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 1.5, Qt.PenStyle.DashLine))
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawPath(self.path())
            else:
                painter.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 2.6))
                painter.setBrush(self.brush())
                painter.drawPath(self.path())
        else:
            if self.node_type != "text":
                painter.setPen(self.default_pen)
                painter.setBrush(self.brush())
                painter.drawPath(self.path())
        painter.restore()

    def edit_text(self):
        parent_win = self.scene().main_window if self.scene() and hasattr(self.scene(), "main_window") else None
        label = "表示する文字:" if self.node_type == "text" else "図形の文字:"
        dialog = TextEditDialog(parent_win, "文字の編集", label, self.raw_text)
        if dialog.exec():
            new_text = dialog.get_text()
            # テキスト図形が空文字になると画面上で選択不能になるため防止する
            if self.node_type == "text" and not new_text.strip():
                return
            if new_text != self.raw_text:
                self.set_text(new_text)
                if parent_win:
                    parent_win.push_undo_state("文字の変更")

    def mouseDoubleClickEvent(self, event):
        self.edit_text()
        event.accept()


class WaypointItem(QGraphicsEllipseItem):
    """エッジの折れ曲がり点（ウェイポイント）ハンドル"""

    def __init__(self, x, y, edge):
        super().__init__(-5.5, -5.5, 11, 11)
        self.edge = edge
        self.orig_x = x
        self.orig_y = y
        self._bypass_grid_snap = False
        self.setPos(x, y)
        self.setBrush(QBrush(QColor("#F97316")))
        self.setPen(QPen(Qt.GlobalColor.white, 1.8))
        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsMovable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
            | QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
        )
        self.setZValue(2)
        self.setCursor(Qt.CursorShape.SizeAllCursor)

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionChange and self.scene():
            if self._bypass_grid_snap:
                return value
            snap = getattr(self.scene(), "snap_enabled", True)
            return QPointF(snap_to_grid(value.x(), snap), snap_to_grid(value.y(), snap))
        elif change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            self.edge.update_position()
        return super().itemChange(change, value)

    def paint(self, painter, option, widget=None):
        painter.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 2.2) if self.isSelected() else self.pen())
        painter.setBrush(self.brush())
        painter.drawEllipse(self.rect())

    def mouseDoubleClickEvent(self, event):
        self.edge.remove_waypoint(self)
        event.accept()

    def mouseReleaseEvent(self, event):
        super().mouseReleaseEvent(event)
        self.ungrabMouse()
        self.edge.check_waypoint_straightness(self)


class EdgeTextItem(QGraphicsTextItem):
    """エッジ上の分岐条件等を表示するラベル（視認性向上の白背景付き）"""

    def __init__(self, text, edge):
        super().__init__(text)
        self.edge = edge
        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsMovable
            | QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
        )
        self.setParentItem(edge)
        self.setZValue(5)
        self.manual_offset = None
        self._is_dragging = False
        self._drag_orig_offset = None
        self.update_style()

    def update_style(self):
        self.setDefaultTextColor(QColor(LIGHT_TEXT_COLOR))

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._is_dragging = True
            self._drag_orig_offset = QPointF(self.manual_offset) if self.manual_offset is not None else None
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        was_dragging = self._is_dragging
        self._is_dragging = False
        super().mouseReleaseEvent(event)
        if was_dragging and self.manual_offset != self._drag_orig_offset:
            scene = self.scene()
            if scene and hasattr(scene, "main_window"):
                scene.main_window.push_undo_state("線の文字を移動")

    def mouseDoubleClickEvent(self, event):
        self.edge.edit_label()
        event.accept()

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionChange and self._is_dragging:
            base_pos = self.edge.get_auto_text_pos()
            if base_pos is not None:
                self.manual_offset = value - base_pos
        elif change == QGraphicsItem.GraphicsItemChange.ItemSceneHasChanged:
            self.update_style()
        return super().itemChange(change, value)

    def paint(self, painter, option, widget=None):
        option.state &= ~QStyle.StateFlag.State_Selected
        rect = self.boundingRect()
        if not rect.isEmpty():
            painter.save()
            painter.setBrush(QColor(255, 255, 255, 235))
            if self.isSelected():
                painter.setPen(QPen(QColor(LIGHT_ACCENT_COLOR), 1.2, Qt.PenStyle.DashLine))
            else:
                painter.setPen(QPen(QColor("#E2E8F0"), 1.0))
            painter.drawRoundedRect(rect.adjusted(-2, -1, 2, 1), 4, 4)
            painter.restore()
        super().paint(painter, option, widget)


def clip_line_to_node(p_start: QPointF, p_end: QPointF, node: NodeItem) -> QPointF:
    """線分 (p_start -> p_end) とノード外周の交点（p_startに最も近い交点）を高速に算出する"""
    if p_start == p_end:
        return p_start

    line = QLineF(p_start, p_end)
    local_pts = node.get_local_polygon_points()
    if not local_pts:
        return p_start

    pos = node.scenePos()
    px, py = pos.x(), pos.y()
    n = len(local_pts)
    best_p = p_start
    min_dist_sq = float("inf")
    found = False

    for i in range(n):
        la = local_pts[i]
        lb = local_pts[(i + 1) % n]
        p_a = QPointF(la.x() + px, la.y() + py)
        p_b = QPointF(lb.x() + px, lb.y() + py)
        intersect_type, ip = line.intersects(QLineF(p_a, p_b))
        if intersect_type == QLineF.IntersectionType.BoundedIntersection:
            dx = ip.x() - p_start.x()
            dy = ip.y() - p_start.y()
            d_sq = dx * dx + dy * dy
            if d_sq < min_dist_sq:
                min_dist_sq = d_sq
                best_p = ip
                found = True

    return best_p if found else p_end


_DECISION_SIDES = ("top", "right", "bottom", "left")
_DECISION_SIDE_ANGLES = {
    "top": -math.pi / 2.0,
    "right": 0.0,
    "bottom": math.pi / 2.0,
    "left": math.pi,
}


def _angle_diff(a: float, b: float) -> float:
    """2つの角度（ラジアン）の最小絶対差 [0, pi] を返す"""
    diff = abs(a - b) % (2.0 * math.pi)
    return 2.0 * math.pi - diff if diff > math.pi else diff


def _get_decision_side_order(dx: float, dy: float):
    """方向ベクトル (dx, dy) に対するひし形の4つの角の優先順位リストを返す"""
    if abs(dx) < 1e-4 and abs(dy) < 1e-4:
        return ["bottom", "right", "left", "top"]
    ang = math.atan2(dy, dx)
    return sorted(_DECISION_SIDES, key=lambda s: _angle_diff(ang, _DECISION_SIDE_ANGLES[s]))


def _assign_decision_outgoing_sides(decision_node: NodeItem, current_edge=None) -> dict:
    """
    ひし形ノードから出るすべての接続線に対し、一般的なフローチャートのルールに沿って
    重複しにくいように4つの角（top / right / bottom / left）を割り当てる。
    """
    pos = decision_node.scenePos()
    dw = decision_node.w / 2.0 + 10.0

    outgoing = [
        e for e in decision_node.edges
        if isinstance(e, EdgeItem) and e.source_node is decision_node and e.target_node is not None
    ]
    if current_edge is not None and current_edge not in outgoing and current_edge.source_node is decision_node:
        outgoing.append(current_edge)

    if not outgoing:
        return {}

    # 各エッジの方向ベクトルと希望順位を計算
    info = {}
    for e in outgoing:
        target_pt = e.waypoints[0].scenePos() if e.waypoints else e.target_node.scenePos()
        dx = target_pt.x() - pos.x()
        dy = target_pt.y() - pos.y()
        ang = math.atan2(dy, dx) if (abs(dx) >= 1e-4 or abs(dy) >= 1e-4) else math.pi / 2.0
        order = _get_decision_side_order(dx, dy)
        info[e] = (dx, dy, ang, order)

    # 1本のみの場合は最も近い角をそのまま使用
    if len(outgoing) == 1:
        e = outgoing[0]
        return {e: info[e][3][0]}

    # 複数エッジで同じ垂直角（bottom / top）が競合し、
    # 左右に分かれており十分横方向にも離れている場合は左右対称に left / right を優先する
    preferred_override = {}
    horiz_threshold = max(40.0, dw * 0.5)
    for v_side in ("bottom", "top"):
        contenders = [e for e in outgoing if info[e][3][0] == v_side]
        if len(contenders) >= 2:
            centered = [e for e in contenders if abs(info[e][0]) < horiz_threshold]
            lefts = [e for e in contenders if info[e][0] <= -horiz_threshold]
            rights = [e for e in contenders if info[e][0] >= horiz_threshold]
            if not centered and lefts and rights:
                # 最も左のものを left、最も右のものを right に寄せる
                for e in lefts:
                    preferred_override[e] = ["left", v_side, "right", "top" if v_side == "bottom" else "bottom"]
                for e in rights:
                    preferred_override[e] = ["right", v_side, "left", "top" if v_side == "bottom" else "bottom"]

    # 第1希望の角との角度差が小さいエッジから確定して衝突を回避
    def sort_key(e):
        dx, dy, ang, order = info[e]
        first = preferred_override[e][0] if e in preferred_override else order[0]
        return (_angle_diff(ang, _DECISION_SIDE_ANGLES[first]), id(e))

    ordered_edges = sorted(outgoing, key=sort_key)
    used_sides = set()
    assigned = {}

    for e in ordered_edges:
        _, _, _, order = info[e]
        candidates = preferred_override.get(e, order)
        chosen = None
        for s in candidates:
            if s not in used_sides:
                chosen = s
                break
        if chosen is None:
            chosen = candidates[0]
        assigned[e] = chosen
        used_sides.add(chosen)

    return assigned


class EdgeItem(QGraphicsPathItem):
    """ノード間を接続するエッジ（直線／直角配線、各種矢印、ウェイポイント、ラベル対応）"""

    def __init__(
        self,
        source_node,
        target_node,
        label="",
        width=2,
        style="solid",
        routing="orthogonal",
        arrow="end",
        line_color=None,
        font_size=9,
    ):
        super().__init__()
        self.source_node = source_node
        self.target_node = target_node
        self.raw_text = label
        self.waypoints = []
        self._drag_start_pos = None
        self._potential_waypoint_index = -1

        self.line_width = int(width)
        self.line_style = style
        self.routing = routing
        self.arrow = arrow
        self.line_color = QColor(line_color) if line_color else None
        self.font_family = "ＭＳ ゴシック"
        self.font_size = int(font_size)
        self.update_pen()

        self.setZValue(-1)
        self.setFlags(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable)
        self.text_item = EdgeTextItem("", self)
        self._apply_text_font()
        self._set_label_html(label)
        self.update_position()

    def _apply_text_font(self):
        f = self.text_item.font()
        f.setFamily(self.font_family)
        f.setPointSize(self.font_size)
        self.text_item.setFont(f)

    def set_font_family(self, family: str):
        self.font_family = family
        self._apply_text_font()
        self._set_label_html(self.raw_text)
        self.update_position()

    def set_font_size(self, size: int):
        self.font_size = int(size)
        self._apply_text_font()
        self._set_label_html(self.raw_text)
        self.update_position()

    def set_line_color(self, color: QColor):
        self.line_color = QColor(color)
        self.update_pen()

    def update_pen(self):
        style_map = {
            "solid": Qt.PenStyle.SolidLine,
            "dash": Qt.PenStyle.DashLine,
            "dot": Qt.PenStyle.DotLine,
        }
        ps = style_map.get(self.line_style, Qt.PenStyle.SolidLine)
        color = self.line_color if self.line_color else QColor(LIGHT_BORDER_COLOR)
        self.default_pen = QPen(color, self.line_width, ps)
        self.default_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        self.default_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        self.setPen(self.default_pen)
        self.update()

    def boundingRect(self):
        return super().boundingRect().adjusted(-18, -18, 18, 18)

    def shape(self):
        stroker = QPainterPathStroker()
        stroker.setWidth(max(16, self.line_width + 12))
        return stroker.createStroke(self.path())

    def _set_label_html(self, text: str):
        self.raw_text = text
        if text:
            escaped = html.escape(text).replace("\n", "<br>")
            self.text_item.setHtml(
                f"<div style='font-weight: bold; text-align: center;'>{escaped}</div>"
            )
            self.text_item.show()
        else:
            self.text_item.setHtml("")
            self.text_item.hide()

    def set_text(self, text: str):
        self._set_label_html(text)
        self.update_position()

    def edit_label(self):
        parent_win = self.scene().main_window if self.scene() and hasattr(self.scene(), "main_window") else None
        dialog = TextEditDialog(parent_win, "線の文字を編集", "線に表示する文字（はい・いいえ等）:", self.raw_text)
        if dialog.exec():
            new_text = dialog.get_text()
            if new_text != self.raw_text:
                self.set_text(new_text)
                if parent_win:
                    parent_win.push_undo_state("線の文字を変更")

    def reverse_direction(self):
        self.source_node, self.target_node = self.target_node, self.source_node
        self.waypoints.reverse()
        self.source_node.update_connected_edges()
        self.target_node.update_connected_edges()

    def clear_waypoints(self):
        if not self.waypoints:
            return
        scene = self.scene()
        for wp in list(self.waypoints):
            if scene and wp.scene() == scene:
                scene.removeItem(wp)
            if scene and hasattr(scene, "items_ref"):
                scene.items_ref.discard(wp)
        self.waypoints.clear()
        self.update_position()

    def _resolve_decision_source_side(self):
        if not self.source_node or self.source_node.node_type != "decision":
            return None
        assigned = _assign_decision_outgoing_sides(self.source_node, current_edge=self)
        return assigned.get(self)

    def _resolve_decision_target_side(self):
        if not self.target_node or self.target_node.node_type != "decision":
            return None
        prev_pt = self.waypoints[-1].scenePos() if self.waypoints else self.source_node.scenePos()
        pos = self.target_node.scenePos()
        dx = prev_pt.x() - pos.x()
        dy = prev_pt.y() - pos.y()
        return _get_decision_side_order(dx, dy)[0]

    def _get_edge_endpoints(self):
        """始点・終点の座標と、ひし形ノードの角に固定されているかどうかを返す"""
        src_side = self._resolve_decision_source_side()
        tgt_side = self._resolve_decision_target_side()
        p_start = (
            self.source_node.get_diamond_anchors()[src_side]
            if src_side is not None
            else self.source_node.scenePos()
        )
        p_end = (
            self.target_node.get_diamond_anchors()[tgt_side]
            if tgt_side is not None
            else self.target_node.scenePos()
        )
        return p_start, p_end, src_side, tgt_side

    def get_polyline_points(self, clipped: bool = False):
        """
        画面描画・DXF出力・Jw_cadコピーで共通利用するエッジのポリライン頂点列を返す。
        直線配線・直角配線・ウェイポイント・ひし形の角接続を一貫処理する。
        """
        if not self.source_node or not self.target_node:
            return []

        p_start, p_end, src_side, tgt_side = self._get_edge_endpoints()
        raw_pts = (
            [p_start]
            + [wp.scenePos() for wp in self.waypoints]
            + [p_end]
        )

        expanded = [raw_pts[0]]
        min_v_clearance = (self.source_node.h + self.target_node.h) / 2.0 + 16.0
        for i in range(1, len(raw_pts)):
            p1 = raw_pts[i - 1]
            p2 = raw_pts[i]
            if self.routing == "orthogonal":
                dx = abs(p2.x() - p1.x())
                dy = abs(p2.y() - p1.y())
                if dx > 1e-3 and dy > 1e-3:
                    is_first_seg = (i == 1)
                    is_last_seg = (i == len(raw_pts) - 1)
                    # ひし形の左右の角から出発する場合は水平方向に出してから折る
                    if is_first_seg and src_side in ("left", "right"):
                        moving_outward = (
                            (src_side == "right" and p2.x() > p1.x() + 1.0)
                            or (src_side == "left" and p2.x() < p1.x() - 1.0)
                        )
                        if moving_outward:
                            if is_last_seg and (
                                (dy < min_v_clearance and dx > dy)
                                or tgt_side in ("left", "right")
                            ):
                                mid_x = (p1.x() + p2.x()) / 2.0
                                expanded.append(QPointF(mid_x, p1.y()))
                                expanded.append(QPointF(mid_x, p2.y()))
                            else:
                                # L字型: 左右の角から水平に進み、終点の上（または下）へ垂直に折れる
                                expanded.append(QPointF(p2.x(), p1.y()))
                        else:
                            # 角の外側へ少し逃がしてから迂回する
                            stub = 24.0 if src_side == "right" else -24.0
                            out_x = p1.x() + stub
                            mid_y = (p1.y() + p2.y()) / 2.0
                            expanded.append(QPointF(out_x, p1.y()))
                            expanded.append(QPointF(out_x, mid_y))
                            expanded.append(QPointF(p2.x(), mid_y))
                    # ひし形の上下の角から出発する場合は垂直方向に出してから折る
                    elif is_first_seg and src_side in ("top", "bottom"):
                        mid_y = (p1.y() + p2.y()) / 2.0
                        expanded.append(QPointF(p1.x(), mid_y))
                        expanded.append(QPointF(p2.x(), mid_y))
                    # ひし形の左右の角へ到着する場合
                    elif is_last_seg and tgt_side in ("left", "right"):
                        expanded.append(QPointF(p1.x(), p2.y()))
                    else:
                        # 縦方向に十分な間隔がない横配置時は「横→縦→横」に折り曲げて矢印の埋没を防ぐ
                        use_horizontal_first = (
                            len(raw_pts) == 2 and dy < min_v_clearance and dx > dy
                        )
                        if use_horizontal_first:
                            mid_x = (p1.x() + p2.x()) / 2.0
                            expanded.append(QPointF(mid_x, p1.y()))
                            expanded.append(QPointF(mid_x, p2.y()))
                        else:
                            mid_y = (p1.y() + p2.y()) / 2.0
                            expanded.append(QPointF(p1.x(), mid_y))
                            expanded.append(QPointF(p2.x(), mid_y))
            expanded.append(p2)

        # 連続する重複頂点を除去（矢印角度計算の0除算防止）
        dedup = [expanded[0]]
        for pt in expanded[1:]:
            if (pt - dedup[-1]).manhattanLength() > 1e-3:
                dedup.append(pt)

        if len(dedup) < 2:
            return dedup

        if clipped:
            clipped_pts = list(dedup)
            if src_side is None:
                clipped_pts[0] = clip_line_to_node(clipped_pts[1], clipped_pts[0], self.source_node)
            if tgt_side is None:
                clipped_pts[-1] = clip_line_to_node(clipped_pts[-2], clipped_pts[-1], self.target_node)
            return clipped_pts

        return dedup

    def get_auto_text_pos(self):
        if not self.source_node or not self.target_node:
            return None
        path = self.path()
        if path.isEmpty():
            return QPointF(0, 0)
        c = path.pointAtPercent(0.5)
        r = self.text_item.boundingRect()
        return QPointF(c.x() - r.width() / 2.0, c.y() - r.height() / 2.0 - 14)

    def update_position(self):
        if not self.source_node or not self.target_node:
            return
        self.prepareGeometryChange()

        pts = self.get_polyline_points(clipped=True)
        path = QPainterPath()
        if len(pts) >= 2:
            path.moveTo(pts[0])
            for pt in pts[1:]:
                path.lineTo(pt)

            self.start_arrow_p1 = pts[1]
            self.start_arrow_p2 = pts[0]
            self.arrow_p1 = pts[-2]
            self.arrow_p2 = pts[-1]
        else:
            self.start_arrow_p1 = self.source_node.scenePos()
            self.start_arrow_p2 = self.source_node.scenePos()
            self.arrow_p1 = self.target_node.scenePos()
            self.arrow_p2 = self.target_node.scenePos()

        self.setPath(path)

        if self.raw_text:
            base = self.get_auto_text_pos()
            if base is not None:
                pos = base + self.text_item.manual_offset if self.text_item.manual_offset else base
                self.text_item.setPos(pos)

    def _draw_arrowhead(self, painter, p_from: QPointF, p_tip: QPointF, color: QColor):
        dx = p_tip.x() - p_from.x()
        dy = p_tip.y() - p_from.y()
        if abs(dx) < 1e-4 and abs(dy) < 1e-4:
            return
        angle = math.atan2(dy, dx)
        arrow_size = 11.0 + self.line_width * 1.4
        ap1 = p_tip - QPointF(math.cos(angle + math.pi / 6.5) * arrow_size, math.sin(angle + math.pi / 6.5) * arrow_size)
        ap2 = p_tip - QPointF(math.cos(angle - math.pi / 6.5) * arrow_size, math.sin(angle - math.pi / 6.5) * arrow_size)
        painter.setBrush(QBrush(color))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(QPolygonF([p_tip, ap1, ap2]))

    def paint(self, painter, option, widget=None):
        painter.save()
        active_color = QColor(LIGHT_ACCENT_COLOR) if self.isSelected() else self.default_pen.color()
        if self.isSelected():
            pen = QPen(active_color, max(3, self.line_width + 1), self.default_pen.style())
            pen.setCapStyle(Qt.PenCapStyle.RoundCap)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            painter.setPen(pen)
        else:
            painter.setPen(self.default_pen)

        painter.drawPath(self.path())

        if self.arrow in ("end", "both") and hasattr(self, "arrow_p1") and hasattr(self, "arrow_p2"):
            self._draw_arrowhead(painter, self.arrow_p1, self.arrow_p2, active_color)

        if self.arrow in ("start", "both") and hasattr(self, "start_arrow_p1") and hasattr(self, "start_arrow_p2"):
            self._draw_arrowhead(painter, self.start_arrow_p1, self.start_arrow_p2, active_color)

        # 直線配線かつ選択時のみ中点ハンドルを表示（ドラッグでウェイポイント追加）
        if self.isSelected() and self.routing != "orthogonal":
            painter.setPen(QPen(Qt.GlobalColor.white, 1.5))
            painter.setBrush(QBrush(QColor(LIGHT_ACCENT_COLOR)))
            p_start, p_end, _, _ = self._get_edge_endpoints()
            pts = (
                [p_start]
                + [wp.scenePos() for wp in self.waypoints]
                + [p_end]
            )
            for i in range(len(pts) - 1):
                mid = QPointF((pts[i].x() + pts[i + 1].x()) / 2.0, (pts[i].y() + pts[i + 1].y()) / 2.0)
                painter.drawEllipse(mid, 4.5, 4.5)
        painter.restore()

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemSceneHasChanged:
            self.update_pen()
        return super().itemChange(change, value)

    def mouseDoubleClickEvent(self, event):
        self.edit_label()
        event.accept()

    def mousePressEvent(self, event):
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            super().mousePressEvent(event)
            return
        if event.button() == Qt.MouseButton.LeftButton and self.routing != "orthogonal":
            pos = event.scenePos()
            p_start, p_end, _, _ = self._get_edge_endpoints()
            pts = (
                [p_start]
                + [wp.scenePos() for wp in self.waypoints]
                + [p_end]
            )
            for i in range(len(pts) - 1):
                mx = (pts[i].x() + pts[i + 1].x()) / 2.0
                my = (pts[i].y() + pts[i + 1].y()) / 2.0
                if math.hypot(pos.x() - mx, pos.y() - my) < 26:
                    self._drag_start_pos = pos
                    self._potential_waypoint_index = i
                    event.accept()
                    return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._drag_start_pos and (event.scenePos() - self._drag_start_pos).manhattanLength() > 5:
            pos = event.scenePos()
            snap = getattr(self.scene(), "snap_enabled", True)
            sx, sy = snap_to_grid(pos.x(), snap), snap_to_grid(pos.y(), snap)
            wp = WaypointItem(sx, sy, self)
            self.waypoints.insert(self._potential_waypoint_index, wp)
            self.scene().items_ref.add(wp)
            self.scene().addItem(wp)
            self.update_position()
            self._drag_start_pos = None
            self._potential_waypoint_index = -1
            wp.grabMouse()
            wp.setPos(sx, sy)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self._drag_start_pos = None
        self._potential_waypoint_index = -1
        super().mouseReleaseEvent(event)

    def remove_waypoint(self, wp):
        if wp in self.waypoints:
            self.waypoints.remove(wp)
            scene = self.scene()
            if scene and wp.scene() == scene:
                scene.removeItem(wp)
            if scene and hasattr(scene, "items_ref"):
                scene.items_ref.discard(wp)
            self.update_position()
            if scene and hasattr(scene, "main_window"):
                scene.main_window.push_undo_state("曲がり点を削除")

    def check_waypoint_straightness(self, wp):
        if wp not in self.waypoints or self.routing == "orthogonal":
            return
        idx = self.waypoints.index(wp)
        p1 = self.source_node.scenePos() if idx == 0 else self.waypoints[idx - 1].scenePos()
        p2 = self.target_node.scenePos() if idx == len(self.waypoints) - 1 else self.waypoints[idx + 1].scenePos()
        line = QLineF(p1, p2)
        length = line.length()
        if length == 0:
            self.remove_waypoint(wp)
            return
        dist = abs(
            (p2.x() - p1.x()) * (p1.y() - wp.scenePos().y())
            - (p1.x() - wp.scenePos().x()) * (p2.y() - p1.y())
        ) / length
        dot = (
            (wp.scenePos().x() - p1.x()) * (p2.x() - p1.x())
            + (wp.scenePos().y() - p1.y()) * (p2.y() - p1.y())
        )
        if dist < 15.0 and 0 <= dot <= length ** 2:
            self.remove_waypoint(wp)
            return
        if self.scene() and hasattr(self.scene(), "main_window"):
            self.scene().main_window.push_undo_state("線の変形")


class FlowchartScene(QGraphicsScene):
    """フローチャート描画シーン（高速グリッド・プレビュー・安全ライフサイクル・右クリックメニュー対応）"""

    def __init__(self, main_window):
        super().__init__(main_window)
        self.main_window = main_window
        self.source_node = None
        self.hovered_target_node = None
        self.items_ref = set()
        self.preview_node = None
        self.preview_items = []
        self.preview_edge_line = None
        self.draw_grid = True
        self.snap_enabled = True
        self._drag_snapshot = None
        self._pending_single_select = None

        self.setBackgroundBrush(QBrush(QColor(LIGHT_CANVAS_BG)))

    def clear_previews(self):
        """すべてのプレビュー用一時アイテムを安全に破棄する"""
        if self.preview_node is not None:
            try:
                if self.preview_node.scene() == self:
                    self.removeItem(self.preview_node)
            except RuntimeError:
                pass
            self.preview_node = None

        if self.preview_items:
            for pi in self.preview_items:
                try:
                    if pi.scene() == self:
                        self.removeItem(pi)
                except RuntimeError:
                    pass
            self.preview_items = []

        if self.preview_edge_line is not None:
            try:
                if self.preview_edge_line.scene() == self:
                    self.removeItem(self.preview_edge_line)
            except RuntimeError:
                pass
            self.preview_edge_line = None

        if self.hovered_target_node is not None:
            try:
                self.hovered_target_node.set_highlight(False)
            except RuntimeError:
                pass
            self.hovered_target_node = None

    def clear_scene_items(self):
        """シーン全体のクリア前に参照を安全に初期化し、C++破棄済み例外を防ぐ"""
        self.clear_previews()
        self.source_node = None
        self.hovered_target_node = None
        self.items_ref.clear()
        self.clear()

    def is_transient_item(self, item) -> bool:
        if item is None:
            return False
        if isinstance(item, (WaypointItem, ResizeHandleItem)):
            return True
        if item is self.preview_node or item is self.preview_edge_line:
            return True
        if item in self.preview_items:
            return True
        return False

    def hide_transient_items(self):
        """エクスポート・印刷前に装飾・プレビューアイテムを一時的に非表示にする"""
        hidden = []
        for item in self.items():
            try:
                if item.isVisible() and self.is_transient_item(item):
                    item.hide()
                    hidden.append(item)
            except RuntimeError:
                pass
        return hidden

    def get_content_bounding_rect(self) -> QRectF:
        """プレビューやウェイポイントを除外した純粋な図面コンテンツの外接矩形を返す"""
        rect = QRectF()
        for item in self.items():
            try:
                if not item.isVisible() or self.is_transient_item(item):
                    continue
                if isinstance(item, (NodeItem, EdgeItem)):
                    rect = rect.united(item.sceneBoundingRect())
                elif isinstance(item, EdgeTextItem) and item.edge.raw_text:
                    rect = rect.united(item.sceneBoundingRect())
            except RuntimeError:
                pass
        return rect

    def ensure_scene_rect_covers(self, pos: QPointF, margin: float = 600.0):
        sr = self.sceneRect()
        expanded = QRectF(sr)
        if pos.x() - margin < sr.left():
            expanded.setLeft(pos.x() - margin)
        if pos.x() + margin > sr.right():
            expanded.setRight(pos.x() + margin)
        if pos.y() - margin < sr.top():
            expanded.setTop(pos.y() - margin)
        if pos.y() + margin > sr.bottom():
            expanded.setBottom(pos.y() + margin)
        if expanded != sr:
            self.setSceneRect(expanded)

    def hide_preview_node(self):
        try:
            if self.preview_node:
                self.preview_node.hide()
            for pi in self.preview_items:
                pi.hide()
            if self.preview_edge_line:
                self.preview_edge_line.hide()
        except RuntimeError:
            self.clear_previews()

    def _top_item_at(self, pos: QPointF, include_handles: bool = False):
        """プレビュー要素を除外して指定座標の最前面アイテムを返す"""
        for item in self.items(pos):
            if item is self.preview_node or item is self.preview_edge_line or item in self.preview_items:
                continue
            if getattr(item, "_is_preview", False):
                continue
            if not include_handles and isinstance(item, (WaypointItem, ResizeHandleItem)):
                continue
            return item
        return None

    def _node_at(self, pos: QPointF):
        """プレビュー要素や装飾ハンドルを除外し、指定座標にある最前面の実体 NodeItem を返す"""
        for item in self.items(pos):
            if self.is_transient_item(item):
                continue
            curr = item
            while curr and not isinstance(curr, NodeItem):
                curr = curr.parentItem()
            if isinstance(curr, NodeItem) and not curr._is_preview:
                return curr
        return None

    def _update_connect_preview(self, pos: QPointF):
        if not self.source_node:
            if self.preview_edge_line:
                self.preview_edge_line.hide()
            return

        if self.preview_edge_line is None:
            self.preview_edge_line = QGraphicsLineItem()
            pen = QPen(QColor(LIGHT_HIGHLIGHT_COLOR), 2.2, Qt.PenStyle.DashLine)
            self.preview_edge_line.setPen(pen)
            self.preview_edge_line.setZValue(999)
            self.preview_edge_line.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
            self.addItem(self.preview_edge_line)

        start = self.source_node.scenePos()
        self.preview_edge_line.setLine(QLineF(start, pos))
        self.preview_edge_line.show()

        # プレビュー線を除外してカーソル下の接続先候補ノードをハイライト
        hovered = self._node_at(pos)
        if hovered is self.source_node:
            hovered = None

        if self.hovered_target_node is not hovered:
            if self.hovered_target_node is not None and self.hovered_target_node is not self.source_node:
                self.hovered_target_node.set_highlight(False)
            self.hovered_target_node = hovered
            if self.hovered_target_node is not None:
                self.hovered_target_node.set_highlight(True)

    def update_preview_node(self, pos=None, tool=None):
        if tool is None:
            tool = self.main_window.current_tool

        if tool not in ("process", "decision", "data", "terminal", "text"):
            if self.preview_node is not None:
                try:
                    if self.preview_node.scene() == self:
                        self.removeItem(self.preview_node)
                except RuntimeError:
                    pass
                self.preview_node = None

        if tool != "paste":
            if self.preview_items:
                for pi in self.preview_items:
                    try:
                        if pi.scene() == self:
                            self.removeItem(pi)
                    except RuntimeError:
                        pass
                self.preview_items = []

        if tool != "connect":
            if self.preview_edge_line is not None:
                try:
                    if self.preview_edge_line.scene() == self:
                        self.removeItem(self.preview_edge_line)
                except RuntimeError:
                    pass
                self.preview_edge_line = None
            if self.hovered_target_node is not None:
                try:
                    self.hovered_target_node.set_highlight(False)
                except RuntimeError:
                    pass
                self.hovered_target_node = None

        if tool in ("process", "decision", "data", "terminal", "text"):
            default_w, default_h = self.main_window.get_default_node_size()
            try:
                if self.preview_node and self.preview_node.node_type != tool:
                    self.removeItem(self.preview_node)
                    self.preview_node = None
            except RuntimeError:
                self.preview_node = None

            if not self.preview_node:
                label = NODE_DEFAULT_TEXTS.get(tool, "処理")
                self.preview_node = NodeItem(0, 0, text=label, node_type=tool, w=default_w, h=default_h)
                self.preview_node._is_preview = True
                self.preview_node.setOpacity(0.55)
                self.preview_node.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                self.preview_node.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
                self.preview_node.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, False)
                self.preview_node.setZValue(1000)
                self.addItem(self.preview_node)
            else:
                if self.preview_node.w != default_w or self.preview_node.h != default_h:
                    self.preview_node.set_size(default_w, default_h)

            try:
                self.preview_node.show()
                if pos is not None:
                    sx = snap_to_grid(pos.x(), self.snap_enabled)
                    sy = snap_to_grid(pos.y(), self.snap_enabled)
                    self.preview_node.setPos(sx, sy)
            except RuntimeError:
                self.preview_node = None

        elif tool == "paste" and self.main_window.clipboard_data:
            try:
                if not self.preview_items:
                    id_map = {}
                    for n in self.main_window.clipboard_data.get("nodes", []):
                        node = NodeItem(
                            n["x"],
                            n["y"],
                            n["text"],
                            n["type"],
                            str(uuid.uuid4()),
                            n.get("bg_color"),
                            n.get("text_color"),
                            w=n.get("w", 100),
                            h=n.get("h", 50),
                            line_color=n.get("line_color"),
                            font_size=n.get("font_size", 9),
                        )
                        if n.get("font"):
                            node.set_font_family(n["font"])
                        node._is_preview = True
                        node.setOpacity(0.55)
                        node.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                        node.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
                        node.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, False)
                        node.setZValue(1000)
                        self.addItem(node)
                        self.preview_items.append(node)
                        id_map[n["id"]] = node

                    for e in self.main_window.clipboard_data.get("edges", []):
                        src, tgt = id_map.get(e["source"]), id_map.get(e["target"])
                        if src and tgt:
                            edge = EdgeItem(
                                src,
                                tgt,
                                e.get("label", ""),
                                e.get("width", 2),
                                e.get("style", "solid"),
                                e.get("routing", "straight"),
                                e.get("arrow", "end"),
                                line_color=e.get("line_color"),
                                font_size=e.get("font_size", 9),
                            )
                            if e.get("font"):
                                edge.set_font_family(e["font"])
                            edge.setOpacity(0.55)
                            edge.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                            edge.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
                            edge.setZValue(1000)
                            if e.get("text_offset"):
                                edge.text_item.manual_offset = QPointF(
                                    e["text_offset"]["x"], e["text_offset"]["y"]
                                )
                            for w in e.get("waypoints", []):
                                wp = WaypointItem(w["x"], w["y"], edge)
                                wp.setOpacity(0.55)
                                wp.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                                wp.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
                                wp.setZValue(1000)
                                edge.waypoints.append(wp)
                                self.addItem(wp)
                                self.preview_items.append(wp)
                            src.add_edge(edge)
                            tgt.add_edge(edge)
                            self.addItem(edge)
                            self.preview_items.append(edge)
                            edge.update_position()

                if pos is not None and self.main_window.clipboard_base_pos:
                    sx = snap_to_grid(pos.x(), self.snap_enabled)
                    sy = snap_to_grid(pos.y(), self.snap_enabled)
                    dx = sx - self.main_window.clipboard_base_pos.x()
                    dy = sy - self.main_window.clipboard_base_pos.y()

                    for item in self.preview_items:
                        item.show()
                        if isinstance(item, (NodeItem, WaypointItem)):
                            item.setPos(item.orig_x + dx, item.orig_y + dy)

                    for item in self.preview_items:
                        if isinstance(item, EdgeItem):
                            item.update_position()
            except RuntimeError:
                self.preview_items = []

    def drawBackground(self, painter, rect):
        super().drawBackground(painter, rect)
        if not self.draw_grid:
            return

        # ズーム倍率に応じてグリッド密度を動的制御（高速化＋視認性向上）
        scale = painter.transform().m11()
        if scale < 0.25:
            return

        major_step = GRID_SIZE * 5
        left = int(math.floor(rect.left() / GRID_SIZE) * GRID_SIZE)
        top = int(math.floor(rect.top() / GRID_SIZE) * GRID_SIZE)
        right = int(math.ceil(rect.right()))
        bottom = int(math.ceil(rect.bottom()))

        minor_lines = []
        major_lines = []
        draw_minor = scale >= 0.55

        for x in range(left, right + 1, GRID_SIZE):
            if x % major_step == 0:
                major_lines.append(QLineF(x, rect.top(), x, rect.bottom()))
            elif draw_minor:
                minor_lines.append(QLineF(x, rect.top(), x, rect.bottom()))

        for y in range(top, bottom + 1, GRID_SIZE):
            if y % major_step == 0:
                major_lines.append(QLineF(rect.left(), y, rect.right(), y))
            elif draw_minor:
                minor_lines.append(QLineF(rect.left(), y, rect.right(), y))

        if minor_lines:
            painter.setPen(QPen(QColor(LIGHT_GRID_MINOR), 0))
            painter.drawLines(minor_lines)
        if major_lines:
            painter.setPen(QPen(QColor(LIGHT_GRID_MAJOR), 0))
            painter.drawLines(major_lines)

    def _capture_positions_snapshot(self):
        snap = {}
        for item in self.selectedItems():
            if isinstance(item, (NodeItem, WaypointItem, NodeGroupItem)):
                snap[id(item)] = (item.pos().x(), item.pos().y())
        return snap

    def mouseDoubleClickEvent(self, event):
        # 選択モード以外の連続クリック（連続配置・連続接続）で編集画面が誤作動しないようにする
        if self.main_window.current_tool != "select":
            self.mousePressEvent(event)
            return
        super().mouseDoubleClickEvent(event)

    def mousePressEvent(self, event):
        tool = self.main_window.current_tool
        self._drag_snapshot = None
        self._pending_single_select = None

        # 右クリックはプレビュー要素を除外して選択補助を行い、コンテキストメニューへ渡す
        if event.button() == Qt.MouseButton.RightButton:
            item = self._top_item_at(event.scenePos(), include_handles=False)
            if item:
                base_item = item
                if not isinstance(item, EdgeTextItem):
                    while base_item.parentItem():
                        base_item = base_item.parentItem()
                if not base_item.isSelected():
                    self.clearSelection()
                    base_item.setSelected(True)
            super().mousePressEvent(event)
            return

        if tool == "select" and event.button() == Qt.MouseButton.LeftButton:
            mods = event.modifiers()
            item = self._top_item_at(event.scenePos(), include_handles=True)

            # リサイズハンドル・ウェイポイント・エッジラベルは独自のマウス処理を優先
            if isinstance(item, (ResizeHandleItem, WaypointItem, EdgeTextItem)):
                super().mousePressEvent(event)
                self._drag_snapshot = self._capture_positions_snapshot()
                return

            if not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)):
                if item:
                    base_item = item
                    while base_item.parentItem():
                        base_item = base_item.parentItem()
                    # 既に選択中のアイテムをクリックした場合は複数選択を維持して一括ドラッグ可能にする
                    if not base_item.isSelected():
                        self.clearSelection()
                        base_item.setSelected(True)
                    elif len(self.selectedItems()) > 1:
                        # ドラッグせずに離した場合は単一選択へ切り替える
                        self._pending_single_select = base_item
                else:
                    self.clearSelection()

            super().mousePressEvent(event)
            self._drag_snapshot = self._capture_positions_snapshot()
            return

        if tool in ("process", "decision", "data", "terminal", "text") and event.button() == Qt.MouseButton.LeftButton:
            sx = snap_to_grid(event.scenePos().x(), self.snap_enabled)
            sy = snap_to_grid(event.scenePos().y(), self.snap_enabled)
            self.clearSelection()

            initial_text = NODE_DEFAULT_TEXTS.get(tool, "処理")
            if tool == "text":
                dialog = TextEditDialog(self.main_window, "文字の入力", "表示する文字:", "")
                if dialog.exec():
                    initial_text = dialog.get_text()
                    if not initial_text.strip():
                        return
                else:
                    return

            font_size = int(self.main_window.cb_font_size.currentText()) if hasattr(self.main_window, "cb_font_size") else 9
            default_w, default_h = self.main_window.get_default_node_size()
            node = NodeItem(
                sx,
                sy,
                text=initial_text,
                node_type=tool,
                w=default_w,
                h=default_h,
                font_size=font_size,
            )
            if hasattr(self.main_window, "get_current_font_family"):
                node.set_font_family(self.main_window.get_current_font_family())
            if tool == "text":
                node.fit_size_to_text()

            self.items_ref.add(node)
            self.addItem(node)
            self.ensure_scene_rect_covers(QPointF(sx, sy))
            ja_type = NODE_TYPE_NAMES_JA.get(tool, tool)
            self.main_window.push_undo_state(f"図形を追加（{ja_type}）")
            return

        if tool == "connect" and event.button() == Qt.MouseButton.LeftButton:
            item = self._node_at(event.scenePos())
            if item is not None:
                if self.source_node is None:
                    self.source_node = item
                    self.source_node.set_highlight(True)
                    self.main_window.statusBar().showMessage(
                        "線の接続: 2つ目の図形をクリックしてください（Escキーで中止）"
                    )
                elif item is not self.source_node:
                    style_vals = self.main_window.get_current_edge_style_settings()
                    edge = EdgeItem(
                        self.source_node,
                        item,
                        width=style_vals["width"],
                        style=style_vals["style"],
                        routing=style_vals["routing"],
                        arrow=style_vals["arrow"],
                        font_size=style_vals["font_size"],
                    )
                    edge.set_font_family(style_vals["font"])
                    self.source_node.add_edge(edge)
                    item.add_edge(edge)
                    self.items_ref.add(edge)
                    self.addItem(edge)
                    self.source_node.update_connected_edges()
                    item.update_connected_edges()

                    self.source_node.set_highlight(False)
                    self.source_node = None
                    if self.hovered_target_node is not None:
                        self.hovered_target_node.set_highlight(False)
                        self.hovered_target_node = None
                    if self.preview_edge_line is not None:
                        self.preview_edge_line.hide()

                    self.main_window.push_undo_state("線で接続")
                    self.main_window.statusBar().showMessage(
                        "線の接続: 次の1つ目の図形をクリックしてください（Escキーで選択に戻る）"
                    )
                return
            else:
                if self.source_node:
                    self.source_node.set_highlight(False)
                    self.source_node = None
                if self.hovered_target_node:
                    self.hovered_target_node.set_highlight(False)
                    self.hovered_target_node = None
                if self.preview_edge_line:
                    self.preview_edge_line.hide()
                self.clearSelection()
                return

        if tool == "paste" and event.button() == Qt.MouseButton.LeftButton:
            if self.main_window.clipboard_data and self.main_window.clipboard_base_pos:
                sx = snap_to_grid(event.scenePos().x(), self.snap_enabled)
                sy = snap_to_grid(event.scenePos().y(), self.snap_enabled)
                dx = sx - self.main_window.clipboard_base_pos.x()
                dy = sy - self.main_window.clipboard_base_pos.y()
                self.clearSelection()
                self.clear_previews()
                self.main_window.load_scene_json(
                    self.main_window.clipboard_data,
                    offset_x=dx,
                    offset_y=dy,
                    clear_scene=False,
                    generate_new_ids=True,
                )
                self.ensure_scene_rect_covers(QPointF(sx, sy))
                self.main_window.push_undo_state("貼り付け")
                self.main_window.set_tool("select")
            return

        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        tool = self.main_window.current_tool
        if tool in ("process", "decision", "data", "terminal", "text", "paste"):
            self.update_preview_node(event.scenePos(), tool)
        elif tool == "connect" and self.source_node is not None:
            self._update_connect_preview(event.scenePos())
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        super().mouseReleaseEvent(event)
        if self._drag_snapshot is not None:
            after = self._capture_positions_snapshot()
            if after != self._drag_snapshot:
                for item in self.selectedItems():
                    if isinstance(item, (NodeItem, NodeGroupItem)):
                        self.ensure_scene_rect_covers(item.scenePos())
                self.main_window.push_undo_state("移動")
            elif self._pending_single_select is not None:
                try:
                    if self._pending_single_select.scene() == self:
                        self.clearSelection()
                        self._pending_single_select.setSelected(True)
                except RuntimeError:
                    pass
            self._drag_snapshot = None
            self._pending_single_select = None

    def contextMenuEvent(self, event):
        menu = QMenu()
        item = self._top_item_at(event.scenePos(), include_handles=False)
        target = item
        if isinstance(item, EdgeTextItem):
            target = item.edge
        elif item:
            while target.parentItem():
                target = target.parentItem()

        if isinstance(target, NodeItem) and not target._is_preview:
            menu.addAction("文字を編集...", target.edit_text)
            menu.addAction("文字に合わせて大きさを調整", lambda: self.main_window.fit_selected_nodes_to_text())
            menu.addSeparator()
            menu.addAction("背景色を変更...", self.main_window.change_bg_color)
            menu.addAction("文字色を変更...", self.main_window.change_text_color)
            menu.addAction("線の色を変更...", self.main_window.change_line_color)
            menu.addSeparator()
            menu.addAction("最前面へ移動", lambda: self.main_window.change_z_order(front=True))
            menu.addAction("最背面へ移動", lambda: self.main_window.change_z_order(front=False))
            menu.addSeparator()
            menu.addAction("コピー (Ctrl+C)", self.main_window.copy_items)
            menu.addAction("複製 (Ctrl+D)", self.main_window.duplicate_selected_items)
            menu.addAction("削除 (Del)", self.main_window.delete_selected_items)
        elif isinstance(target, EdgeItem):
            menu.addAction("線の文字を編集...", target.edit_label)
            menu.addAction("矢印の向きを反転", lambda: self.main_window.reverse_selected_edges())
            if target.waypoints:
                menu.addAction("曲がり点をすべて削除", lambda: self.main_window.clear_selected_edge_waypoints())
            menu.addSeparator()
            menu.addAction("線の色を変更...", self.main_window.change_line_color)
            menu.addAction("削除 (Del)", self.main_window.delete_selected_items)
        elif isinstance(target, NodeGroupItem):
            menu.addAction("グループ解除 (Ctrl+Shift+G)", self.main_window.ungroup_selected)
            menu.addAction("コピー (Ctrl+C)", self.main_window.copy_items)
            menu.addAction("複製 (Ctrl+D)", self.main_window.duplicate_selected_items)
            menu.addAction("削除 (Del)", self.main_window.delete_selected_items)
        else:
            if self.main_window.clipboard_data and self.main_window.clipboard_data.get("nodes"):
                menu.addAction("ここに貼り付け", self.main_window.paste_items)
            menu.addAction("すべて選択 (Ctrl+A)", self.main_window.select_all_items)
            menu.addSeparator()
            menu.addAction("図面全体を表示 (Ctrl+0)", self.main_window.zoom_fit)
            menu.addAction("100%表示に戻す (Ctrl+1)", self.main_window.zoom_reset)

        menu.exec(event.screenPos())
        event.accept()

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.main_window.delete_selected_items()
            event.accept()
            return
        super().keyPressEvent(event)
