import copy
import datetime
import json
import os
import sys
import uuid

from PyQt6.QtCore import Qt, QPointF, QTranslator, QLibraryInfo, QTimer, pyqtSignal
from PyQt6.QtGui import QAction, QActionGroup, QColor, QCursor, QIcon, QKeySequence, QPainter, QPixmap, QShortcut, QUndoStack
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QToolBar, QFileDialog, QMessageBox,
    QGraphicsItemGroup, QColorDialog, QLabel, QWidget, QVBoxLayout,
    QHBoxLayout, QComboBox, QDoubleSpinBox, QGraphicsView,
    QDockWidget, QFrame, QScrollArea, QSizePolicy, QLineEdit, QPushButton
)

import qtawesome as qta

from theme import (
    apply_light_theme, LIGHT_ICON_COLOR, NODE_DEFAULT_COLORS, NODE_DEFAULT_LINE_COLORS
)
from graphics import (
    GRID_SIZE, SceneStateCommand, FlowchartView, NodeItem,
    WaypointItem, EdgeItem, NodeGroupItem, FlowchartScene
)
from print_dialog import CustomPrintPreviewDialog
from help_dialog import HelpDialog, AboutDialog, ShapePreviewWidget
from exporters import (
    compute_auto_layout, export_excel_spec, import_drawio_data,
    export_drawio_file, build_jwcad_text, export_scene_visual
)

APP_VERSION = "v1.6.0"
APP_TITLE = f"FlowchartCreationMiya {APP_VERSION}"

EXPORT_FILTERS = {
    "dxf": "DXFファイル (*.dxf)",
    "pdf": "PDFファイル (*.pdf)",
    "jpeg": "JPEG画像 (*.jpeg *.jpg)",
    "png": "PNG画像 (*.png)",
    "svg": "SVG画像 (*.svg)",
    "mermaid": "Mermaid形式 (*.md)",
}

FONT_ITEMS = [
    ("ＭＳ ゴシック", "ＭＳ ゴシック"),
    ("メイリオ", "Meiryo"),
    ("游ゴシック", "游ゴシック"),
    ("標準SHXフォント", "標準SHXフォント"),
    ("ユニコード", "unicode"),
]

LINE_STYLE_ITEMS = [
    ("実線", "solid"),
    ("破線", "dash"),
    ("点線", "dot"),
]

ROUTING_ITEMS = [
    ("直角", "orthogonal"),
    ("直線", "straight"),
]


def resource_path(relative_path: str) -> str:
    """開発時・PyInstaller実行時の両方で同梱リソースの絶対パスを安全に解決する"""
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, relative_path)


def install_japanese_translator(app: QApplication):
    """Qt標準ダイアログ（色選択・印刷・ファイル選択など）を日本語化する"""
    translators = []
    try:
        trans_dir = QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)
        for prefix in ("qtbase_ja", "qt_ja"):
            tr = QTranslator(app)
            if tr.load(prefix, trans_dir):
                app.installTranslator(tr)
                translators.append(tr)
    except Exception:
        pass
    app._ja_translators = translators


class LegendCardButton(QFrame):
    """クリックで対応する図形配置ツールに切り替えられる解説カード（実図形プレビュー・選択ハイライト付き）"""

    clicked = pyqtSignal()

    def __init__(self, shape_key: str, title: str, desc: str, accent_bg: str, accent_border: str, on_click):
        super().__init__()
        self._pressed = False
        self._active = False
        self._accent_bg = accent_bg
        self._accent_border = accent_border
        self.setObjectName("LegendCard")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        self._apply_card_style()

        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)

        preview_box = ShapePreviewWidget(shape_key, width=48, height=36)
        layout.addWidget(preview_box, 0, Qt.AlignmentFlag.AlignTop)

        txt_layout = QVBoxLayout()
        txt_layout.setContentsMargins(0, 0, 0, 0)
        txt_layout.setSpacing(3)

        lbl_title = QLabel(title)
        lbl_title.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        lbl_title.setStyleSheet(
            "font-size: 13px; font-weight: bold; color: #1E293B; background: transparent; border: none;"
        )
        lbl_desc = QLabel(desc)
        lbl_desc.setWordWrap(True)
        lbl_desc.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        lbl_desc.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        lbl_desc.setStyleSheet(
            "font-size: 11px; color: #64748B; background: transparent; border: none;"
        )
        txt_layout.addWidget(lbl_title)
        txt_layout.addWidget(lbl_desc)
        layout.addLayout(txt_layout, 1)

        self.clicked.connect(on_click)

    def _apply_card_style(self):
        if self._active:
            self.setStyleSheet(
                "QFrame#LegendCard {"
                f"  background-color: {self._accent_bg};"
                f"  border: 2px solid {self._accent_border};"
                "  border-radius: 8px;"
                "}"
            )
        else:
            self.setStyleSheet(
                "QFrame#LegendCard {"
                "  background-color: #FFFFFF;"
                "  border: 1px solid #E2E8F0;"
                "  border-radius: 8px;"
                "}"
                "QFrame#LegendCard:hover {"
                f"  background-color: {self._accent_bg};"
                f"  border: 1px solid {self._accent_border};"
                "}"
            )

    def set_active(self, active: bool):
        if self._active != active:
            self._active = active
            self._apply_card_style()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._pressed = True
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if self._pressed and event.button() == Qt.MouseButton.LeftButton:
            self._pressed = False
            if self.rect().contains(event.position().toPoint()):
                self.clicked.emit()
            event.accept()
            return
        super().mouseReleaseEvent(event)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_filepath = None
        self.current_tool = "select"
        self.clipboard_data = None
        self.clipboard_base_pos = None
        self.is_light_theme = True  # 常にライトモード固定
        self.default_node_w = 100.0
        self.default_node_h = 50.0
        self.saved_default_routing = "orthogonal"
        self.recent_files = []
        self._legend_cards = {}
        self._search_matches = []
        self._last_search_query = ""
        self._last_search_index = -1

        self.undo_stack = QUndoStack(self)
        self.undo_stack.setUndoLimit(80)
        self.undo_stack.cleanChanged.connect(self.update_window_title)
        self.last_state = {"nodes": [], "edges": [], "groups": []}

        self.scene = FlowchartScene(self)
        self.scene.setSceneRect(-2000, -2000, 4000, 4000)

        self.view = FlowchartView(self.scene)

        # 中央コンテナ（非表示の連続検索バー + キャンバスビュー）
        central_container = QWidget()
        central_layout = QVBoxLayout(central_container)
        central_layout.setContentsMargins(0, 0, 0, 0)
        central_layout.setSpacing(0)
        self.search_bar = self._build_search_bar()
        self.search_bar.hide()
        central_layout.addWidget(self.search_bar)
        central_layout.addWidget(self.view, 1)
        self.setCentralWidget(central_container)

        icon_path = resource_path("icon.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.icon_actions = []
        self.init_legend()
        self.init_menu()
        self.init_toolbars()
        self.init_statusbar()
        self.load_settings()
        self.apply_icons()
        self._update_recent_files_menu()

        self.scene.selectionChanged.connect(self.on_selection_changed)
        self.on_selection_changed()

        # 自動バックアップ用タイマー（60秒ごとに未保存作業を退避）
        self._autosave_timer = QTimer(self)
        self._autosave_timer.setInterval(60_000)
        self._autosave_timer.timeout.connect(self._write_autosave_backup)
        self._autosave_timer.start()

        self.update_window_title()
        self.statusBar().showMessage(
            "準備完了: 図形の配置・接続・ダブルクリックで編集（中ボタンまたはスペースキー＋ドラッグで画面移動）"
        )
        # 起動直後に前回強制終了時の自動バックアップ復旧を確認
        QTimer.singleShot(250, self._check_autosave_recovery)

    def _build_search_bar(self) -> QFrame:
        bar = QFrame()
        bar.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border-bottom: 1px solid #CBD5E1; }"
        )
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(12, 6, 12, 6)
        layout.setSpacing(6)

        lbl_ic = QLabel()
        lbl_ic.setPixmap(qta.icon("fa5s.search", color="#475569").pixmap(14, 14))
        lbl_ic.setStyleSheet("border: none;")
        layout.addWidget(lbl_ic)

        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("図形・線の文字を検索 (Enter: 次へ / Esc: 閉じる)")
        self.ed_search.setFixedWidth(280)
        self.ed_search.textChanged.connect(self._on_search_text_changed)
        self.ed_search.returnPressed.connect(lambda: self._navigate_search(1))
        layout.addWidget(self.ed_search)

        self.lbl_search_count = QLabel("0件")
        self.lbl_search_count.setStyleSheet("color: #64748B; font-size: 12px; padding: 0 6px; border: none;")
        layout.addWidget(self.lbl_search_count)

        btn_prev = QPushButton("前へ")
        btn_prev.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_prev.clicked.connect(lambda: self._navigate_search(-1))
        btn_next = QPushButton("次へ")
        btn_next.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_next.clicked.connect(lambda: self._navigate_search(1))
        btn_close = QPushButton("閉じる")
        btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_close.clicked.connect(self._close_search_bar)

        layout.addWidget(btn_prev)
        layout.addWidget(btn_next)
        layout.addStretch()
        layout.addWidget(btn_close)

        sc_prev_ret = QShortcut(QKeySequence("Shift+Return"), self.ed_search)
        sc_prev_ret.setContext(Qt.ShortcutContext.WidgetShortcut)
        sc_prev_ret.activated.connect(lambda: self._navigate_search(-1))
        sc_prev_ent = QShortcut(QKeySequence("Shift+Enter"), self.ed_search)
        sc_prev_ent.setContext(Qt.ShortcutContext.WidgetShortcut)
        sc_prev_ent.activated.connect(lambda: self._navigate_search(-1))
        return bar

    # --- 日本語ボタン付きのメッセージダイアログ共通ヘルパー ---

    def _show_message(self, icon: QMessageBox.Icon, title: str, text: str):
        box = QMessageBox(self)
        box.setIcon(icon)
        box.setWindowTitle(title)
        box.setText(text)
        btn_close = box.addButton("閉じる", QMessageBox.ButtonRole.AcceptRole)
        box.setDefaultButton(btn_close)
        box.exec()

    def _show_info(self, title: str, text: str):
        self._show_message(QMessageBox.Icon.Information, title, text)

    def _show_warning(self, title: str, text: str):
        self._show_message(QMessageBox.Icon.Warning, title, text)

    def _show_error(self, title: str, text: str):
        self._show_message(QMessageBox.Icon.Critical, title, text)

    def _ask_yes_no(self, title: str, text: str) -> bool:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle(title)
        box.setText(text)
        btn_yes = box.addButton("はい", QMessageBox.ButtonRole.YesRole)
        btn_no = box.addButton("いいえ", QMessageBox.ButtonRole.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec()
        return box.clickedButton() is btn_yes

    def create_icon_action(self, icon_name, text, slot=None, shortcut=None, checkable=False, tooltip=None):
        act = QAction(text, self)
        if shortcut:
            act.setShortcut(shortcut)
        if checkable:
            act.setCheckable(True)
        if tooltip:
            act.setToolTip(tooltip)
        if slot:
            act.triggered.connect(slot)
        self.icon_actions.append((act, icon_name))
        return act

    def apply_icons(self):
        for act, icon_name in self.icon_actions:
            if icon_name:
                act.setIcon(
                    qta.icon(
                        icon_name,
                        color=LIGHT_ICON_COLOR,
                        color_active="#1D4ED8",
                        color_selected="#1D4ED8",
                    )
                )

    def get_config_path(self) -> str:
        return os.path.join(os.path.expanduser("~"), "FlowchartCreationMiya", "settings.json")

    def get_autosave_path(self) -> str:
        return os.path.join(os.path.expanduser("~"), "FlowchartCreationMiya", "autosave_backup.json")

    def _write_autosave_backup(self):
        """未保存の変更がある場合、クラッシュ復旧用のバックアップを安全に一時保存する"""
        if self.undo_stack.isClean():
            return
        data = self.get_scene_json()
        if not data.get("nodes"):
            return
        backup_path = self.get_autosave_path()
        tmp_path = backup_path + ".tmp"
        try:
            os.makedirs(os.path.dirname(backup_path), exist_ok=True)
            payload = {
                "source_filepath": self.current_filepath,
                "saved_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "scene": data,
            }
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            os.replace(tmp_path, backup_path)
        except Exception:
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except Exception:
                pass

    def _clear_autosave_backup(self):
        backup_path = self.get_autosave_path()
        if os.path.exists(backup_path):
            try:
                os.remove(backup_path)
            except Exception:
                pass

    def _check_autosave_recovery(self):
        backup_path = self.get_autosave_path()
        if not os.path.exists(backup_path):
            return
        try:
            with open(backup_path, "r", encoding="utf-8") as f:
                payload = json.load(f)
            scene_data = payload.get("scene") if isinstance(payload, dict) else None
            if not isinstance(scene_data, dict) or not scene_data.get("nodes"):
                self._clear_autosave_backup()
                return
            saved_at = payload.get("saved_at", "不明")
            src_fp = payload.get("source_filepath")
            file_note = f"\n対象ファイル: {os.path.basename(src_fp)}" if src_fp else ""
            if self._ask_yes_no(
                "自動バックアップの復元",
                f"前回の作業中に保存された自動バックアップが見つかりました（{saved_at}）。{file_note}\n"
                "この状態から作業を復元しますか？",
            ):
                self.undo_stack.clear()
                self.last_state = {"nodes": [], "edges": [], "groups": []}
                self.load_scene_json(scene_data, clear_scene=True, generate_new_ids=False, is_undo_redo=True)
                self.current_filepath = src_fp if (src_fp and os.path.exists(src_fp)) else None
                self.push_undo_state("自動バックアップから復元")
                self.update_window_title()
                self.zoom_fit()
                self.statusBar().showMessage("自動バックアップから図面を復元しました", 5000)
            else:
                self._clear_autosave_backup()
        except Exception:
            self._clear_autosave_backup()

    def _add_recent_file(self, path: str):
        if not path:
            return
        norm = os.path.normpath(path)
        self.recent_files = [p for p in self.recent_files if os.path.normcase(p) != os.path.normcase(norm)]
        self.recent_files.insert(0, norm)
        self.recent_files = self.recent_files[:8]
        self._update_recent_files_menu()
        self._persist_recent_files()

    def _persist_recent_files(self):
        """最近使ったファイル履歴だけを既存の settings.json に安全に追記保存する"""
        config_path = self.get_config_path()
        settings = {}
        if os.path.exists(config_path):
            try:
                with open(config_path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    settings = loaded
            except Exception:
                settings = {}
        settings["recent_files"] = list(self.recent_files)
        try:
            os.makedirs(os.path.dirname(config_path), exist_ok=True)
            with open(config_path, "w", encoding="utf-8") as f:
                json.dump(settings, f, indent=4, ensure_ascii=False)
        except Exception:
            pass

    def _update_recent_files_menu(self):
        if not hasattr(self, "recent_menu"):
            return
        self.recent_menu.clear()
        if not self.recent_files:
            empty_act = QAction("（履歴なし）", self)
            empty_act.setEnabled(False)
            self.recent_menu.addAction(empty_act)
            return
        for idx, path in enumerate(self.recent_files, 1):
            label = f"&{idx}. {os.path.basename(path)}   ({path})"
            act = QAction(label, self)
            act.triggered.connect(lambda _chk=False, p=path: self._open_recent_file(p))
            self.recent_menu.addAction(act)
        self.recent_menu.addSeparator()
        act_clear = QAction("履歴をクリア", self)
        act_clear.triggered.connect(self._clear_recent_files)
        self.recent_menu.addAction(act_clear)

    def _open_recent_file(self, path: str):
        if not os.path.exists(path):
            self._show_warning("ファイルが見つかりません", f"指定されたファイルは移動または削除されています:\n{path}")
            self.recent_files = [p for p in self.recent_files if os.path.normcase(p) != os.path.normcase(path)]
            self._update_recent_files_menu()
            self._persist_recent_files()
            return
        if path.lower().endswith((".xml", ".drawio")):
            self.import_drawio(path)
        else:
            self.load_json(path)

    def _clear_recent_files(self):
        self.recent_files = []
        self._update_recent_files_menu()
        self._persist_recent_files()

    def _make_color_swatch_icon(self, icon_name: str, swatch_color: QColor) -> QIcon:
        """ボタンアイコンの下部に現在色スウォッチを重ねた見やすいアイコンを生成する"""
        base_pm = qta.icon(icon_name, color=LIGHT_ICON_COLOR).pixmap(18, 18)
        canvas = QPixmap(20, 20)
        canvas.fill(Qt.GlobalColor.transparent)
        painter = QPainter(canvas)
        try:
            painter.drawPixmap(1, 0, base_pm.scaled(18, 15, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            c = swatch_color if (swatch_color and swatch_color.isValid()) else QColor("#CBD5E1")
            if c.alpha() == 0:
                painter.setPen(QColor("#94A3B8"))
                painter.setBrush(QColor("#FFFFFF"))
            else:
                painter.setPen(QColor("#64748B"))
                painter.setBrush(c)
            painter.drawRect(1, 15, 17, 4)
        finally:
            painter.end()
        return QIcon(canvas)

    def _update_color_action_swatches(self, bg_color: QColor, text_color: QColor, line_color: QColor):
        if hasattr(self, "act_bg_color"):
            self.act_bg_color.setIcon(self._make_color_swatch_icon("fa5s.fill-drip", bg_color))
        if hasattr(self, "act_text_color"):
            self.act_text_color.setIcon(self._make_color_swatch_icon("fa5s.font", text_color))
        if hasattr(self, "act_line_color"):
            self.act_line_color.setIcon(self._make_color_swatch_icon("fa5s.pen", line_color))

    def get_default_node_size(self):
        return (self.default_node_w, self.default_node_h)

    def get_current_font_family(self) -> str:
        return self.cb_font.currentData() or self.cb_font.currentText()

    def _select_font_family(self, family: str):
        idx = self.cb_font.findData(family)
        if idx < 0:
            idx = self.cb_font.findText(family)
        if idx >= 0:
            self.cb_font.setCurrentIndex(idx)

    def _select_line_style(self, style_value: str):
        # 旧形式（"実線(solid)" 等）と新形式（"solid" / "実線"）の両方に後方互換対応
        raw = str(style_value)
        if "(" in raw and ")" in raw:
            raw = raw.split("(")[1].replace(")", "")
        idx = self.cb_style.findData(raw)
        if idx < 0:
            idx = self.cb_style.findText(str(style_value))
        if idx >= 0:
            self.cb_style.setCurrentIndex(idx)

    def _select_routing(self, routing_value, legacy_default_to_orthogonal: bool = False):
        # 新形式（"orthogonal" / "straight"）は厳密に復元
        if isinstance(routing_value, str):
            idx = self.cb_routing.findData(routing_value)
            if idx < 0:
                idx = self.cb_routing.findText(routing_value)
            if idx >= 0:
                self.cb_routing.setCurrentIndex(idx)
            return
        # 旧形式（settings.json の整数インデックス 0/1）は新既定の直角へ安全移行
        if isinstance(routing_value, int) and legacy_default_to_orthogonal:
            idx = self.cb_routing.findData("orthogonal")
            if idx >= 0:
                self.cb_routing.setCurrentIndex(idx)

    def get_current_edge_style_settings(self) -> dict:
        return {
            "width": int(self.cb_width.currentText()),
            "style": self.cb_style.currentData() or "solid",
            "routing": self.cb_routing.currentData() or "orthogonal",
            "arrow": self.cb_arrow.currentData() or "end",
            "font": self.get_current_font_family(),
            "font_size": int(self.cb_font_size.currentText()),
        }

    def _set_style_controls_blocked(self, blocked: bool):
        for w in (
            self.cb_font,
            self.cb_font_size,
            self.cb_width,
            self.cb_style,
            self.cb_routing,
            self.cb_arrow,
            self.sb_node_w,
            self.sb_node_h,
        ):
            w.blockSignals(blocked)

    def save_settings(self):
        if not self._ask_yes_no(
            "設定保存の確認",
            "現在の書式設定（フォント・文字サイズ・線のスタイル・図形の既定サイズ・グリッド設定など）を、\n"
            "次回起動時の既定値として保存しますか？",
        ):
            return

        config_path = self.get_config_path()
        self.saved_default_routing = self.cb_routing.currentData() or "orthogonal"
        settings = {
            "dxf_ver": self.cb_dxf_ver.currentIndex(),
            "font": self.get_current_font_family(),
            "line_width": self.cb_width.currentText(),
            "line_style": self.cb_style.currentData() or "solid",
            "routing": self.saved_default_routing,
            "arrow": self.cb_arrow.currentIndex(),
            "node_w": self.default_node_w,
            "node_h": self.default_node_h,
            "font_size": self.cb_font_size.currentText(),
            "draw_grid": self.scene.draw_grid,
            "snap_enabled": self.scene.snap_enabled,
            "recent_files": list(self.recent_files),
        }

        try:
            os.makedirs(os.path.dirname(config_path), exist_ok=True)
            with open(config_path, "w", encoding="utf-8") as f:
                json.dump(settings, f, indent=4, ensure_ascii=False)
            self._show_info("完了", f"設定を保存しました:\n{config_path}")
        except Exception as e:
            self._show_error("エラー", f"設定の保存に失敗しました:\n{e}")

    def load_settings(self):
        config_path = self.get_config_path()
        if not os.path.exists(config_path):
            return

        self._set_style_controls_blocked(True)
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                settings = json.load(f)
            if not isinstance(settings, dict):
                return

            dxf_ver = settings.get("dxf_ver")
            if isinstance(dxf_ver, int) and 0 <= dxf_ver < self.cb_dxf_ver.count():
                self.cb_dxf_ver.setCurrentIndex(dxf_ver)
            if isinstance(settings.get("font"), str):
                self._select_font_family(settings["font"])
            if "line_width" in settings:
                lw_str = str(settings["line_width"])
                if self.cb_width.findText(lw_str) >= 0:
                    self.cb_width.setCurrentText(lw_str)
            if "line_style" in settings:
                self._select_line_style(settings["line_style"])
            if "routing" in settings:
                self._select_routing(settings["routing"], legacy_default_to_orthogonal=True)
                self.saved_default_routing = self.cb_routing.currentData() or "orthogonal"
            arrow = settings.get("arrow")
            if isinstance(arrow, int) and 0 <= arrow < self.cb_arrow.count():
                self.cb_arrow.setCurrentIndex(arrow)
            try:
                if "node_w" in settings:
                    w_val = max(40.0, min(1000.0, float(settings["node_w"])))
                    self.default_node_w = w_val
                    self.sb_node_w.setValue(w_val)
            except (TypeError, ValueError):
                pass
            try:
                if "node_h" in settings:
                    h_val = max(30.0, min(1000.0, float(settings["node_h"])))
                    self.default_node_h = h_val
                    self.sb_node_h.setValue(h_val)
            except (TypeError, ValueError):
                pass
            if "font_size" in settings:
                fs_str = str(settings["font_size"])
                if self.cb_font_size.findText(fs_str) >= 0:
                    self.cb_font_size.setCurrentText(fs_str)
            if "draw_grid" in settings:
                self.scene.draw_grid = bool(settings["draw_grid"])
                self.act_grid.setChecked(self.scene.draw_grid)
            if "snap_enabled" in settings:
                self.scene.snap_enabled = bool(settings["snap_enabled"])
                self.act_snap.setChecked(self.scene.snap_enabled)
            recent = settings.get("recent_files")
            if isinstance(recent, list):
                self.recent_files = [str(p) for p in recent if isinstance(p, str)][:8]
        except Exception as e:
            print(f"設定の読み込みに失敗しました: {e}")
        finally:
            self._set_style_controls_blocked(False)

    def reset_settings(self):
        if not self._ask_yes_no(
            "設定初期化の確認",
            "保存されている既定の設定を削除し、アプリの初期状態に戻しますか？",
        ):
            return

        config_path = self.get_config_path()
        if os.path.exists(config_path):
            try:
                os.remove(config_path)
            except Exception as e:
                print(f"設定ファイルの削除に失敗しました: {e}")

        self._set_style_controls_blocked(True)
        try:
            self.cb_dxf_ver.setCurrentIndex(1)
            self._select_font_family("ＭＳ ゴシック")
            self.cb_font_size.setCurrentText("9")
            self.cb_width.setCurrentText("2")
            self.cb_style.setCurrentIndex(0)
            self._select_routing("orthogonal")
            self.saved_default_routing = "orthogonal"
            self.cb_arrow.setCurrentIndex(1)
            self.default_node_w = 100.0
            self.default_node_h = 50.0
            self.sb_node_w.setValue(self.default_node_w)
            self.sb_node_h.setValue(self.default_node_h)
            self.scene.draw_grid = True
            self.act_grid.setChecked(True)
            self.scene.snap_enabled = True
            self.act_snap.setChecked(True)
            self.view.resetCachedContent()
            self.scene.update()
        finally:
            self._set_style_controls_blocked(False)

        self._show_info("初期化完了", "設定を初期値に戻しました。")

    def init_statusbar(self):
        sb = self.statusBar()
        self.lbl_selection = QLabel("選択: 0件")
        self.lbl_cursor_pos = QLabel("座標: 0, 0")
        self.lbl_zoom = QLabel("表示倍率: 100%")

        for lbl in (self.lbl_selection, self.lbl_cursor_pos, self.lbl_zoom):
            lbl.setStyleSheet("padding: 0 10px; color: #475569; font-size: 12px;")

        sep1 = QFrame()
        sep1.setFrameShape(QFrame.Shape.VLine)
        sep1.setStyleSheet("color: #CBD5E1;")
        sep2 = QFrame()
        sep2.setFrameShape(QFrame.Shape.VLine)
        sep2.setStyleSheet("color: #CBD5E1;")

        sb.addPermanentWidget(self.lbl_selection)
        sb.addPermanentWidget(sep1)
        sb.addPermanentWidget(self.lbl_cursor_pos)
        sb.addPermanentWidget(sep2)
        sb.addPermanentWidget(self.lbl_zoom)

    def update_zoom_label(self):
        if hasattr(self, "lbl_zoom"):
            pct = int(round(self.view.current_zoom() * 100))
            self.lbl_zoom.setText(f"表示倍率: {pct}%")

    def update_cursor_pos_label(self, scene_pos: QPointF):
        if hasattr(self, "lbl_cursor_pos"):
            self.lbl_cursor_pos.setText(f"座標: {int(round(scene_pos.x()))}, {int(round(scene_pos.y()))}")

    def toggle_grid(self):
        self.scene.draw_grid = self.act_grid.isChecked()
        self.view.resetCachedContent()
        self.scene.update()

    def toggle_snap(self):
        self.scene.snap_enabled = self.act_snap.isChecked()
        state = "有効" if self.scene.snap_enabled else "無効"
        self.statusBar().showMessage(f"グリッド吸着: {state}", 3000)

    def get_scene_json(self, selected_only: bool = False) -> dict:
        data = {"nodes": [], "edges": [], "groups": []}
        items_raw = self.scene.selectedItems() if selected_only else self.scene.items()

        items = set()
        for it in items_raw:
            items.add(it)
            if isinstance(it, QGraphicsItemGroup):
                for child in it.childItems():
                    items.add(child)

        valid_node_ids = set()
        for item in items:
            if isinstance(item, NodeItem) and not self.scene.is_transient_item(item) and not item._is_preview:
                data["nodes"].append({
                    "id": item.node_id,
                    "type": item.node_type,
                    "x": item.scenePos().x(),
                    "y": item.scenePos().y(),
                    "w": item.w,
                    "h": item.h,
                    "text": item.raw_text,
                    "bg_color": item.bg_color.name(QColor.NameFormat.HexArgb) if item.node_type == "text" else item.bg_color.name(),
                    "text_color": item.text_color.name(),
                    "line_color": item.line_color.name() if item.line_color else None,
                    "font": item.font_family,
                    "font_size": item.font_size,
                    "z_value": item.zValue(),
                })
                valid_node_ids.add(item.node_id)

        for item in items:
            if isinstance(item, EdgeItem) and not self.scene.is_transient_item(item):
                if selected_only and (
                    item.source_node.node_id not in valid_node_ids
                    or item.target_node.node_id not in valid_node_ids
                ):
                    continue
                offset = (
                    {"x": item.text_item.manual_offset.x(), "y": item.text_item.manual_offset.y()}
                    if item.text_item.manual_offset is not None
                    else None
                )
                data["edges"].append({
                    "source": item.source_node.node_id,
                    "target": item.target_node.node_id,
                    "label": item.raw_text,
                    "width": item.line_width,
                    "style": item.line_style,
                    "routing": item.routing,
                    "arrow": item.arrow,
                    "line_color": item.line_color.name() if item.line_color else None,
                    "font": item.font_family,
                    "font_size": item.font_size,
                    "waypoints": [{"x": wp.scenePos().x(), "y": wp.scenePos().y()} for wp in item.waypoints],
                    "text_offset": offset,
                })

        for item in items:
            if isinstance(item, QGraphicsItemGroup):
                c_ids = [c.node_id for c in item.childItems() if isinstance(c, NodeItem)]
                if c_ids:
                    data["groups"].append(c_ids)

        return data

    def load_scene_json(
        self,
        data: dict,
        offset_x: float = 0,
        offset_y: float = 0,
        clear_scene: bool = True,
        generate_new_ids: bool = False,
        is_undo_redo: bool = False,
    ):
        if clear_scene:
            self.scene.clear_scene_items()

        id_map = {}

        for n in data.get("nodes", []):
            if not isinstance(n, dict):
                continue
            new_id = str(uuid.uuid4()) if generate_new_ids else n.get("id")
            ntype = n.get("type", "process")
            bg = n.get("bg_color")
            if ntype == "text" and bg in ("#000000", "#00000000"):
                bg = None
            node = NodeItem(
                float(n.get("x", 0.0)) + offset_x,
                float(n.get("y", 0.0)) + offset_y,
                n.get("text", ""),
                ntype,
                new_id,
                bg_color=bg,
                text_color=n.get("text_color"),
                w=float(n.get("w", 100)),
                h=float(n.get("h", 50)),
                line_color=n.get("line_color"),
                font_size=int(n.get("font_size", 9)),
                z_value=float(n.get("z_value", 0.0)),
            )
            if n.get("font"):
                node.set_font_family(n["font"])
            self.scene.items_ref.add(node)
            self.scene.addItem(node)
            self.scene.ensure_scene_rect_covers(node.scenePos())
            id_map[n.get("id")] = node
            if not clear_scene:
                node.setSelected(True)

        created_edges = []
        for e in data.get("edges", []):
            src, tgt = id_map.get(e["source"]), id_map.get(e["target"])
            if src and tgt and src is not tgt:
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
                if e.get("text_offset"):
                    edge.text_item.manual_offset = QPointF(
                        e["text_offset"]["x"], e["text_offset"]["y"]
                    )
                for w in e.get("waypoints", []):
                    wp = WaypointItem(w["x"] + offset_x, w["y"] + offset_y, edge)
                    edge.waypoints.append(wp)
                    self.scene.items_ref.add(wp)
                    self.scene.addItem(wp)
                src.add_edge(edge)
                tgt.add_edge(edge)
                self.scene.items_ref.add(edge)
                self.scene.addItem(edge)
                created_edges.append(edge)
                if not clear_scene:
                    edge.setSelected(True)

        # 全エッジ登録後にまとめて更新（ひし形の複数分岐の角割り当てを正確に反映）
        for edge in created_edges:
            edge.update_position()

        for g_cids in data.get("groups", []):
            g_items = [id_map[cid] for cid in g_cids if cid in id_map]
            if len(g_items) >= 2:
                group = NodeGroupItem()
                self.scene.addItem(group)
                for gi in g_items:
                    gi.setSelected(False)
                    group.addToGroup(gi)
                self.scene.items_ref.add(group)
                if not clear_scene:
                    group.setSelected(True)

        if not is_undo_redo:
            self.last_state = copy.deepcopy(self.get_scene_json())

    def push_undo_state(self, description: str):
        new_state = self.get_scene_json()
        if self.last_state != new_state:
            # last_state は既に独立スナップショットのため old_state に直接渡し、new_state のみ1回 deepcopy
            self.undo_stack.push(SceneStateCommand(self, self.last_state, new_state, description))
            self.last_state = copy.deepcopy(new_state)

    def update_window_title(self, *_args):
        dirty_mark = "*" if not self.undo_stack.isClean() else ""
        if self.current_filepath:
            name = os.path.basename(self.current_filepath)
            self.setWindowTitle(f"{dirty_mark}{name} - {APP_TITLE}")
        else:
            self.setWindowTitle(f"{dirty_mark}{APP_TITLE}")

    def confirm_discard_changes(self) -> bool:
        """未保存の変更がある場合、保存確認を行う。続行してよい場合 True を返す"""
        if self.undo_stack.isClean():
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle("未保存の変更")
        box.setText("現在の図面には未保存の変更があります。保存しますか？")
        btn_save = box.addButton("保存する", QMessageBox.ButtonRole.AcceptRole)
        btn_discard = box.addButton("保存しない", QMessageBox.ButtonRole.DestructiveRole)
        btn_cancel = box.addButton("キャンセル", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(btn_save)
        box.setEscapeButton(btn_cancel)
        box.exec()
        clicked = box.clickedButton()
        if clicked is btn_save:
            return self.save_file()
        if clicked is btn_discard:
            return True
        return False

    def closeEvent(self, event):
        if self.confirm_discard_changes():
            self._clear_autosave_backup()
            event.accept()
        else:
            event.ignore()

    def init_menu(self):
        menubar = self.menuBar()

        # ファイルメニュー
        file_menu = menubar.addMenu("ファイル(&F)")
        file_menu.addAction(self.create_icon_action("fa5s.file", "新規作成(&N)", self.new_file, shortcut="Ctrl+N"))
        file_menu.addAction(self.create_icon_action("fa5s.folder-open", "開く(&O)...", self.load_json, shortcut="Ctrl+O"))
        self.recent_menu = file_menu.addMenu("最近使ったファイル(&R)")
        file_menu.addAction(self.create_icon_action("fa5s.save", "上書き保存(&S)", self.save_file, shortcut="Ctrl+S"))
        file_menu.addAction(self.create_icon_action("fa5s.file-export", "名前を付けて保存(&A)...", self.save_file_as, shortcut="Ctrl+Shift+S"))
        file_menu.addSeparator()

        act_print = self.create_icon_action("fa5s.print", "印刷プレビュー・印刷(&P)...", self.open_print_dialog, shortcut="Ctrl+P")
        file_menu.addAction(act_print)
        file_menu.addSeparator()

        act_excel = self.create_icon_action("fa5s.file-excel", "仕様書(Excel)を作成...", self.generate_excel)
        file_menu.addAction(act_excel)
        file_menu.addSeparator()

        file_menu.addAction("Draw.io形式を読み込み...", self.import_drawio)
        file_menu.addAction("Draw.io形式で書き出し...", self.export_drawio)
        file_menu.addSeparator()

        file_menu.addAction("DXF形式で書き出し...", lambda: self.export_file(EXPORT_FILTERS["dxf"]))
        file_menu.addAction("PDF形式で書き出し...", lambda: self.export_file(EXPORT_FILTERS["pdf"]))
        file_menu.addAction("JPEG画像で書き出し...", lambda: self.export_file(EXPORT_FILTERS["jpeg"]))
        file_menu.addAction("PNG画像で書き出し...", lambda: self.export_file(EXPORT_FILTERS["png"]))
        file_menu.addAction("その他の形式で書き出し...", lambda: self.export_file())
        file_menu.addAction("Jw_cadへコピー(&C)", self.copy_to_jwcad)
        file_menu.addSeparator()
        file_menu.addAction("終了(&X)", self.close)

        # 編集メニュー
        edit_menu = menubar.addMenu("編集(&E)")
        self.act_undo = self.undo_stack.createUndoAction(self, "元に戻す(&U)")
        self.act_undo.setShortcut("Ctrl+Z")
        self.icon_actions.append((self.act_undo, "fa5s.undo"))
        edit_menu.addAction(self.act_undo)

        self.act_redo = self.undo_stack.createRedoAction(self, "やり直し(&R)")
        self.act_redo.setShortcut("Ctrl+Y")
        self.icon_actions.append((self.act_redo, "fa5s.redo"))
        edit_menu.addAction(self.act_redo)
        edit_menu.addSeparator()

        self.act_copy = self.create_icon_action("fa5s.copy", "コピー(&C)", self.copy_items, shortcut="Ctrl+C")
        self.act_paste = self.create_icon_action("fa5s.paste", "貼り付け(&V)", self.paste_items, shortcut="Ctrl+V")
        self.act_dup = self.create_icon_action("fa5s.clone", "複製(&L)", self.duplicate_selected_items, shortcut="Ctrl+D")
        self.act_del = self.create_icon_action("fa5s.trash-alt", "削除(&D)", self.delete_selected_items, shortcut="Del")
        edit_menu.addActions([self.act_copy, self.act_paste, self.act_dup, self.act_del])
        edit_menu.addSeparator()

        act_sel_all = QAction("すべて選択(&A)", self)
        act_sel_all.setShortcut("Ctrl+A")
        act_sel_all.triggered.connect(self.select_all_items)
        edit_menu.addAction(act_sel_all)

        act_find = self.create_icon_action("fa5s.search", "文字を検索(&F)...", self.find_node_text, shortcut="Ctrl+F")
        edit_menu.addAction(act_find)
        edit_menu.addSeparator()

        act_grp = QAction("グループ化(&G)", self)
        act_grp.setShortcut("Ctrl+G")
        act_grp.triggered.connect(self.group_selected)
        edit_menu.addAction(act_grp)

        act_ungrp = QAction("グループ解除(&U)", self)
        act_ungrp.setShortcut("Ctrl+Shift+G")
        act_ungrp.triggered.connect(self.ungroup_selected)
        edit_menu.addAction(act_ungrp)

        # 配置メニュー
        arr_menu = menubar.addMenu("配置(&A)")
        act_layout_v = self.create_icon_action("fa5s.sitemap", "自動階層整列（縦）", lambda: self.auto_layout_networkx("vertical"))
        act_layout_h = self.create_icon_action("fa5s.project-diagram", "自動階層整列（横）", lambda: self.auto_layout_networkx("horizontal"))
        arr_menu.addActions([act_layout_v, act_layout_h])
        arr_menu.addSeparator()

        for txt, mode in [
            ("左揃え", "left"),
            ("左右中央揃え", "center_x"),
            ("右揃え", "right"),
            ("上揃え", "top"),
            ("上下中央揃え", "center_y"),
            ("下揃え", "bottom"),
            ("水平等間隔", "dist_h"),
            ("垂直等間隔", "dist_v"),
        ]:
            act = QAction(txt, self)
            act.triggered.connect(lambda _chk, m=mode: self.align_items(m))
            arr_menu.addAction(act)

        arr_menu.addSeparator()
        arr_menu.addAction("文字に合わせて大きさを調整", self.fit_selected_nodes_to_text)
        arr_menu.addAction("最前面へ移動", lambda: self.change_z_order(front=True))
        arr_menu.addAction("最背面へ移動", lambda: self.change_z_order(front=False))

        # 表示メニュー
        view_menu = menubar.addMenu("表示(&V)")
        self.act_grid = self.create_icon_action("fa5s.th", "グリッド表示の切り替え", self.toggle_grid, checkable=True)
        self.act_grid.setChecked(True)
        view_menu.addAction(self.act_grid)

        self.act_snap = self.create_icon_action("fa5s.magnet", "グリッド吸着", self.toggle_snap, checkable=True)
        self.act_snap.setChecked(True)
        view_menu.addAction(self.act_snap)
        view_menu.addSeparator()

        act_zoom_in = self.create_icon_action("fa5s.search-plus", "拡大(&I)", self.zoom_in)
        act_zoom_in.setShortcuts([QKeySequence.StandardKey.ZoomIn, QKeySequence("Ctrl+="), QKeySequence("Ctrl++")])
        act_zoom_out = self.create_icon_action("fa5s.search-minus", "縮小(&O)", self.zoom_out)
        act_zoom_out.setShortcuts([QKeySequence.StandardKey.ZoomOut, QKeySequence("Ctrl+-")])
        act_zoom_fit = self.create_icon_action("fa5s.expand-arrows-alt", "図面全体を表示(&F)", self.zoom_fit, shortcut="Ctrl+0")
        act_zoom_reset = QAction("100%表示に戻す(&R)", self)
        act_zoom_reset.setShortcut("Ctrl+1")
        act_zoom_reset.triggered.connect(self.zoom_reset)
        view_menu.addActions([act_zoom_in, act_zoom_out, act_zoom_fit, act_zoom_reset])
        view_menu.addSeparator()

        view_menu.addAction(self.legend_dock.toggleViewAction())

        # ヘルプメニュー
        help_menu = menubar.addMenu("ヘルプ(&H)")
        help_menu.addAction(self.create_icon_action("fa5s.book-open", "使い方(&U)", self.show_usage, shortcut="F1"))
        help_menu.addAction(self.create_icon_action("fa5s.info-circle", "バージョン情報(&A)", self.show_about))

    def show_usage(self):
        dialog = HelpDialog(self, app_version=APP_VERSION)
        dialog.exec()

    def show_about(self):
        dialog = AboutDialog(self, app_version=APP_VERSION, icon_path=resource_path("icon.ico"))
        dialog.exec()

    def init_legend(self):
        self.legend_dock = QDockWidget("図形の解説", self)
        self.legend_dock.setFeatures(
            QDockWidget.DockWidgetFeature.DockWidgetMovable
            | QDockWidget.DockWidgetFeature.DockWidgetFloatable
            | QDockWidget.DockWidgetFeature.DockWidgetClosable
        )
        widget = QWidget()
        widget.setStyleSheet("background-color: #F8FAFC;")
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        hint = QLabel("クリックすると配置モードに切り替わります")
        hint.setStyleSheet("font-size: 11px; color: #64748B; padding-bottom: 4px;")
        layout.addWidget(hint)

        items = [
            ("process", "処理", "一般的な作業や工程、計算に使います。長方形で表します。"),
            ("decision", "分岐", "条件によって「はい／いいえ」などが分かれる判断に使います。ひし形の角から線が出ます。"),
            ("data", "データ", "情報の入出力や受け渡しを示します。平行四辺形で表します。"),
            ("terminal", "端子", "処理の開始や終了を示します。カプセル型で表します。"),
            ("text", "テキスト", "図面内に自由に文字を配置します。枠や背景はありません。"),
        ]

        self._legend_cards = {}
        for key, title, desc in items:
            bg = NODE_DEFAULT_COLORS.get(key) or "#F1F5F9"
            border = NODE_DEFAULT_LINE_COLORS.get(key, "#334155")
            card = LegendCardButton(key, title, desc, bg, border, lambda _chk=False, k=key: self.set_tool(k))
            self._legend_cards[key] = card
            layout.addWidget(card)

        layout.addStretch()

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setStyleSheet("background-color: #F8FAFC; border: none;")
        scroll.setWidget(widget)

        self.legend_dock.setWidget(scroll)
        self.legend_dock.setMinimumWidth(250)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.legend_dock)

    def init_toolbars(self):
        tb_main = QToolBar("メインツール")
        tb_main.setMovable(True)
        self.addToolBar(tb_main)

        self.action_group = QActionGroup(self)
        self.tool_actions = {}

        self.btn_select = self.create_icon_action(
            "fa5s.mouse-pointer", "選択", lambda: self.set_tool("select"), checkable=True, tooltip="選択・移動ツール (1 / Esc)"
        )
        self.btn_select.setChecked(True)
        tb_main.addAction(self.btn_select)
        self.action_group.addAction(self.btn_select)
        self.tool_actions["select"] = self.btn_select
        tb_main.addSeparator()

        tool_defs = [
            ("fa5s.square", "処理", "process", "処理の図形を配置 (2)"),
            ("fa5s.code-branch", "分岐", "decision", "分岐の図形を配置 (3)"),
            ("fa5s.layer-group", "データ", "data", "データの図形を配置 (4)"),
            ("fa5s.capsules", "端子", "terminal", "端子の図形を配置 (5)"),
            ("fa5s.font", "テキスト", "text", "自由テキストを配置 (6)"),
        ]
        for icon_name, text, key, tip in tool_defs:
            act = self.create_icon_action(
                icon_name, text, lambda _chk, k=key: self.set_tool(k), checkable=True, tooltip=tip
            )
            tb_main.addAction(act)
            self.action_group.addAction(act)
            self.tool_actions[key] = act

        tb_main.addSeparator()
        act_conn = self.create_icon_action(
            "fa5s.link", "接続", lambda: self.set_tool("connect"), checkable=True, tooltip="図形同士を線で接続 (7)"
        )
        tb_main.addAction(act_conn)
        self.action_group.addAction(act_conn)
        self.tool_actions["connect"] = act_conn
        tb_main.addSeparator()
        tb_main.addAction(self.act_grid)
        tb_main.addAction(self.act_snap)

        tb_edit = QToolBar("編集")
        self.addToolBar(tb_edit)
        tb_edit.addAction(self.act_undo)
        tb_edit.addAction(self.act_redo)
        tb_edit.addSeparator()
        tb_edit.addAction(self.act_copy)
        tb_edit.addAction(self.act_paste)
        tb_edit.addAction(self.act_del)

        tb_cad = QToolBar("CAD設定")
        self.addToolBar(tb_cad)
        tb_cad.addWidget(QLabel(" DXF版: "))
        self.cb_dxf_ver = QComboBox()
        self.cb_dxf_ver.addItems(["2007", "2010", "2013", "2018"])
        self.cb_dxf_ver.setItemData(0, "R2007")
        self.cb_dxf_ver.setItemData(1, "R2010")
        self.cb_dxf_ver.setItemData(2, "R2013")
        self.cb_dxf_ver.setItemData(3, "R2018")
        self.cb_dxf_ver.setCurrentIndex(1)
        tb_cad.addWidget(self.cb_dxf_ver)

        self.addToolBarBreak()

        tb_style = QToolBar("書式")
        self.addToolBar(tb_style)
        self.act_bg_color = QAction("背景色", self)
        self.act_bg_color.setToolTip("選択した図形の背景色を変更")
        self.act_bg_color.triggered.connect(self.change_bg_color)
        self.act_text_color = QAction("文字色", self)
        self.act_text_color.setToolTip("選択した図形の文字色を変更")
        self.act_text_color.triggered.connect(self.change_text_color)
        self.act_line_color = QAction("線の色", self)
        self.act_line_color.setToolTip("選択した図形・線の色を変更")
        self.act_line_color.triggered.connect(self.change_line_color)
        tb_style.addActions([self.act_bg_color, self.act_text_color, self.act_line_color])
        self._update_color_action_swatches(QColor("#EBF5FF"), QColor("#1E293B"), QColor("#334155"))
        tb_style.addSeparator()

        tb_style.addWidget(QLabel(" フォント:"))
        self.cb_font = QComboBox()
        self.cb_font.setMaximumWidth(120)
        for label, family in FONT_ITEMS:
            self.cb_font.addItem(label, family)
        self.cb_font.currentIndexChanged.connect(self.change_font_family)
        tb_style.addWidget(self.cb_font)

        self.cb_font_size = QComboBox()
        self.cb_font_size.setMaximumWidth(56)
        self.cb_font_size.addItems(["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "36", "48", "72"])
        self.cb_font_size.setCurrentText("9")
        self.cb_font_size.currentTextChanged.connect(self.change_font_size)
        tb_style.addWidget(self.cb_font_size)
        tb_style.addSeparator()

        tb_style.addWidget(QLabel(" 線幅:"))
        self.cb_width = QComboBox()
        self.cb_width.setMaximumWidth(48)
        self.cb_width.addItems(["1", "2", "3", "4", "5"])
        self.cb_width.setCurrentText("2")
        self.cb_width.currentTextChanged.connect(self.change_edge_style)
        tb_style.addWidget(self.cb_width)

        tb_style.addWidget(QLabel(" 線種:"))
        self.cb_style = QComboBox()
        self.cb_style.setMaximumWidth(68)
        for label, style_key in LINE_STYLE_ITEMS:
            self.cb_style.addItem(label, style_key)
        self.cb_style.currentIndexChanged.connect(self.change_edge_style)
        tb_style.addWidget(self.cb_style)

        tb_style.addWidget(QLabel(" ルート:"))
        self.cb_routing = QComboBox()
        self.cb_routing.setMaximumWidth(68)
        for label, routing_key in ROUTING_ITEMS:
            self.cb_routing.addItem(label, routing_key)
        self.cb_routing.setCurrentIndex(0)
        self.cb_routing.currentIndexChanged.connect(self.change_edge_style)
        tb_style.addWidget(self.cb_routing)

        tb_style.addWidget(QLabel(" 終端:"))
        self.cb_arrow = QComboBox()
        self.cb_arrow.setMaximumWidth(104)
        self.cb_arrow.addItems(["なし", "矢印（終端）", "矢印（始端）", "両矢印"])
        self.cb_arrow.setItemData(0, "none")
        self.cb_arrow.setItemData(1, "end")
        self.cb_arrow.setItemData(2, "start")
        self.cb_arrow.setItemData(3, "both")
        self.cb_arrow.setCurrentIndex(1)
        self.cb_arrow.currentIndexChanged.connect(self.change_edge_style)
        tb_style.addWidget(self.cb_arrow)
        tb_style.addSeparator()

        tb_style.addWidget(QLabel(" 幅:"))
        self.sb_node_w = QDoubleSpinBox()
        self.sb_node_w.setMaximumWidth(66)
        self.sb_node_w.setRange(40, 1000)
        self.sb_node_w.setSingleStep(20)
        self.sb_node_w.setDecimals(0)
        self.sb_node_w.setValue(self.default_node_w)
        self.sb_node_w.setToolTip("選択した図形の幅（未選択時は新規配置の既定幅）")
        self.sb_node_w.valueChanged.connect(self.on_node_size_ui_changed)
        tb_style.addWidget(self.sb_node_w)

        tb_style.addWidget(QLabel(" 高さ:"))
        self.sb_node_h = QDoubleSpinBox()
        self.sb_node_h.setMaximumWidth(66)
        self.sb_node_h.setRange(30, 1000)
        self.sb_node_h.setSingleStep(10)
        self.sb_node_h.setDecimals(0)
        self.sb_node_h.setValue(self.default_node_h)
        self.sb_node_h.setToolTip("選択した図形の高さ（未選択時は新規配置の既定高さ）")
        self.sb_node_h.valueChanged.connect(self.on_node_size_ui_changed)
        tb_style.addWidget(self.sb_node_h)
        tb_style.addSeparator()

        act_save_cfg = self.create_icon_action(
            "fa5s.sliders-h", "既定値として設定保存", self.save_settings, tooltip="現在の書式・サイズを既定値として保存"
        )
        tb_style.addAction(act_save_cfg)
        act_reset_cfg = self.create_icon_action(
            "fa5s.undo-alt", "設定を初期値に戻す", self.reset_settings, tooltip="保存した既定値を初期状態に戻す"
        )
        tb_style.addAction(act_reset_cfg)

    def set_tool(self, tool_name: str):
        self.current_tool = tool_name
        if tool_name in self.tool_actions:
            self.tool_actions[tool_name].setChecked(True)
        for key, card in self._legend_cards.items():
            card.set_active(key == tool_name)

        if self.scene.source_node:
            self.scene.source_node.set_highlight(False)
            self.scene.source_node = None
        if self.scene.hovered_target_node:
            self.scene.hovered_target_node.set_highlight(False)
            self.scene.hovered_target_node = None

        self.scene.clearSelection()

        tool_labels = {
            "process": "処理",
            "decision": "分岐",
            "data": "データ",
            "terminal": "端子",
            "text": "テキスト",
        }

        if tool_name == "select":
            self.view.setDragMode(QGraphicsView.DragMode.RubberBandDrag)
            self.view.setCursor(Qt.CursorShape.ArrowCursor)
            self.statusBar().showMessage("選択モード: ドラッグで移動・範囲選択、ダブルクリックで文字を編集")
            self.scene.update_preview_node(None, tool_name)
        elif tool_name == "connect":
            self.view.setDragMode(QGraphicsView.DragMode.NoDrag)
            self.view.setCursor(Qt.CursorShape.CrossCursor)
            self.statusBar().showMessage("線の接続: 1つ目の図形をクリックしてください（Escキーで選択に戻る）")
            self.scene.update_preview_node(None, tool_name)
        elif tool_name == "paste":
            self.view.setDragMode(QGraphicsView.DragMode.NoDrag)
            self.view.setCursor(Qt.CursorShape.CrossCursor)
            self.statusBar().showMessage("貼り付けモード: 貼り付けたい位置をクリックしてください（Escキーで中止）")
            v_pos = self.view.mapFromGlobal(QCursor.pos())
            if self.view.rect().contains(v_pos):
                self.scene.update_preview_node(self.view.mapToScene(v_pos), tool_name)
        else:
            self.view.setDragMode(QGraphicsView.DragMode.NoDrag)
            self.view.setCursor(Qt.CursorShape.CrossCursor)
            label = tool_labels.get(tool_name, tool_name)
            self.statusBar().showMessage(f"配置モード（{label}）: キャンバスをクリックして配置（Escキーで選択に戻る）")
            v_pos = self.view.mapFromGlobal(QCursor.pos())
            if self.view.rect().contains(v_pos):
                self.scene.update_preview_node(self.view.mapToScene(v_pos), tool_name)

    def cancel_current_action(self):
        """Escキーで検索バー・接続中・貼り付け中・配置モードを中止し選択モードに戻す"""
        if hasattr(self, "search_bar") and self.search_bar.isVisible():
            self._close_search_bar()
            return
        if self.scene.source_node:
            self.scene.source_node.set_highlight(False)
            self.scene.source_node = None
            self.scene.clear_previews()
            self.statusBar().showMessage("接続を中止しました", 2500)
            return
        if self.current_tool != "select":
            self.set_tool("select")
        else:
            self.scene.clearSelection()

    def _get_selected_nodes(self, include_grouped: bool = True):
        """選択中（グループ内子ノードを含む）の NodeItem リストを重複なしで返す"""
        nodes = []
        seen = set()
        for item in self.scene.selectedItems():
            if isinstance(item, NodeItem) and item not in seen:
                nodes.append(item)
                seen.add(item)
            elif include_grouped and isinstance(item, QGraphicsItemGroup):
                for child in item.childItems():
                    if isinstance(child, NodeItem) and child not in seen:
                        nodes.append(child)
                        seen.add(child)
        return nodes

    def _get_selected_font_items(self):
        """選択中（グループ内子ノードを含む）のフォント変更対象アイテムを返す"""
        items = []
        seen = set()
        for item in self.scene.selectedItems():
            if isinstance(item, QGraphicsItemGroup):
                for child in item.childItems():
                    if hasattr(child, "font_family") and child not in seen:
                        items.append(child)
                        seen.add(child)
            elif hasattr(item, "font_family") and item not in seen:
                items.append(item)
                seen.add(item)
        return items

    def sync_size_spinboxes(self, w: float, h: float):
        self.sb_node_w.blockSignals(True)
        self.sb_node_h.blockSignals(True)
        self.sb_node_w.setValue(w)
        self.sb_node_h.setValue(h)
        self.sb_node_w.blockSignals(False)
        self.sb_node_h.blockSignals(False)

    def on_selection_changed(self):
        sel = self.scene.selectedItems()
        if hasattr(self, "lbl_selection"):
            self.lbl_selection.setText(f"選択: {len(sel)}件")

        nodes = self._get_selected_nodes(include_grouped=True)
        edges = [i for i in sel if isinstance(i, EdgeItem)]

        if nodes:
            node = nodes[0]
            self.sync_size_spinboxes(node.w, node.h)
            bg_c = node.bg_color
            txt_c = node.text_color
            ln_c = node.line_color if node.line_color else node.default_pen.color()
        else:
            self.sync_size_spinboxes(self.default_node_w, self.default_node_h)
            bg_c = QColor("#EBF5FF")
            txt_c = QColor("#1E293B")
            ln_c = edges[0].default_pen.color() if edges else QColor("#334155")

        self._update_color_action_swatches(bg_c, txt_c, ln_c)

        if edges:
            e = edges[0]
            self.cb_width.blockSignals(True)
            self.cb_style.blockSignals(True)
            self.cb_routing.blockSignals(True)
            self.cb_arrow.blockSignals(True)
            try:
                self.cb_width.setCurrentText(str(int(e.line_width)))
                self._select_line_style(e.line_style)
                routing_idx = self.cb_routing.findData(e.routing)
                if routing_idx >= 0:
                    self.cb_routing.setCurrentIndex(routing_idx)
                arrow_idx = self.cb_arrow.findData(e.arrow)
                if arrow_idx >= 0:
                    self.cb_arrow.setCurrentIndex(arrow_idx)
            finally:
                self.cb_width.blockSignals(False)
                self.cb_style.blockSignals(False)
                self.cb_routing.blockSignals(False)
                self.cb_arrow.blockSignals(False)

        font_items = self._get_selected_font_items()
        if font_items:
            item = font_items[0]
            self.cb_font.blockSignals(True)
            self.cb_font_size.blockSignals(True)
            try:
                self._select_font_family(item.font_family)
                self.cb_font_size.setCurrentText(str(int(item.font_size)))
            finally:
                self.cb_font.blockSignals(False)
                self.cb_font_size.blockSignals(False)

    def on_node_size_ui_changed(self):
        w, h = self.sb_node_w.value(), self.sb_node_h.value()
        nodes = self._get_selected_nodes(include_grouped=True)
        if nodes:
            changed = False
            for n in nodes:
                if n.w != w or n.h != h:
                    n.set_size(w, h)
                    changed = True
            if changed:
                self.push_undo_state("図形のサイズ変更")
        else:
            self.default_node_w = w
            self.default_node_h = h
            if self.current_tool in ("process", "decision", "data", "terminal", "text"):
                self.scene.update_preview_node(None, self.current_tool)

    def nudge_selected_items(self, dx: float, dy: float):
        """選択した図形・曲がり点・グループをキーボード矢印キーで移動する"""
        sel = self.scene.selectedItems()
        moved = False
        for item in sel:
            if isinstance(item, (NodeItem, WaypointItem, NodeGroupItem)):
                if isinstance(item, NodeItem) and item.parentItem() is not None:
                    continue
                old_snap = getattr(item, "_bypass_grid_snap", False)
                item._bypass_grid_snap = True
                try:
                    item.setPos(item.pos().x() + dx, item.pos().y() + dy)
                finally:
                    item._bypass_grid_snap = old_snap
                self.scene.ensure_scene_rect_covers(item.scenePos())
                moved = True
        if moved:
            self.push_undo_state("キーボード移動")

    def select_all_items(self):
        for item in self.scene.items():
            if not self.scene.is_transient_item(item) and item.parentItem() is None:
                if isinstance(item, (NodeItem, EdgeItem, NodeGroupItem)):
                    item.setSelected(True)

    def duplicate_selected_items(self):
        sel = self.scene.selectedItems()
        if not sel:
            return
        data = self.get_scene_json(selected_only=True)
        if not data.get("nodes"):
            return
        self.scene.clearSelection()
        self.load_scene_json(data, offset_x=GRID_SIZE * 2, offset_y=GRID_SIZE * 2, clear_scene=False, generate_new_ids=True)
        self.push_undo_state("複製")

    def find_node_text(self):
        """キャンバス上部の検索バーを開き、図形および線の文字を連続検索できるようにする"""
        self.search_bar.show()
        self.ed_search.setFocus()
        self.ed_search.selectAll()
        if self.ed_search.text().strip():
            self._on_search_text_changed(self.ed_search.text())

    def _close_search_bar(self):
        self.search_bar.hide()
        self._search_matches = []
        self._last_search_index = -1
        self.view.setFocus()

    def _collect_search_matches(self, query: str):
        q = query.strip().lower()
        if not q:
            return []
        matches = []
        for item in self.scene.items():
            if self.scene.is_transient_item(item):
                continue
            if isinstance(item, NodeItem) and not item._is_preview and q in item.raw_text.lower():
                pos = item.scenePos()
                matches.append((pos.y(), pos.x(), item))
            elif isinstance(item, EdgeItem) and item.raw_text and q in item.raw_text.lower():
                r = item.sceneBoundingRect()
                matches.append((r.center().y(), r.center().x(), item))
        matches.sort(key=lambda t: (t[0], t[1]))
        return [t[2] for t in matches]

    def _on_search_text_changed(self, text: str):
        self._last_search_query = text
        self._search_matches = self._collect_search_matches(text)
        if not self._search_matches:
            self._last_search_index = -1
            self.lbl_search_count.setText("0件" if text.strip() else "0件")
            return
        self._last_search_index = 0
        self._focus_search_match()

    def _navigate_search(self, step: int):
        query = self.ed_search.text()
        if not query.strip():
            return
        self._search_matches = self._collect_search_matches(query)
        if not self._search_matches:
            self._last_search_index = -1
            self.lbl_search_count.setText("0件")
            self.statusBar().showMessage(f"「{query}」に一致する図形・線は見つかりませんでした", 3000)
            return
        if self._last_search_index < 0:
            self._last_search_index = 0
        else:
            self._last_search_index = (self._last_search_index + step) % len(self._search_matches)
        self._focus_search_match()

    def _focus_search_match(self):
        if not (0 <= self._last_search_index < len(self._search_matches)):
            return
        target = self._search_matches[self._last_search_index]
        self.scene.clearSelection()
        if isinstance(target, NodeItem) and target.parentItem() is not None:
            target.parentItem().setSelected(True)
        else:
            target.setSelected(True)
        self.view.centerOn(target)
        total = len(self._search_matches)
        self.lbl_search_count.setText(f"{self._last_search_index + 1} / {total}件")
        first_line = target.raw_text.splitlines()[0] if target.raw_text else ""
        kind = "図形" if isinstance(target, NodeItem) else "線"
        self.statusBar().showMessage(
            f"検索結果（{self._last_search_index + 1}/{total}件目・{kind}）: {first_line}",
            4000,
        )

    def fit_selected_nodes_to_text(self):
        nodes = self._get_selected_nodes(include_grouped=True)
        if not nodes:
            return
        for n in nodes:
            n.fit_size_to_text()
        self.sync_size_spinboxes(nodes[0].w, nodes[0].h)
        self.push_undo_state("大きさを自動調整")

    def reverse_selected_edges(self):
        edges = [i for i in self.scene.selectedItems() if isinstance(i, EdgeItem)]
        if not edges:
            return
        for e in edges:
            e.reverse_direction()
        self.push_undo_state("矢印の向きを反転")

    def clear_selected_edge_waypoints(self):
        edges = [i for i in self.scene.selectedItems() if isinstance(i, EdgeItem)]
        changed = False
        for e in edges:
            if e.waypoints:
                e.clear_waypoints()
                changed = True
        if changed:
            self.push_undo_state("曲がり点をすべて削除")

    def change_z_order(self, front: bool = True):
        nodes = self._get_selected_nodes(include_grouped=True)
        if not nodes:
            return
        all_nodes = [i for i in self.scene.items() if isinstance(i, NodeItem) and not self.scene.is_transient_item(i)]
        if not all_nodes:
            return
        if front:
            top_z = max(n.zValue() for n in all_nodes)
            for idx, n in enumerate(nodes, 1):
                n.setZValue(top_z + idx * 0.1)
            self.push_undo_state("最前面へ移動")
        else:
            bottom_z = min(n.zValue() for n in all_nodes)
            for idx, n in enumerate(nodes, 1):
                n.setZValue(bottom_z - idx * 0.1)
            self.push_undo_state("最背面へ移動")

    def auto_layout_networkx(self, direction: str = "vertical"):
        data = self.get_scene_json()
        if not data["nodes"]:
            return

        try:
            positions = compute_auto_layout(data, direction=direction)
            # グループ化されているノードは座標崩れを防ぐため先に解除して整列する
            for item in list(self.scene.items()):
                if isinstance(item, QGraphicsItemGroup):
                    self.scene.destroyItemGroup(item)
                    self.scene.items_ref.discard(item)

            for item in list(self.scene.items()):
                if isinstance(item, EdgeItem) and not self.scene.is_transient_item(item):
                    item.clear_waypoints()

            for item in self.scene.items():
                if isinstance(item, NodeItem) and item.node_id in positions:
                    sx, sy = positions[item.node_id]
                    item._bypass_grid_snap = True
                    try:
                        item.setPos(sx, sy)
                    finally:
                        item._bypass_grid_snap = False
                    self.scene.ensure_scene_rect_covers(item.scenePos())

            # 全ノード移動完了後に全エッジを一括再計算（ひし形分岐の角割り当てを最終確定）
            for item in self.scene.items():
                if isinstance(item, EdgeItem) and not self.scene.is_transient_item(item):
                    item.update_position()

            self.push_undo_state("自動階層整列")
            self.zoom_fit()
            dir_label = "縦方向" if direction == "vertical" else "横方向"
            self.statusBar().showMessage(f"自動階層整列（{dir_label}）を適用しました", 5000)
        except Exception as e:
            self._show_warning("エラー", f"自動階層整列に失敗しました:\n{e}")

    def generate_excel(self):
        data = self.get_scene_json()
        if not data["nodes"]:
            self._show_info("情報", "出力する図形がありません。")
            return
        default_name = datetime.datetime.now().strftime("%Y%m%d")
        path, _ = QFileDialog.getSaveFileName(self, "仕様書(Excel)を作成", f"{default_name}.xlsx", "Excelファイル (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"

        try:
            export_excel_spec(data, path)
            self._show_info("完了", f"仕様書を作成しました:\n{path}")
        except Exception as e:
            self._show_error("エラー", f"仕様書の保存に失敗しました:\n{e}")

    def import_drawio(self, path: str = None):
        if not self.confirm_discard_changes():
            return
        if not path:
            path, _ = QFileDialog.getOpenFileName(
                self, "Draw.io形式を読み込み", "", "Draw.ioファイル (*.xml *.drawio)"
            )
            if not path:
                return
        try:
            data = import_drawio_data(path)
            if not data["nodes"]:
                self._show_warning("読み込み結果", "読み込み可能な図形が見つかりませんでした。")
                return
            self.load_scene_json(data, clear_scene=True, generate_new_ids=False, is_undo_redo=False)
            self.undo_stack.clear()
            self.undo_stack.setClean()
            self.current_filepath = None
            self._clear_autosave_backup()
            self._add_recent_file(path)
            self.update_window_title()
            self.zoom_fit()
            self._show_info(
                "完了",
                f"Draw.ioファイルの読み込みが完了しました。\n（図形: {len(data['nodes'])}件、線: {len(data['edges'])}件）",
            )
        except Exception as e:
            self._show_warning("エラー", f"Draw.ioファイルの読み込みに失敗しました:\n{e}")

    def export_drawio(self):
        data = self.get_scene_json()
        if not data["nodes"]:
            self._show_info("情報", "書き出す図形がありません。")
            return
        default_name = datetime.datetime.now().strftime("%Y%m%d")
        path, _ = QFileDialog.getSaveFileName(self, "Draw.io形式で書き出し", f"{default_name}.xml", "Draw.ioファイル (*.xml)")
        if not path:
            return
        if not path.lower().endswith((".xml", ".drawio")):
            path += ".xml"

        try:
            export_drawio_file(data, path)
            self._show_info("完了", f"Draw.io形式で書き出しました:\n{path}")
        except Exception as e:
            self._show_error("エラー", f"Draw.io形式の書き出しに失敗しました:\n{e}")

    def copy_items(self):
        sel_items = self.scene.selectedItems()
        if not sel_items:
            return

        self.clipboard_data = self.get_scene_json(selected_only=True)
        nodes_data = self.clipboard_data.get("nodes", [])
        if nodes_data:
            self.clipboard_base_pos = QPointF(
                min(n["x"] for n in nodes_data), min(n["y"] for n in nodes_data)
            )
            self.statusBar().showMessage("コピーしました（キャンバスをクリックして貼り付け）", 4000)
            self.scene.clearSelection()
            self.set_tool("paste")
        else:
            self.clipboard_base_pos = QPointF(0, 0)
            self.statusBar().showMessage("コピーできる図形が選択されていません", 3000)

    def paste_items(self):
        if self.clipboard_data and self.clipboard_data.get("nodes"):
            self.set_tool("paste")

    def group_selected(self):
        items = [i for i in self.scene.selectedItems() if isinstance(i, NodeItem) and i.parentItem() is None]
        if len(items) < 2:
            return
        group = NodeGroupItem()
        self.scene.addItem(group)
        for it in items:
            it.setSelected(False)
            group.addToGroup(it)
        group.setSelected(True)
        self.scene.items_ref.add(group)
        self.push_undo_state("グループ化")

    def ungroup_selected(self):
        changed = False
        for item in list(self.scene.selectedItems()):
            if isinstance(item, QGraphicsItemGroup):
                children = list(item.childItems())
                self.scene.destroyItemGroup(item)
                self.scene.items_ref.discard(item)
                for c in children:
                    c.setSelected(True)
                changed = True
        if changed:
            self.push_undo_state("グループ解除")

    def align_items(self, mode: str):
        nodes = [item for item in self.scene.selectedItems() if isinstance(item, NodeItem) and item.parentItem() is None]
        if len(nodes) < 2:
            return

        # 実際の描画外接矩形（ひし形の +10px 突出を含む）を基準に見た目の端をぴったり揃える
        def _visual_bounds(n: NodeItem):
            br = n.path().boundingRect()
            pos = n.scenePos()
            return (pos.x() + br.left(), pos.x() + br.right(), pos.y() + br.top(), pos.y() + br.bottom())

        if mode == "left":
            target_left = min(_visual_bounds(n)[0] for n in nodes)
            for n in nodes:
                left = _visual_bounds(n)[0]
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x() + (target_left - left), n.scenePos().y())
                n._bypass_grid_snap = False
        elif mode == "right":
            target_right = max(_visual_bounds(n)[1] for n in nodes)
            for n in nodes:
                right = _visual_bounds(n)[1]
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x() + (target_right - right), n.scenePos().y())
                n._bypass_grid_snap = False
        elif mode == "center_x":
            val = sum(n.scenePos().x() for n in nodes) / len(nodes)
            for n in nodes:
                n._bypass_grid_snap = True
                n.setPos(val, n.scenePos().y())
                n._bypass_grid_snap = False
        elif mode == "top":
            target_top = min(_visual_bounds(n)[2] for n in nodes)
            for n in nodes:
                top = _visual_bounds(n)[2]
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x(), n.scenePos().y() + (target_top - top))
                n._bypass_grid_snap = False
        elif mode == "bottom":
            target_bottom = max(_visual_bounds(n)[3] for n in nodes)
            for n in nodes:
                bottom = _visual_bounds(n)[3]
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x(), n.scenePos().y() + (target_bottom - bottom))
                n._bypass_grid_snap = False
        elif mode == "center_y":
            val = sum(n.scenePos().y() for n in nodes) / len(nodes)
            for n in nodes:
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x(), val)
                n._bypass_grid_snap = False
        elif mode == "dist_h":
            nodes.sort(key=lambda n: n.scenePos().x())
            min_x, max_x = nodes[0].scenePos().x(), nodes[-1].scenePos().x()
            span = (max_x - min_x) / (len(nodes) - 1)
            for i, n in enumerate(nodes):
                n._bypass_grid_snap = True
                n.setPos(min_x + i * span, n.scenePos().y())
                n._bypass_grid_snap = False
        elif mode == "dist_v":
            nodes.sort(key=lambda n: n.scenePos().y())
            min_y, max_y = nodes[0].scenePos().y(), nodes[-1].scenePos().y()
            span = (max_y - min_y) / (len(nodes) - 1)
            for i, n in enumerate(nodes):
                n._bypass_grid_snap = True
                n.setPos(n.scenePos().x(), min_y + i * span)
                n._bypass_grid_snap = False

        self.push_undo_state("整列")

    def change_bg_color(self):
        nodes = self._get_selected_nodes(include_grouped=True)
        if not nodes:
            return
        c = QColorDialog.getColor(nodes[0].bg_color, self, "背景色を選択")
        if c.isValid():
            for n in nodes:
                n.set_bg_color(c)
            self.on_selection_changed()
            self.push_undo_state("背景色を変更")

    def change_text_color(self):
        nodes = self._get_selected_nodes(include_grouped=True)
        if not nodes:
            return
        c = QColorDialog.getColor(nodes[0].text_color, self, "文字色を選択")
        if c.isValid():
            for n in nodes:
                n.set_text_color(c)
            self.on_selection_changed()
            self.push_undo_state("文字色を変更")

    def change_line_color(self):
        nodes = self._get_selected_nodes(include_grouped=True)
        edges = [i for i in self.scene.selectedItems() if isinstance(i, EdgeItem)]
        target_items = nodes + edges
        if not target_items:
            return
        initial = target_items[0].line_color if target_items[0].line_color else target_items[0].default_pen.color()
        c = QColorDialog.getColor(initial, self, "線の色を選択")
        if c.isValid():
            for i in target_items:
                i.set_line_color(c)
            self.on_selection_changed()
            self.push_undo_state("線の色を変更")

    def change_edge_style(self):
        edges = [i for i in self.scene.selectedItems() if isinstance(i, EdgeItem)]
        if not edges:
            return
        vals = self.get_current_edge_style_settings()
        for e in edges:
            e.line_width = vals["width"]
            e.line_style = vals["style"]
            e.routing = vals["routing"]
            e.arrow = vals["arrow"]
            e.update_pen()
            e.update_position()
        self.push_undo_state("線のスタイルを変更")

    def delete_selected_items(self):
        sel = list(self.scene.selectedItems())
        if not sel:
            return

        edges, nodes, wps, groups = set(), set(), set(), set()
        for i in sel:
            if isinstance(i, QGraphicsItemGroup):
                groups.add(i)
                for child in i.childItems():
                    if isinstance(child, NodeItem):
                        nodes.add(child)
                        edges.update(child.edges)
            elif isinstance(i, NodeItem):
                nodes.add(i)
                edges.update(i.edges)
            elif isinstance(i, EdgeItem):
                edges.add(i)
            elif isinstance(i, WaypointItem):
                wps.add(i)

        for g in groups:
            if g.scene() == self.scene:
                self.scene.destroyItemGroup(g)
            self.scene.items_ref.discard(g)

        for wp in wps:
            if wp.edge not in edges:
                wp.edge.remove_waypoint(wp, push_undo=False)

        affected_nodes = set()
        for e in edges:
            for wp in list(e.waypoints):
                if wp.scene() == self.scene:
                    self.scene.removeItem(wp)
                self.scene.items_ref.discard(wp)
            e.waypoints.clear()
            if e in e.source_node.edges:
                e.source_node.edges.remove(e)
            if e in e.target_node.edges:
                e.target_node.edges.remove(e)
            if e.source_node not in nodes:
                affected_nodes.add(e.source_node)
            if e.target_node not in nodes:
                affected_nodes.add(e.target_node)
            if e.scene() == self.scene:
                self.scene.removeItem(e)
            self.scene.items_ref.discard(e)

        for n in affected_nodes:
            n.update_connected_edges()

        for n in nodes:
            if n is self.scene.source_node:
                self.scene.source_node = None
                self.scene.clear_previews()
            if n is self.scene.hovered_target_node:
                self.scene.hovered_target_node = None
            if n.scene() == self.scene:
                self.scene.removeItem(n)
            self.scene.items_ref.discard(n)

        self.push_undo_state("削除")

    def change_font_family(self):
        items = self._get_selected_font_items()
        if not items:
            return
        family = self.get_current_font_family()
        changed = False
        for item in items:
            item.set_font_family(family)
            changed = True
        if changed:
            self.push_undo_state("フォントを変更")

    def change_font_size(self):
        items = self._get_selected_font_items()
        size_text = self.cb_font_size.currentText()
        if not items or not size_text:
            return
        size = int(size_text)
        changed = False
        for item in items:
            item.set_font_size(size)
            changed = True
        if changed:
            self.push_undo_state("文字サイズを変更")

    def zoom_in(self):
        self.view.apply_zoom_factor(self.view.zoom_factor)

    def zoom_out(self):
        self.view.apply_zoom_factor(1.0 / self.view.zoom_factor)

    def zoom_reset(self):
        self.view.set_zoom_level(1.0)

    def zoom_fit(self):
        self.view.fit_contents()

    def new_file(self):
        if not self.confirm_discard_changes():
            return
        self.scene.clear_scene_items()
        self.undo_stack.clear()
        self.undo_stack.setClean()
        self.last_state = {"nodes": [], "edges": [], "groups": []}
        self.current_filepath = None
        self._clear_autosave_backup()
        self.cb_routing.blockSignals(True)
        self._select_routing(self.saved_default_routing)
        self.cb_routing.blockSignals(False)
        self.update_window_title()
        self.set_tool("select")
        self.zoom_reset()
        self.statusBar().showMessage("新規図面を作成しました", 3000)

    def save_file(self) -> bool:
        if self.current_filepath:
            try:
                with open(self.current_filepath, "w", encoding="utf-8") as f:
                    json.dump(self.get_scene_json(), f, indent=4, ensure_ascii=False)
                self.undo_stack.setClean()
                self._clear_autosave_backup()
                self._add_recent_file(self.current_filepath)
                self.update_window_title()
                self.statusBar().showMessage(f"保存しました: {self.current_filepath}", 5000)
                return True
            except Exception as e:
                self._show_error("保存エラー", f"ファイルの保存に失敗しました:\n{e}")
                return False
        else:
            return self.save_file_as()

    def save_file_as(self) -> bool:
        default_name = datetime.datetime.now().strftime("%Y%m%d")
        path, _ = QFileDialog.getSaveFileName(self, "名前を付けて保存", f"{default_name}.json", "プロジェクトファイル (*.json)")
        if not path:
            return False
        if not path.lower().endswith(".json"):
            path += ".json"
        self.current_filepath = path
        return self.save_file()

    def load_json(self, path: str = None):
        if not self.confirm_discard_changes():
            return
        if not path:
            path, _ = QFileDialog.getOpenFileName(self, "ファイルを開く", "", "プロジェクトファイル (*.json)")
            if not path:
                return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict) or "nodes" not in data:
                raise ValueError("フローチャートのプロジェクトファイル形式ではありません。")
            self.load_scene_json(data, clear_scene=True, generate_new_ids=False, is_undo_redo=False)
            self.undo_stack.clear()
            self.undo_stack.setClean()
            self.current_filepath = path
            self._clear_autosave_backup()
            self._add_recent_file(path)
            self.update_window_title()
            self.zoom_fit()
            self.statusBar().showMessage(f"読み込みました: {path}", 5000)
        except Exception as e:
            self._show_error("読み込みエラー", f"ファイルの読み込みに失敗しました:\n{e}")

    def open_dropped_file(self, path: str):
        lower = path.lower()
        if lower.endswith(".json"):
            self.load_json(path)
        elif lower.endswith((".xml", ".drawio")):
            self.import_drawio(path)

    def export_file(self, initial_filter: str = None):
        data = self.get_scene_json()
        if not data["nodes"]:
            self._show_info("情報", "書き出す図形がありません。")
            return

        default_name = datetime.datetime.now().strftime("%Y%m%d")
        all_filters = ";;".join(EXPORT_FILTERS.values())
        path, chosen_filter = QFileDialog.getSaveFileName(
            self,
            "書き出し",
            default_name,
            all_filters,
            initialFilter=initial_filter if initial_filter else "",
        )
        if not path:
            return

        ext_map = {
            EXPORT_FILTERS["dxf"]: ".dxf",
            EXPORT_FILTERS["pdf"]: ".pdf",
            EXPORT_FILTERS["jpeg"]: ".jpeg",
            EXPORT_FILTERS["png"]: ".png",
            EXPORT_FILTERS["svg"]: ".svg",
            EXPORT_FILTERS["mermaid"]: ".md",
        }
        known_exts = (".dxf", ".pdf", ".jpeg", ".jpg", ".png", ".svg", ".md")
        if os.path.splitext(path)[1].lower() not in known_exts:
            ext = ext_map.get(chosen_filter)
            if ext:
                path += ext

        try:
            ok = export_scene_visual(
                self.scene,
                path,
                data,
                dxf_version=self.cb_dxf_ver.currentData() or "R2010",
            )
            if ok:
                self._show_info("完了", f"書き出しが完了しました:\n{path}")
            else:
                self._show_info("情報", "書き出し対象の図形がありませんでした。")
        except Exception as e:
            self._show_error("書き出しエラー", f"書き出しに失敗しました:\n{e}")

    def copy_to_jwcad(self):
        if self.scene.get_content_bounding_rect().isEmpty():
            self._show_info("情報", "コピーする図形がありません。")
            return
        try:
            text = build_jwcad_text(self.scene)
            QApplication.clipboard().setText(text)
            self._show_info(
                "完了",
                "Jw_cad用のデータをクリップボードにコピーしました。\n"
                "Jw_cadを開いて「編集」→「貼り付け (Ctrl+V)」を実行してください。",
            )
        except Exception as e:
            self._show_error("エラー", f"Jw_cadデータの作成に失敗しました:\n{e}")

    def open_print_dialog(self):
        if self.scene.get_content_bounding_rect().isEmpty():
            self._show_info("情報", "印刷する図形がありません。")
            return
        CustomPrintPreviewDialog(self, len(self.scene.selectedItems()) > 0).exec()

    def keyPressEvent(self, event):
        num_map = {
            Qt.Key.Key_1: "select",
            Qt.Key.Key_2: "process",
            Qt.Key.Key_3: "decision",
            Qt.Key.Key_4: "data",
            Qt.Key.Key_5: "terminal",
            Qt.Key.Key_6: "text",
            Qt.Key.Key_7: "connect",
        }
        if event.key() in num_map and event.modifiers() == Qt.KeyboardModifier.NoModifier:
            self.set_tool(num_map[event.key()])
            return

        if event.key() == Qt.Key.Key_Escape:
            self.cancel_current_action()
            return

        if event.key() in (Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down):
            tools = ["select", "process", "decision", "data", "terminal", "text", "connect"]
            if self.current_tool in tools:
                idx = tools.index(self.current_tool)
                if event.key() in (Qt.Key.Key_Right, Qt.Key.Key_Down):
                    new_idx = (idx + 1) % len(tools)
                else:
                    new_idx = (idx - 1) % len(tools)
                self.set_tool(tools[new_idx])
                return

        super().keyPressEvent(event)


if __name__ == "__main__":
    # Windowsのタスクバーでアイコンを正しく表示させるための設定
    if sys.platform == "win32":
        import ctypes
        myappid = "tsukasamiyashita.flowchartcreationmiya.v1.6.0"
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)

    app = QApplication(sys.argv)
    install_japanese_translator(app)
    apply_light_theme(app)
    window = MainWindow()
    window.showMaximized()
    sys.exit(app.exec())
