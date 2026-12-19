from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QPalette
from PyQt6.QtWidgets import QProxyStyle, QStyle, QStyleFactory

# 常にライトモードで視認性の高いカラーパレット定義
LIGHT_CANVAS_BG = "#FFFFFF"
LIGHT_GRID_MINOR = "#EAECEF"
LIGHT_GRID_MAJOR = "#D5DCE4"
LIGHT_BORDER_COLOR = "#334155"
LIGHT_TEXT_COLOR = "#1E293B"
LIGHT_ACCENT_COLOR = "#2563EB"
LIGHT_HIGHLIGHT_COLOR = "#F97316"
LIGHT_ICON_COLOR = "#334155"

# ノード種別ごとのデフォルト色（既存データ読込時は保存色を優先）
NODE_DEFAULT_COLORS = {
    "process": "#EBF5FF",   # 淡いブルー
    "decision": "#FEF3C7",  # 淡いアンバー
    "data": "#DCFCE7",      # 淡いグリーン
    "terminal": "#FCE7F3",  # 淡いピンク
    "text": None,           # 透明背景
}

NODE_DEFAULT_LINE_COLORS = {
    "process": "#2563EB",
    "decision": "#D97706",
    "data": "#059669",
    "terminal": "#DB2777",
    "text": "#334155",
}


class ToolTipDelayStyle(QProxyStyle):
    """ツールチップの表示遅延を短縮した Fusion ベースのライトモード用スタイル"""

    def __init__(self, base_style=None):
        if base_style is None:
            fusion = QStyleFactory.create("Fusion")
            super().__init__(fusion)
        else:
            super().__init__(base_style)

    def styleHint(self, hint, option=None, widget=None, returnData=None):
        if hint == QStyle.StyleHint.SH_ToolTip_WakeUpDelay:
            return 200
        return super().styleHint(hint, option, widget, returnData)


def create_light_palette() -> QPalette:
    """OSのダークモード設定に影響されない完全なライトモード用パレットを生成する"""
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#F8FAFC"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#F1F5F9"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#DC2626"))
    palette.setColor(QPalette.ColorRole.Link, QColor("#2563EB"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#2563EB"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor("#94A3B8"))

    # 無効状態の色も明示的にライトモード用に指定
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Base, QColor("#F1F5F9"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Button, QColor("#F1F5F9"))
    return palette


LIGHT_STYLESHEET = """
QMainWindow, QDialog {
    background-color: #F8FAFC;
    color: #1E293B;
}

QMenuBar {
    background-color: #FFFFFF;
    color: #1E293B;
    border-bottom: 1px solid #E2E8F0;
    padding: 2px 4px;
}
QMenuBar::item {
    background: transparent;
    padding: 5px 10px;
    border-radius: 4px;
}
QMenuBar::item:selected {
    background-color: #EFF6FF;
    color: #1D4ED8;
}

QMenu {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 4px;
}
QMenu::item {
    padding: 6px 24px 6px 12px;
    border-radius: 4px;
}
QMenu::item:selected {
    background-color: #EFF6FF;
    color: #1D4ED8;
}
QMenu::item:disabled {
    color: #94A3B8;
}
QMenu::separator {
    height: 1px;
    background: #E2E8F0;
    margin: 4px 8px;
}

QToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E8F0;
    spacing: 4px;
    padding: 4px 6px;
}
QToolBar::separator {
    width: 1px;
    background-color: #E2E8F0;
    margin: 4px 6px;
}

QToolButton {
    font-size: 12px;
    padding: 5px 8px;
    border: 1px solid transparent;
    border-radius: 5px;
    color: #1E293B;
    background-color: transparent;
}
QToolButton:hover {
    background-color: #F1F5F9;
    border: 1px solid #CBD5E1;
}
QToolButton:pressed {
    background-color: #E2E8F0;
}
QToolButton:checked {
    background-color: #DBEAFE;
    color: #1D4ED8;
    border: 1px solid #2563EB;
    font-weight: bold;
}
QToolButton:checked:hover {
    background-color: #BFDBFE;
}
QToolButton:disabled {
    color: #94A3B8;
}

QComboBox, QDoubleSpinBox, QSpinBox, QLineEdit {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 4px;
    padding: 3px 6px;
    min-height: 22px;
}
QComboBox:hover, QDoubleSpinBox:hover, QSpinBox:hover, QLineEdit:hover {
    border-color: #94A3B8;
}
QComboBox:focus, QDoubleSpinBox:focus, QSpinBox:focus, QLineEdit:focus {
    border-color: #2563EB;
}
QComboBox:disabled, QDoubleSpinBox:disabled, QSpinBox:disabled, QLineEdit:disabled {
    background-color: #F1F5F9;
    color: #94A3B8;
}
QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    selection-background-color: #EFF6FF;
    selection-color: #1D4ED8;
}

QPushButton {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 5px;
    padding: 6px 14px;
}
QPushButton:hover {
    background-color: #F1F5F9;
    border-color: #94A3B8;
}
QPushButton:pressed {
    background-color: #E2E8F0;
}
QPushButton:disabled {
    background-color: #F1F5F9;
    color: #94A3B8;
    border-color: #E2E8F0;
}

QDockWidget {
    color: #1E293B;
    font-weight: bold;
}
QDockWidget::title {
    background-color: #F1F5F9;
    border-bottom: 1px solid #E2E8F0;
    padding: 6px 10px;
    text-align: left;
}

QGroupBox {
    font-weight: bold;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    margin-top: 10px;
    padding-top: 10px;
    background-color: #FFFFFF;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 4px;
}

QStatusBar {
    background-color: #FFFFFF;
    color: #475569;
    border-top: 1px solid #E2E8F0;
}
QStatusBar::item {
    border: none;
}

QToolTip {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 4px;
    padding: 4px 8px;
}

QGraphicsView {
    background-color: #FFFFFF;
    border: none;
}

QScrollBar:vertical {
    background: #F8FAFC;
    width: 12px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #CBD5E1;
    min-height: 24px;
    border-radius: 5px;
    margin: 2px;
}
QScrollBar::handle:vertical:hover {
    background: #94A3B8;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QScrollBar:horizontal {
    background: #F8FAFC;
    height: 12px;
    margin: 0;
}
QScrollBar::handle:horizontal {
    background: #CBD5E1;
    min-width: 24px;
    border-radius: 5px;
    margin: 2px;
}
QScrollBar::handle:horizontal:hover {
    background: #94A3B8;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0px;
}
"""


def apply_light_theme(app):
    """アプリケーション全体に常にライトモードを強制適用する"""
    if app is None:
        return
    # Qt 6.5+ のシステムカラースキーム自動追従をライトモードに固定
    try:
        hints = app.styleHints()
        if hasattr(hints, "setColorScheme") and hasattr(Qt, "ColorScheme"):
            hints.setColorScheme(Qt.ColorScheme.Light)
    except Exception:
        pass

    app.setStyle(ToolTipDelayStyle())
    app.setPalette(create_light_palette())
    app.setStyleSheet(LIGHT_STYLESHEET)
