import qtawesome as qta
from PyQt6.QtCore import Qt, QRectF, QPointF, QSize
from PyQt6.QtGui import QColor, QPainter, QPen, QBrush, QPolygonF, QFont, QPixmap
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QListWidget, QListWidgetItem, QStackedWidget, QScrollArea,
    QWidget, QFrame, QGridLayout, QSizePolicy
)

from theme import (
    LIGHT_ACCENT_COLOR, LIGHT_BORDER_COLOR, LIGHT_TEXT_COLOR,
    NODE_DEFAULT_COLORS, NODE_DEFAULT_LINE_COLORS
)


class ShapePreviewWidget(QWidget):
    """図形の種類プレビュー（アプリ本体の色・形と統一、解説パネル・ヘルプで共通利用）"""

    def __init__(self, shape_type: str, width: int = 88, height: int = 52, parent=None):
        super().__init__(parent)
        self.shape_type = shape_type
        self.setFixedSize(width, height)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        cx, cy = self.width() / 2.0, self.height() / 2.0
        w = self.width() * 0.76
        h = self.height() * 0.64
        hw, hh = w / 2.0, h / 2.0

        fill_hex = NODE_DEFAULT_COLORS.get(self.shape_type)
        stroke_hex = NODE_DEFAULT_LINE_COLORS.get(self.shape_type, LIGHT_BORDER_COLOR)

        if self.shape_type == "text":
            pen = QPen(QColor("#94A3B8"), 1.2, Qt.PenStyle.DashLine)
            painter.setPen(pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(QRectF(cx - hw, cy - hh + 2, w, max(12.0, h - 4)), 3, 3)
            painter.setPen(QColor(LIGHT_TEXT_COLOR))
            font_pt = 9 if self.width() < 60 else 10
            f = QFont("Meiryo", font_pt, QFont.Weight.Bold)
            painter.setFont(f)
            painter.drawText(QRectF(0, 0, self.width(), self.height()), Qt.AlignmentFlag.AlignCenter, "ABC")
            return

        painter.setBrush(QBrush(QColor(fill_hex)))
        pen = QPen(QColor(stroke_hex), 1.6 if self.width() < 60 else 1.8)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)

        if self.shape_type == "process":
            painter.drawRoundedRect(QRectF(cx - hw, cy - hh, w, h), 4, 4)
        elif self.shape_type == "decision":
            dh = self.height() * 0.38
            dw = self.width() * 0.40
            poly = QPolygonF([
                QPointF(cx, cy - dh),
                QPointF(cx + dw, cy),
                QPointF(cx, cy + dh),
                QPointF(cx - dw, cy),
            ])
            painter.drawPolygon(poly)
        elif self.shape_type == "data":
            skew = min(h * 0.4, w * 0.22)
            poly = QPolygonF([
                QPointF(cx - hw + skew / 2.0, cy - hh),
                QPointF(cx + hw + skew / 2.0, cy - hh),
                QPointF(cx + hw - skew / 2.0, cy + hh),
                QPointF(cx - hw - skew / 2.0, cy + hh),
            ])
            painter.drawPolygon(poly)
        elif self.shape_type == "terminal":
            painter.drawRoundedRect(QRectF(cx - hw, cy - hh, w, h), hh, hh)


class _BranchDiagramWidget(QWidget):
    """ひし形（分岐）の角から線が出る様子を示すミニ図解"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(140)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        w, h = self.width(), self.height()
        # 背景
        painter.setPen(QPen(QColor("#E2E8F0"), 1))
        painter.setBrush(QBrush(QColor("#F8FAFC")))
        painter.drawRoundedRect(QRectF(0.5, 0.5, w - 1, h - 1), 8, 8)

        # 左側: 下＋右の2分岐（一般的）
        self._draw_example(painter, w * 0.27, 46, "下＋右の2分岐", mode="down_right")
        # 区切り線
        painter.setPen(QPen(QColor("#CBD5E1"), 1, Qt.PenStyle.DashLine))
        painter.drawLine(QPointF(w * 0.5, 16), QPointF(w * 0.5, h - 16))
        # 右側: 左＋右の2分岐（左右対称）
        self._draw_example(painter, w * 0.73, 46, "左＋右の2分岐", mode="left_right")

    def _draw_arrowhead(self, painter, x, y, direction):
        s = 5.5
        if direction == "down":
            poly = QPolygonF([QPointF(x, y), QPointF(x - s, y - s * 1.4), QPointF(x + s, y - s * 1.4)])
        else:
            poly = QPolygonF([QPointF(x, y), QPointF(x - s * 1.4, y - s), QPointF(x - s * 1.4, y + s)])
        painter.setBrush(QBrush(QColor("#334155")))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(poly)

    def _draw_example(self, painter, cx, cy, caption, mode):
        dw, dh = 30.0, 20.0
        # 配線（角から出す）
        line_pen = QPen(QColor("#334155"), 1.6)
        painter.setPen(line_pen)

        if mode == "down_right":
            # 下の角 → 下の箱
            painter.drawLine(QPointF(cx, cy + dh), QPointF(cx, cy + dh + 26))
            self._draw_arrowhead(painter, cx, cy + dh + 28, "down")
            # 右の角 → 右の箱（L字）
            painter.drawLine(QPointF(cx + dw, cy), QPointF(cx + dw + 38, cy))
            painter.drawLine(QPointF(cx + dw + 38, cy), QPointF(cx + dw + 38, cy + dh + 26))
            self._draw_arrowhead(painter, cx + dw + 38, cy + dh + 28, "down")

            # 箱
            painter.setBrush(QBrush(QColor(NODE_DEFAULT_COLORS["process"])))
            painter.setPen(QPen(QColor(NODE_DEFAULT_LINE_COLORS["process"]), 1.4))
            painter.drawRoundedRect(QRectF(cx - 24, cy + dh + 28, 48, 22), 3, 3)
            painter.drawRoundedRect(QRectF(cx + dw + 14, cy + dh + 28, 48, 22), 3, 3)

            # ラベル
            painter.setPen(QColor("#475569"))
            painter.setFont(QFont("Meiryo", 8, QFont.Weight.Bold))
            painter.drawText(QRectF(cx - 32, cy + dh + 5, 28, 16), Qt.AlignmentFlag.AlignRight, "はい")
            painter.drawText(QRectF(cx + dw + 4, cy - 16, 40, 16), Qt.AlignmentFlag.AlignLeft, "いいえ")
        else:
            # 左の角 → 左の箱（L字）
            painter.drawLine(QPointF(cx - dw, cy), QPointF(cx - dw - 28, cy))
            painter.drawLine(QPointF(cx - dw - 28, cy), QPointF(cx - dw - 28, cy + dh + 26))
            self._draw_arrowhead(painter, cx - dw - 28, cy + dh + 28, "down")
            # 右の角 → 右の箱（L字）
            painter.drawLine(QPointF(cx + dw, cy), QPointF(cx + dw + 28, cy))
            painter.drawLine(QPointF(cx + dw + 28, cy), QPointF(cx + dw + 28, cy + dh + 26))
            self._draw_arrowhead(painter, cx + dw + 28, cy + dh + 28, "down")

            # 箱
            painter.setBrush(QBrush(QColor(NODE_DEFAULT_COLORS["process"])))
            painter.setPen(QPen(QColor(NODE_DEFAULT_LINE_COLORS["process"]), 1.4))
            painter.drawRoundedRect(QRectF(cx - dw - 52, cy + dh + 28, 48, 22), 3, 3)
            painter.drawRoundedRect(QRectF(cx + dw + 4, cy + dh + 28, 48, 22), 3, 3)

            # ラベル
            painter.setPen(QColor("#475569"))
            painter.setFont(QFont("Meiryo", 8, QFont.Weight.Bold))
            painter.drawText(QRectF(cx - dw - 30, cy - 16, 28, 16), Qt.AlignmentFlag.AlignCenter, "はい")
            painter.drawText(QRectF(cx + dw + 2, cy - 16, 40, 16), Qt.AlignmentFlag.AlignCenter, "いいえ")

        # ひし形本体
        painter.setBrush(QBrush(QColor(NODE_DEFAULT_COLORS["decision"])))
        painter.setPen(QPen(QColor(NODE_DEFAULT_LINE_COLORS["decision"]), 1.8))
        poly = QPolygonF([
            QPointF(cx, cy - dh),
            QPointF(cx + dw, cy),
            QPointF(cx, cy + dh),
            QPointF(cx - dw, cy),
        ])
        painter.drawPolygon(poly)

        painter.setPen(QColor(LIGHT_TEXT_COLOR))
        painter.setFont(QFont("Meiryo", 8, QFont.Weight.Bold))
        painter.drawText(QRectF(cx - dw, cy - dh, dw * 2, dh * 2), Qt.AlignmentFlag.AlignCenter, "分岐")

        # 角の強調ドット
        painter.setBrush(QBrush(QColor(LIGHT_ACCENT_COLOR)))
        painter.setPen(QPen(Qt.GlobalColor.white, 1))
        if mode == "down_right":
            painter.drawEllipse(QPointF(cx, cy + dh), 3.2, 3.2)
            painter.drawEllipse(QPointF(cx + dw, cy), 3.2, 3.2)
        else:
            painter.drawEllipse(QPointF(cx - dw, cy), 3.2, 3.2)
            painter.drawEllipse(QPointF(cx + dw, cy), 3.2, 3.2)

        # キャプション
        painter.setPen(QColor("#334155"))
        painter.setFont(QFont("Meiryo", 8))
        painter.drawText(QRectF(cx - 80, self.height() - 26, 160, 18), Qt.AlignmentFlag.AlignCenter, caption)


class HelpDialog(QDialog):
    """見やすく整理されたライトモード専用の使い方ガイドダイアログ"""

    def __init__(self, parent=None, app_version: str = ""):
        super().__init__(parent)
        self.app_version = app_version
        self.setWindowTitle("使い方ガイド - FlowchartCreationMiya")
        self.resize(800, 600)
        self.setMinimumSize(680, 480)
        self.setStyleSheet(
            """
            QDialog {
                background-color: #F8FAFC;
                color: #1E293B;
                font-family: 'Segoe UI', 'Meiryo', sans-serif;
            }
            QListWidget#HelpNav {
                background-color: #FFFFFF;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
                padding: 6px;
                outline: none;
            }
            QListWidget#HelpNav::item {
                padding: 10px 12px;
                margin-bottom: 3px;
                border-radius: 6px;
                color: #334155;
                font-size: 13px;
                font-weight: 500;
            }
            QListWidget#HelpNav::item:hover {
                background-color: #F1F5F9;
                color: #0F172A;
            }
            QListWidget#HelpNav::item:selected {
                background-color: #EFF6FF;
                color: #1D4ED8;
                font-weight: bold;
            }
            QScrollArea {
                background: transparent;
                border: none;
            }
            QFrame#HelpCard {
                background-color: #FFFFFF;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
            }
            QFrame#TipBanner {
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 8px;
            }
            """
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        root.addWidget(self._build_header())

        # 中央エリア（左ナビ + 右ページ）
        body = QWidget()
        body_layout = QHBoxLayout(body)
        body_layout.setContentsMargins(16, 16, 16, 12)
        body_layout.setSpacing(14)

        self.nav_list = QListWidget()
        self.nav_list.setObjectName("HelpNav")
        self.nav_list.setFixedWidth(186)
        self.nav_list.setIconSize(QSize(16, 16))
        self.nav_list.setSpacing(2)

        self.stack = QStackedWidget()

        self._nav_icons_normal = []
        self._nav_icons_active = []
        pages = [
            ("基本操作", "fa5s.mouse-pointer", self._build_basic_page()),
            ("図形の種類", "fa5s.shapes", self._build_shapes_page()),
            ("線のつなぎ方", "fa5s.project-diagram", self._build_edges_page()),
            ("便利機能・出力", "fa5s.file-export", self._build_features_page()),
            ("ショートカット", "fa5s.keyboard", self._build_shortcuts_page()),
        ]
        for label, icon_name, widget in pages:
            ic_norm = qta.icon(icon_name, color="#475569")
            ic_act = qta.icon(icon_name, color="#1D4ED8")
            self._nav_icons_normal.append(ic_norm)
            self._nav_icons_active.append(ic_act)
            item = QListWidgetItem(ic_norm, label)
            self.nav_list.addItem(item)
            self.stack.addWidget(widget)

        self.nav_list.currentRowChanged.connect(self._on_nav_changed)
        self.nav_list.setCurrentRow(0)

        body_layout.addWidget(self.nav_list)
        body_layout.addWidget(self.stack, 1)
        root.addWidget(body, 1)

        root.addWidget(self._build_footer())

    def _on_nav_changed(self, row: int):
        if 0 <= row < self.stack.count():
            self.stack.setCurrentIndex(row)
        # 事前キャッシュしたアイコンで高速に切り替え
        for i in range(self.nav_list.count()):
            ic = self._nav_icons_active[i] if i == row else self._nav_icons_normal[i]
            self.nav_list.item(i).setIcon(ic)

    def _build_header(self) -> QWidget:
        header = QFrame()
        header.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border-bottom: 1px solid #E2E8F0; }"
        )
        layout = QHBoxLayout(header)
        layout.setContentsMargins(20, 14, 20, 14)
        layout.setSpacing(12)

        icon_box = QLabel()
        icon_box.setFixedSize(40, 40)
        icon_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_box.setPixmap(qta.icon("fa5s.book-open", color="#2563EB").pixmap(22, 22))
        icon_box.setStyleSheet(
            "background-color: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 10px;"
        )
        layout.addWidget(icon_box)

        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        title = QLabel("使い方ガイド")
        title.setStyleSheet("font-size: 17px; font-weight: bold; color: #0F172A; border: none;")
        subtitle = QLabel("フローチャート作成の基本から便利な出力機能までをまとめました")
        subtitle.setStyleSheet("font-size: 12px; color: #64748B; border: none;")
        title_col.addWidget(title)
        title_col.addWidget(subtitle)
        layout.addLayout(title_col, 1)

        if self.app_version:
            badge = QLabel(self.app_version)
            badge.setStyleSheet(
                "background-color: #F1F5F9; color: #475569; border: 1px solid #CBD5E1; "
                "border-radius: 11px; padding: 3px 10px; font-size: 11px; font-weight: bold;"
            )
            layout.addWidget(badge)

        return header

    def _build_footer(self) -> QWidget:
        footer = QFrame()
        footer.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border-top: 1px solid #E2E8F0; }"
        )
        layout = QHBoxLayout(footer)
        layout.setContentsMargins(20, 10, 20, 10)

        hint_icon = QLabel()
        hint_icon.setPixmap(qta.icon("fa5s.lightbulb", color="#D97706").pixmap(14, 14))
        hint_icon.setStyleSheet("border: none;")
        hint = QLabel("図形・線・空白部分を右クリックすると、よく使う操作を素早く呼び出せます。")
        hint.setStyleSheet("font-size: 12px; color: #475569; border: none;")
        layout.addWidget(hint_icon)
        layout.addWidget(hint)
        layout.addStretch()

        close_btn = QPushButton("閉じる")
        close_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        close_btn.setStyleSheet(
            "QPushButton {"
            "  background-color: #2563EB; color: #FFFFFF; border: none;"
            "  border-radius: 6px; padding: 7px 24px; font-size: 13px; font-weight: bold;"
            "}"
            "QPushButton:hover { background-color: #1D4ED8; }"
            "QPushButton:pressed { background-color: #1E40AF; }"
        )
        close_btn.clicked.connect(self.accept)
        layout.addWidget(close_btn)
        return footer

    def _make_scroll_page(self, title: str, lead: str):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        container = QWidget()
        container.setStyleSheet("background-color: #F8FAFC;")
        layout = QVBoxLayout(container)
        layout.setContentsMargins(4, 0, 8, 8)
        layout.setSpacing(10)

        heading = QLabel(title)
        heading.setStyleSheet("font-size: 16px; font-weight: bold; color: #0F172A;")
        desc = QLabel(lead)
        desc.setWordWrap(True)
        desc.setStyleSheet("font-size: 12px; color: #64748B; margin-bottom: 4px;")
        layout.addWidget(heading)
        layout.addWidget(desc)

        scroll.setWidget(container)
        return scroll, layout

    def _make_step_card(self, step_no: str, title: str, body: str, badge_bg="#EFF6FF", badge_fg="#1D4ED8"):
        card = QFrame()
        card.setObjectName("HelpCard")
        row = QHBoxLayout(card)
        row.setContentsMargins(14, 12, 14, 12)
        row.setSpacing(12)

        badge = QLabel(step_no)
        badge.setFixedSize(28, 28)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setStyleSheet(
            f"background-color: {badge_bg}; color: {badge_fg}; "
            "border-radius: 14px; font-size: 13px; font-weight: bold;"
        )
        row.addWidget(badge, 0, Qt.AlignmentFlag.AlignTop)

        col = QVBoxLayout()
        col.setSpacing(3)
        t = QLabel(title)
        t.setStyleSheet("font-size: 13px; font-weight: bold; color: #1E293B; border: none;")
        b = QLabel(f"<div style='line-height: 145%;'>{body}</div>")
        b.setWordWrap(True)
        b.setTextFormat(Qt.TextFormat.RichText)
        b.setStyleSheet("font-size: 12px; color: #475569; border: none;")
        col.addWidget(t)
        col.addWidget(b)
        row.addLayout(col, 1)
        return card

    def _make_info_card(self, icon_name: str, icon_color: str, title: str, body: str):
        card = QFrame()
        card.setObjectName("HelpCard")
        row = QHBoxLayout(card)
        row.setContentsMargins(14, 12, 14, 12)
        row.setSpacing(12)

        ic = QLabel()
        ic.setFixedSize(32, 32)
        ic.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ic.setPixmap(qta.icon(icon_name, color=icon_color).pixmap(16, 16))
        ic.setStyleSheet(
            "background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 8px;"
        )
        row.addWidget(ic, 0, Qt.AlignmentFlag.AlignTop)

        col = QVBoxLayout()
        col.setSpacing(3)
        t = QLabel(title)
        t.setStyleSheet("font-size: 13px; font-weight: bold; color: #1E293B; border: none;")
        b = QLabel(f"<div style='line-height: 145%;'>{body}</div>")
        b.setWordWrap(True)
        b.setTextFormat(Qt.TextFormat.RichText)
        b.setStyleSheet("font-size: 12px; color: #475569; border: none;")
        col.addWidget(t)
        col.addWidget(b)
        row.addLayout(col, 1)
        return card

    def _make_tip_banner(self, text: str):
        banner = QFrame()
        banner.setObjectName("TipBanner")
        row = QHBoxLayout(banner)
        row.setContentsMargins(12, 10, 12, 10)
        row.setSpacing(8)
        ic = QLabel()
        ic.setPixmap(qta.icon("fa5s.info-circle", color="#2563EB").pixmap(15, 15))
        ic.setStyleSheet("border: none;")
        lbl = QLabel(text)
        lbl.setWordWrap(True)
        lbl.setStyleSheet("font-size: 12px; color: #1E3A8A; border: none;")
        row.addWidget(ic, 0, Qt.AlignmentFlag.AlignTop)
        row.addWidget(lbl, 1)
        return banner

    def _build_basic_page(self) -> QWidget:
        scroll, layout = self._make_scroll_page(
            "基本操作（はじめの一歩）",
            "はじめて使う場合でも、次のステップに沿って簡単にフローチャートを作成できます。",
        )

        layout.addWidget(self._make_step_card(
            "1",
            "図形を配置する",
            "上部のツールバー、または右側の「図形の解説」パネルから置きたい図形を選び、キャンバスをクリックします。<br>"
            "数字キー <b>1〜7</b> でもツールを素早く切り替えられます。",
        ))
        layout.addWidget(self._make_step_card(
            "2",
            "図形どうしを線でつなぐ",
            "「接続」ツール（キー <b>7</b>）を選び、1つ目の図形 → 2つ目の図形の順にクリックします。<br>"
            "接続中はオレンジ色のガイド線が表示されます。<b>Esc</b> キーでいつでも選択ツールに戻れます。",
        ))
        layout.addWidget(self._make_step_card(
            "3",
            "文字を入力・編集する",
            "図形や線（矢印）を<b>ダブルクリック</b>すると入力画面が開きます。<br>"
            "複数行の入力にも対応しており、<b>Ctrl+Enter</b> ですぐに決定できます。",
        ))
        layout.addWidget(self._make_step_card(
            "4",
            "移動・大きさ変更・微調整",
            "・<b>移動</b>: 選択ツールで図形をドラッグ（複数選択でまとめて移動できます）<br>"
            "・<b>大きさ変更</b>: 図形選択時に出る四隅のハンドルをドラッグ、または書式ツールバーの幅・高さで指定<br>"
            "・<b>微調整</b>: 選択して矢印キー（<b>Shift+矢印</b> でさらに細かく移動）",
        ))
        layout.addWidget(self._make_step_card(
            "5",
            "画面のスクロールと拡大・縮小",
            "・<b>画面の移動</b>: マウスの中ボタンドラッグ、または <b>Space + 左ドラッグ</b><br>"
            "・<b>拡大・縮小</b>: <b>Ctrl + マウスホイール</b><br>"
            "・<b>全体表示 / 等倍</b>: <b>Ctrl+0</b> で図面全体を表示、<b>Ctrl+1</b> で 100% 表示",
        ))

        layout.addWidget(self._make_tip_banner(
            "誤操作したときは Ctrl+Z で元に戻せます（やり直しは Ctrl+Y）。"
        ))
        layout.addStretch()
        return scroll

    def _build_shapes_page(self) -> QWidget:
        scroll, layout = self._make_scroll_page(
            "図形の種類と使い分け",
            "フローチャートでよく使う5種類の図形を用意しています。画面右側の「図形の解説」パネルや上部ツールバーから選んで配置できます。",
        )

        shape_defs = [
            ("process", "処理", "2", "作業内容や処理手順を表します。もっとも基本となる四角形の図形です。"),
            ("decision", "分岐", "3", "条件によって「はい／いいえ」などが分かれる判断に使います。線はひし形の角から自動で分かれます。"),
            ("data", "データ", "4", "入力データ・出力結果・帳票やファイルなどの受け渡しを表します。"),
            ("terminal", "端子", "5", "フローチャートの「開始」と「終了」を表します。丸みのある角丸図形です。"),
            ("text", "テキスト", "6", "枠線のない注釈や見出しを自由に配置できます。補足説明に便利です。"),
        ]

        for stype, name, key_hint, desc in shape_defs:
            card = QFrame()
            card.setObjectName("HelpCard")
            row = QHBoxLayout(card)
            row.setContentsMargins(12, 10, 14, 10)
            row.setSpacing(12)

            preview = ShapePreviewWidget(stype)
            row.addWidget(preview)

            col = QVBoxLayout()
            col.setSpacing(4)
            head = QHBoxLayout()
            lbl_name = QLabel(name)
            lbl_name.setStyleSheet("font-size: 14px; font-weight: bold; color: #0F172A; border: none;")
            lbl_key = QLabel(f"キー {key_hint}")
            lbl_key.setStyleSheet(
                "background-color: #F1F5F9; color: #334155; border: 1px solid #CBD5E1; "
                "border-radius: 4px; padding: 1px 6px; font-size: 11px; font-weight: bold;"
            )
            head.addWidget(lbl_name)
            head.addWidget(lbl_key)
            head.addStretch()

            lbl_desc = QLabel(desc)
            lbl_desc.setWordWrap(True)
            lbl_desc.setStyleSheet("font-size: 12px; color: #475569; border: none;")

            col.addLayout(head)
            col.addWidget(lbl_desc)
            row.addLayout(col, 1)
            layout.addWidget(card)

        layout.addWidget(self._make_tip_banner(
            "図形を右クリックして「文字に合わせて大きさを調整」を選ぶと、文字量にぴったりのサイズへ自動調整できます。"
        ))
        layout.addStretch()
        return scroll

    def _build_edges_page(self) -> QWidget:
        scroll, layout = self._make_scroll_page(
            "線のつなぎ方・分岐のルール",
            "見やすいフローチャートを自動で作れるよう、ひし形（分岐）からの配線は一般的なルールに合わせて最適化されています。",
        )

        # 分岐の図解カード
        diag_card = QFrame()
        diag_card.setObjectName("HelpCard")
        diag_layout = QVBoxLayout(diag_card)
        diag_layout.setContentsMargins(14, 12, 14, 12)
        diag_layout.setSpacing(8)

        diag_title = QLabel("分岐（ひし形）の角からの自動接続")
        diag_title.setStyleSheet("font-size: 13px; font-weight: bold; color: #1E293B; border: none;")
        diag_desc = QLabel(
            "分岐図形から複数の線を出すと、斜めの辺の途中ではなく、上・下・左・右の角（頂点）から重ならないように自動で線が出ます。"
        )
        diag_desc.setWordWrap(True)
        diag_desc.setStyleSheet("font-size: 12px; color: #475569; border: none;")
        diag_layout.addWidget(diag_title)
        diag_layout.addWidget(diag_desc)
        diag_layout.addWidget(_BranchDiagramWidget())
        layout.addWidget(diag_card)

        layout.addWidget(self._make_info_card(
            "fa5s.route", "#2563EB",
            "直角配線と直線配線",
            "書式ツールバーの「ルート」で <b>直角</b> と <b>直線</b> を切り替えられます。<br>"
            "直線モードで線を選択すると中点ハンドルが表示され、ドラッグして自由に曲がり点を作れます（ハンドルをダブルクリックで削除）。",
        ))
        layout.addWidget(self._make_info_card(
            "fa5s.tag", "#059669",
            "「はい／いいえ」などの文字と位置調整",
            "線をダブルクリックすると分岐条件の文字を入力できます。<br>"
            "線上の文字ラベルはドラッグして見やすい位置へ自由に移動できます。",
        ))
        layout.addWidget(self._make_info_card(
            "fa5s.exchange-alt", "#D97706",
            "矢印の向き・反転・双方向接続の自動分離",
            "終端は「なし」「終端矢印」「始端矢印」「両矢印」から選べます。<br>"
            "線を右クリック →「矢印の向きを反転」で接続方向を入れ替えられます。同じ図形どうしを2本以上（往復など）でつないだ場合は、重ならないよう自動で平行に離して表示します。",
        ))

        layout.addStretch()
        return scroll

    def _build_features_page(self) -> QWidget:
        scroll, layout = self._make_scroll_page(
            "便利な機能・書き出し形式",
            "図面の整理から仕様書・CAD連携・画像出力まで、業務で役立つ機能を備えています。",
        )

        features = [
            ("fa5s.sitemap", "#2563EB", "自動階層整列（縦・横）",
             "「配置」メニューから実行できます。分岐やループを含む図面も、重なりなく綺麗に整列します。"),
            ("fa5s.object-group", "#7C3AED", "グループ化と整列・文字検索",
             "複数図形を <b>Ctrl+G</b> でグループ化（<b>Ctrl+Shift+G</b> で解除）。<b>Ctrl+F</b> の検索バーで図形と線の文字を連続検索できます。"),
            ("fa5s.history", "#2563EB", "最近使ったファイルと自動バックアップ",
             "「ファイル」→「最近使ったファイル」から過去の図面をすぐ開けます。作業中の変更は自動で一時バックアップされ、万一の強制終了後も次回起動時に復元できます。"),
            ("fa5s.sliders-h", "#059669", "書式の既定値保存",
             "お気に入りの色・フォント・線幅・ルートを設定し、ツールバーの「既定値として設定保存」を押すと次回起動時も引き継がれます。"),
            ("fa5s.print", "#334155", "印刷プレビュー・印刷（Ctrl+P）",
             "用紙サイズ・余白・拡大縮小率をリアルタイムで確認しながら印刷できます。選択範囲のみの印刷にも対応しています。"),
            ("fa5s.file-excel", "#16A34A", "Excel 仕様書の自動作成",
             "「ファイル」メニューから、フローの流れと分岐条件を表形式にまとめた Excel ファイル（.xlsx）を書き出せます。"),
            ("fa5s.drafting-compass", "#D97706", "CAD 連携（DXF / Jw_cad）",
             "直角配線・矢印・線種・色・レイヤーを保ったまま DXF 出力や、Jw_cad 用のクリップボードコピーができます。"),
            ("fa5s.exchange-alt", "#0891B2", "Draw.io 互換・ドラッグ＆ドロップ読込",
             "圧縮・非圧縮の Draw.io 形式（.xml / .drawio）の入出力に対応。プロジェクト（.json）や Draw.io ファイルを画面へドロップして開けます。"),
            ("fa5s.images", "#DB2777", "画像・文書・Mermaid 出力",
             "PNG / JPEG（高解像度）、SVG、PDF（ベクター形式）、Mermaid 形式（.md）へ書き出せます。"),
        ]

        for icon_name, color, title, body in features:
            layout.addWidget(self._make_info_card(icon_name, color, title, body))

        layout.addStretch()
        return scroll

    def _build_shortcuts_page(self) -> QWidget:
        scroll, layout = self._make_scroll_page(
            "キーボードショートカット一覧",
            "よく使う操作をキーボードで素早く実行できます。",
        )

        sections = [
            ("ツール切り替え", [
                ("1", "選択ツール"),
                ("2 / 3 / 4", "処理 / 分岐 / データ を配置"),
                ("5 / 6", "端子 / テキスト を配置"),
                ("7", "接続ツール（線でつなぐ）"),
                ("Esc", "選択ツールに戻る・操作を中止"),
            ]),
            ("編集・配置", [
                ("Ctrl + Z / Ctrl + Y", "元に戻す / やり直し"),
                ("Ctrl + C / Ctrl + V", "コピー / 貼り付け"),
                ("Ctrl + D", "選択中の図形を複製"),
                ("Ctrl + A", "すべて選択"),
                ("Ctrl + F", "図形・線の文字を検索（検索バーを開く）"),
                ("Ctrl + G / Ctrl + Shift + G", "グループ化 / グループ解除"),
                ("Delete / Backspace", "選択中の項目を削除"),
                ("矢印キー / Shift + 矢印キー", "図形の移動 / 細かい微調整"),
                ("Ctrl + Enter", "文字編集ダイアログを決定"),
            ]),
            ("表示・画面操作", [
                ("Ctrl + ホイール / + / -", "拡大・縮小"),
                ("Ctrl + 0", "図面全体を表示"),
                ("Ctrl + 1", "100% 表示に戻す"),
                ("Space + 左ドラッグ", "キャンバスをパン移動"),
                ("マウス中ボタンドラッグ", "キャンバスをパン移動"),
            ]),
            ("ファイル操作・ヘルプ", [
                ("Ctrl + N", "新規作成"),
                ("Ctrl + O", "ファイルを開く"),
                ("Ctrl + S / Ctrl + Shift + S", "上書き保存 / 名前を付けて保存"),
                ("Ctrl + P", "印刷プレビュー・印刷"),
                ("F1", "使い方ガイドを開く"),
            ]),
        ]

        for sec_title, items in sections:
            card = QFrame()
            card.setObjectName("HelpCard")
            vbox = QVBoxLayout(card)
            vbox.setContentsMargins(14, 10, 14, 12)
            vbox.setSpacing(6)

            st = QLabel(sec_title)
            st.setStyleSheet(
                "font-size: 13px; font-weight: bold; color: #1E3A8A; "
                "padding-bottom: 4px; border-bottom: 1px solid #E2E8F0;"
            )
            vbox.addWidget(st)

            grid = QGridLayout()
            grid.setHorizontalSpacing(16)
            grid.setVerticalSpacing(6)
            grid.setColumnStretch(1, 1)

            for row_idx, (keys, desc) in enumerate(items):
                k_lbl = QLabel(keys)
                k_lbl.setStyleSheet(
                    "background-color: #F1F5F9; color: #0F172A; "
                    "border: 1px solid #CBD5E1; border-bottom: 2px solid #94A3B8; "
                    "border-radius: 5px; padding: 3px 8px; "
                    "font-family: 'Consolas', 'Segoe UI', monospace; font-size: 11px; font-weight: bold;"
                )
                d_lbl = QLabel(desc)
                d_lbl.setStyleSheet("font-size: 12px; color: #334155; border: none;")
                grid.addWidget(k_lbl, row_idx, 0, Qt.AlignmentFlag.AlignLeft)
                grid.addWidget(d_lbl, row_idx, 1, Qt.AlignmentFlag.AlignVCenter)

            vbox.addLayout(grid)
            layout.addWidget(card)

        layout.addStretch()
        return scroll


class AboutDialog(QDialog):
    """アプリ本体と統一感のあるライトモード専用のバージョン情報ダイアログ"""

    def __init__(self, parent=None, app_version: str = "", icon_path: str = ""):
        super().__init__(parent)
        self.setWindowTitle("バージョン情報 - FlowchartCreationMiya")
        self.setFixedSize(460, 340)
        self.setStyleSheet(
            "QDialog { background-color: #F8FAFC; color: #1E293B; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ヘッダーカード
        hero = QFrame()
        hero.setStyleSheet("QFrame { background-color: #FFFFFF; border-bottom: 1px solid #E2E8F0; }")
        hero_layout = QHBoxLayout(hero)
        hero_layout.setContentsMargins(22, 20, 22, 18)
        hero_layout.setSpacing(14)

        icon_lbl = QLabel()
        icon_lbl.setFixedSize(56, 56)
        icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_lbl.setStyleSheet(
            "background-color: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 12px;"
        )
        pm = QPixmap(icon_path) if icon_path else QPixmap()
        if not pm.isNull():
            icon_lbl.setPixmap(pm.scaled(40, 40, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            icon_lbl.setPixmap(qta.icon("fa5s.project-diagram", color="#2563EB").pixmap(28, 28))
        hero_layout.addWidget(icon_lbl)

        title_col = QVBoxLayout()
        title_col.setSpacing(4)
        name_row = QHBoxLayout()
        lbl_name = QLabel("FlowchartCreationMiya")
        lbl_name.setStyleSheet("font-size: 18px; font-weight: bold; color: #0F172A; border: none;")
        name_row.addWidget(lbl_name)
        if app_version:
            lbl_ver = QLabel(app_version)
            lbl_ver.setStyleSheet(
                "background-color: #DBEAFE; color: #1D4ED8; border: 1px solid #93C5FD; "
                "border-radius: 10px; padding: 2px 9px; font-size: 11px; font-weight: bold;"
            )
            name_row.addWidget(lbl_ver)
        name_row.addStretch()

        lbl_sub = QLabel("直感的に使える Windows 向けフローチャート作成ツール")
        lbl_sub.setStyleSheet("font-size: 12px; color: #64748B; border: none;")
        title_col.addLayout(name_row)
        title_col.addWidget(lbl_sub)
        hero_layout.addLayout(title_col, 1)
        root.addWidget(hero)

        # 特徴リスト
        body = QWidget()
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(22, 16, 22, 16)
        body_layout.setSpacing(8)

        card = QFrame()
        card.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; }"
        )
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 12, 14, 12)
        card_layout.setSpacing(6)

        highlights = [
            "ひし形分岐の角自動接続・直角／直線配線・多重線分離に対応",
            "自動階層整列（縦・横）・グループ編集・文字検索バー搭載",
            "Excel 仕様書・Draw.io・DXF・Jw_cad・PDF・SVG・PNG 出力対応",
            "常に視認性の高いライトモード専用デザイン＆自動バックアップ",
        ]
        for text in highlights:
            row = QHBoxLayout()
            row.setSpacing(8)
            dot = QLabel()
            dot.setPixmap(qta.icon("fa5s.check-circle", color="#2563EB").pixmap(13, 13))
            dot.setStyleSheet("border: none;")
            lbl = QLabel(text)
            lbl.setStyleSheet("font-size: 12px; color: #334155; border: none;")
            row.addWidget(dot)
            row.addWidget(lbl, 1)
            card_layout.addLayout(row)

        body_layout.addWidget(card)
        body_layout.addStretch()
        root.addWidget(body, 1)

        # フッター
        footer = QFrame()
        footer.setStyleSheet("QFrame { background-color: #FFFFFF; border-top: 1px solid #E2E8F0; }")
        f_layout = QHBoxLayout(footer)
        f_layout.setContentsMargins(20, 10, 20, 10)
        f_layout.addStretch()
        btn_close = QPushButton("閉じる")
        btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_close.setStyleSheet(
            "QPushButton { background-color: #2563EB; color: #FFFFFF; border: none; "
            "border-radius: 6px; padding: 7px 24px; font-size: 13px; font-weight: bold; }"
            "QPushButton:hover { background-color: #1D4ED8; }"
        )
        btn_close.clicked.connect(self.accept)
        f_layout.addWidget(btn_close)
        root.addWidget(footer)
