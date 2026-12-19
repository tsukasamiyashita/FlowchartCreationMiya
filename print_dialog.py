from PyQt6.QtCore import Qt, QRectF, QMarginsF
from PyQt6.QtGui import QPainter, QPageSize, QPageLayout
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewWidget, QPrinterInfo
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QGroupBox, QRadioButton,
    QComboBox, QDoubleSpinBox, QPushButton, QLabel, QWidget, QMessageBox
)


class CustomPrintPreviewDialog(QDialog):
    """リアルタイム印刷プレビューおよび詳細印刷設定ダイアログ"""

    def __init__(self, main_window, has_selection=False):
        super().__init__(main_window)
        self.main_window = main_window
        self.setWindowTitle("印刷プレビューと設定")
        self.resize(1120, 760)
        self.printer = QPrinter(QPrinter.PrinterMode.HighResolution)

        settings_layout = QVBoxLayout()

        # プリンタ設定
        printer_group = QGroupBox("プリンタ")
        pr_layout = QVBoxLayout()
        self.printer_combo = QComboBox()
        printers = QPrinterInfo.availablePrinters()
        for p in printers:
            self.printer_combo.addItem(p.printerName(), p)
        if not printers:
            self.printer_combo.addItem("利用可能なプリンタがありません", None)
            self.printer_combo.setEnabled(False)
        else:
            default_printer = QPrinterInfo.defaultPrinter()
            if not default_printer.isNull():
                idx = self.printer_combo.findText(default_printer.printerName())
                if idx >= 0:
                    self.printer_combo.setCurrentIndex(idx)
        pr_layout.addWidget(self.printer_combo)
        printer_group.setLayout(pr_layout)
        settings_layout.addWidget(printer_group)

        # 用紙設定
        paper_group = QGroupBox("用紙設定")
        pp_layout = QVBoxLayout()
        h_size = QHBoxLayout()
        h_size.addWidget(QLabel("サイズ:"))
        self.paper_size_combo = QComboBox()
        for name, sz in [
            ("A4", QPageSize.PageSizeId.A4),
            ("A3", QPageSize.PageSizeId.A3),
            ("B5", QPageSize.PageSizeId.B5),
            ("B4", QPageSize.PageSizeId.B4),
            ("レター", QPageSize.PageSizeId.Letter),
        ]:
            self.paper_size_combo.addItem(name, sz)
        h_size.addWidget(self.paper_size_combo)
        pp_layout.addLayout(h_size)

        h_ori = QHBoxLayout()
        h_ori.addWidget(QLabel("向き:"))
        self.ori_portrait = QRadioButton("縦")
        self.ori_landscape = QRadioButton("横")
        self.ori_portrait.setChecked(True)
        h_ori.addWidget(self.ori_portrait)
        h_ori.addWidget(self.ori_landscape)
        pp_layout.addLayout(h_ori)

        h_margin = QHBoxLayout()
        h_margin.addWidget(QLabel("余白(mm):"))
        self.margin_spin = QDoubleSpinBox()
        self.margin_spin.setRange(0, 100)
        self.margin_spin.setValue(10.0)
        h_margin.addWidget(self.margin_spin)
        pp_layout.addLayout(h_margin)
        paper_group.setLayout(pp_layout)
        settings_layout.addWidget(paper_group)

        # 印刷範囲
        range_group = QGroupBox("印刷範囲")
        range_layout = QVBoxLayout()
        self.radio_all = QRadioButton("図面全体")
        self.radio_view = QRadioButton("現在の表示範囲")
        self.radio_sel = QRadioButton("選択した図形・線")
        self.radio_all.setChecked(True)
        self.radio_sel.setEnabled(has_selection)
        for r in (self.radio_all, self.radio_view, self.radio_sel):
            range_layout.addWidget(r)
        range_group.setLayout(range_layout)
        settings_layout.addWidget(range_group)

        # 拡大・縮小設定
        scale_group = QGroupBox("拡大・縮小設定")
        sc_layout = QVBoxLayout()
        self.radio_auto = QRadioButton("用紙に合わせて自動調整")
        self.radio_custom = QRadioButton("倍率指定(%)")
        self.radio_auto.setChecked(True)
        h_scale = QHBoxLayout()
        self.spin_scale = QDoubleSpinBox()
        self.spin_scale.setRange(10, 1000)
        self.spin_scale.setValue(100)
        self.spin_scale.setEnabled(False)
        h_scale.addWidget(self.radio_custom)
        h_scale.addWidget(self.spin_scale)
        sc_layout.addWidget(self.radio_auto)
        sc_layout.addLayout(h_scale)
        scale_group.setLayout(sc_layout)
        settings_layout.addWidget(scale_group)

        # 実行ボタン
        btn_layout = QVBoxLayout()
        self.btn_print = QPushButton("印刷を実行")
        self.btn_print.setEnabled(bool(printers))
        self.btn_print.setStyleSheet(
            "QPushButton { background-color: #2563EB; color: white; border: none; "
            "font-weight: bold; padding: 10px; border-radius: 5px; }"
            "QPushButton:hover { background-color: #1D4ED8; }"
        )
        self.btn_cancel = QPushButton("キャンセル")
        btn_layout.addSpacing(16)
        btn_layout.addWidget(self.btn_print)
        btn_layout.addWidget(self.btn_cancel)
        settings_layout.addLayout(btn_layout)
        settings_layout.addStretch()

        # 右側：プレビューズームバー＋プレビューウィジェット
        self.preview_widget = QPrintPreviewWidget(self.printer)
        self.preview_widget.paintRequested.connect(self.handle_paint_request)

        preview_toolbar = QHBoxLayout()
        btn_zoom_out = QPushButton("縮小")
        btn_zoom_in = QPushButton("拡大")
        btn_fit_page = QPushButton("ページ全体")
        btn_fit_width = QPushButton("幅に合わせる")
        btn_zoom_out.clicked.connect(self.preview_widget.zoomOut)
        btn_zoom_in.clicked.connect(self.preview_widget.zoomIn)
        btn_fit_page.clicked.connect(self.preview_widget.fitInView)
        btn_fit_width.clicked.connect(self.preview_widget.fitToWidth)
        preview_toolbar.addWidget(QLabel("プレビュー表示:"))
        preview_toolbar.addWidget(btn_zoom_out)
        preview_toolbar.addWidget(btn_zoom_in)
        preview_toolbar.addWidget(btn_fit_page)
        preview_toolbar.addWidget(btn_fit_width)
        preview_toolbar.addStretch()

        right_layout = QVBoxLayout()
        right_layout.addLayout(preview_toolbar)
        right_layout.addWidget(self.preview_widget, stretch=1)

        main_layout = QHBoxLayout(self)
        left_panel = QWidget()
        left_panel.setLayout(settings_layout)
        left_panel.setFixedWidth(290)
        main_layout.addWidget(left_panel)
        main_layout.addLayout(right_layout, stretch=1)

        # シグナル接続（ラジオボタンは ON になった時だけ再描画して2重描画を防止）
        self.radio_custom.toggled.connect(self.spin_scale.setEnabled)
        for w in (
            self.printer_combo,
            self.paper_size_combo,
            self.ori_portrait,
            self.ori_landscape,
            self.margin_spin,
            self.radio_all,
            self.radio_view,
            self.radio_sel,
            self.radio_auto,
            self.radio_custom,
            self.spin_scale,
        ):
            if isinstance(w, QComboBox):
                w.currentIndexChanged.connect(self.update_preview)
            elif isinstance(w, QRadioButton):
                w.toggled.connect(self._on_radio_toggled)
            elif isinstance(w, QDoubleSpinBox):
                w.valueChanged.connect(self.update_preview)

        self.btn_print.clicked.connect(self.do_print)
        self.btn_cancel.clicked.connect(self.reject)
        self.update_preview()

    def _on_radio_toggled(self, checked: bool):
        if checked:
            self.update_preview()

    def update_printer_settings(self):
        printer_info = self.printer_combo.currentData()
        if printer_info:
            self.printer.setPrinterName(printer_info.printerName())
        self.printer.setPageSize(QPageSize(self.paper_size_combo.currentData()))
        self.printer.setPageOrientation(
            QPageLayout.Orientation.Portrait
            if self.ori_portrait.isChecked()
            else QPageLayout.Orientation.Landscape
        )
        m = self.margin_spin.value()
        self.printer.setPageMargins(QMarginsF(m, m, m, m), QPageLayout.Unit.Millimeter)

    def update_preview(self):
        self.update_printer_settings()
        self.preview_widget.updatePreview()

    def do_print(self):
        self.update_printer_settings()
        dialog = QPrintDialog(self.printer, self)
        if dialog.exec() == QPrintDialog.DialogCode.Accepted:
            try:
                self.handle_paint_request(self.printer)
                self.accept()
            except Exception as e:
                box = QMessageBox(self)
                box.setIcon(QMessageBox.Icon.Critical)
                box.setWindowTitle("印刷エラー")
                box.setText(f"印刷処理に失敗しました:\n{e}")
                box.addButton("閉じる", QMessageBox.ButtonRole.AcceptRole)
                box.exec()

    def handle_paint_request(self, printer):
        scene = self.main_window.scene
        sel_items = list(scene.selectedItems())
        sel_only = self.radio_sel.isChecked()

        # 選択解除・装飾/プレビューアイテムの非表示を先に行ってから正しい描画範囲を取得する
        scene.clearSelection()
        hidden_items = scene.hide_transient_items()
        old_grid = scene.draw_grid
        scene.draw_grid = False

        try:
            if sel_only:
                sel_set = set(sel_items)

                def should_keep(it):
                    if it in sel_set:
                        return True
                    for c in it.childItems():
                        if should_keep(c):
                            return True
                    return False

                for item in scene.items():
                    if item.isVisible() and item.parentItem() is None and not should_keep(item):
                        item.hide()
                        hidden_items.append(item)

                print_rect = QRectF()
                for si in sel_items:
                    if si.scene() == scene:
                        print_rect = print_rect.united(si.sceneBoundingRect())
            elif self.radio_view.isChecked():
                print_rect = self.main_window.view.mapToScene(
                    self.main_window.view.viewport().rect()
                ).boundingRect()
            else:
                print_rect = scene.get_content_bounding_rect()

            if print_rect.isEmpty():
                return

            rect = QRectF(print_rect).adjusted(-10, -10, 10, 10)
            painter = QPainter(printer)
            if not painter.isActive():
                raise RuntimeError("プリンタの描画を開始できませんでした。プリンタの状態を確認してください。")
            try:
                painter.setRenderHint(QPainter.RenderHint.Antialiasing)
                page_rect = printer.pageRect(QPrinter.Unit.DevicePixel)
                painter.setClipRect(QRectF(page_rect))
                if self.radio_auto.isChecked():
                    scene.render(painter, QRectF(page_rect), rect, Qt.AspectRatioMode.KeepAspectRatio)
                else:
                    dpi_x = max(1, self.main_window.logicalDpiX())
                    sc = (self.spin_scale.value() / 100.0) * (printer.resolution() / dpi_x)
                    sw, sh = rect.width() * sc, rect.height() * sc
                    tx = page_rect.left() + (page_rect.width() - sw) / 2.0
                    ty = page_rect.top() + (page_rect.height() - sh) / 2.0
                    scene.render(painter, QRectF(tx, ty, sw, sh), rect, Qt.AspectRatioMode.KeepAspectRatio)
            finally:
                painter.end()
        finally:
            scene.draw_grid = old_grid
            for item in hidden_items:
                try:
                    if item.scene() == scene:
                        item.show()
                except RuntimeError:
                    pass
            for item in sel_items:
                try:
                    if item.scene() == scene:
                        item.setSelected(True)
                except RuntimeError:
                    pass
