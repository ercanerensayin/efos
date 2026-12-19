"""EFOS-Ofis Tablo ve Hesaplama Düzenleyici (.xlsx ve .csv) — B5 geliştirmeleriyle."""

from __future__ import annotations

from decimal import Decimal
import os
import re
from typing import Dict, List, Optional, Tuple

from PyQt6.QtCore import QStringListModel, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QBrush, QColor, QFont, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QColorDialog,
    QComboBox,
    QCompleter,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

from core.formula_engine import (
    FormulaEngine,
    SUPPORTED_FUNCTIONS,
    format_cell_coord,
    format_display_tr,
    index_to_col_letters,
    literal_value,
    to_number,
)
from core.sayi_tr import (
    DISPLAY_FORMATS,
    format_cell_display,
    format_tr_number,
    parse_tr_decimal,
)
from core.text_tr import tr_fold, tr_matches
from core.xlsx_engine import (
    CellData,
    SheetData,
    load_csv,
    load_xlsx,
    lossy_parts,
    mark_saved,
    save_csv,
    save_xlsx,
)
from ui.icons import is_dark, tool_button
from ui.save_guard import confirm_lossy_overwrite


FORMULA_ERROR_HINTS: Dict[str, str] = {
    "#SAYI/0!": "Sıfıra bölme hatası: Bölen hücre boş veya 0. EĞERHATA(formül; 0) ile koruyabilirsiniz.",
    "#DEĞER!": "Değer türü hatası: Sayı beklenen yerde metin veya geçersiz argüman kullanılmış.",
    "#AD?": "Tanınmayan ad/fonksiyon: Fonksiyon adını veya hücre aralığını kontrol edin (örn. TOPLA, DÜŞEYARA).",
    "#BAŞV!": "Geçersiz hücre başvurusu: Referans sayfa sınırları dışında veya silinmiş bir hücreye bakıyor.",
    "#YOK": "Değer bulunamadı: DÜŞEYARA / KAÇINCI aranan değeri tabloda bulamadı.",
    "#SAYI!": "Sayısal hata: Hesaplama geçersiz sayı üretti (örn. negatif sayının karekökü veya geçersiz tarih).",
    "#DÖNGÜ!": "Döngüsel başvuru: Formül doğrudan veya dolaylı olarak kendi hücresine başvuruyor.",
    "#HATA!": "Formül söz dizimi hatası: Parantezleri ve ayırıcıları (;) kontrol edin.",
}

FORMULA_SIGNATURES: Dict[str, str] = {
    "TOPLA": "TOPLA(sayı1; [sayı2]; …) — Seçili hücre veya aralığın toplamını alır",
    "ORTALAMA": "ORTALAMA(aralık) — Sayısal hücrelerin aritmetik ortalamasını alır",
    "MİN": "MİN(aralık) — En küçük sayısal değeri döndürür",
    "MAK": "MAK(aralık) — En büyük sayısal değeri döndürür",
    "SAY": "SAY(aralık) — Sayı içeren hücre sayısını döndürür",
    "BAĞ_DEĞ_DOLU_SAY": "BAĞ_DEĞ_DOLU_SAY(aralık) — Boş olmayan hücreleri sayar",
    "BOŞLUKSAY": "BOŞLUKSAY(aralık) — Boş hücreleri sayar",
    "EĞER": "EĞER(koşul; doğruysa; yanlışsa) — Koşula göre değer seçer",
    "EĞERHATA": "EĞERHATA(değer; hata_durumunda) — Hata olursa yedek değer döndürür",
    "EĞERYOKSA": "EĞERYOKSA(değer; yoksa_değer) — #YOK hatasında yedek değer döndürür",
    "DÜŞEYARA": "DÜŞEYARA(aranan; tablo; sütun_no; 0) — İlk sütunda arayıp satırdan değer getirir",
    "YATAYARA": "YATAYARA(aranan; tablo; satır_no; 0) — İlk satırda arayıp sütundan değer getirir",
    "İNDİS": "İNDİS(tablo; satır; [sütun]) — Belirtilen konumdaki hücreyi döndürür",
    "KAÇINCI": "KAÇINCI(aranan; aralık; 0) — Değerin aralıktaki sıra numarasını döndürür",
    "YUVARLA": "YUVARLA(sayı; basamak) — Yarımı sıfırdan uzağa yuvarlar",
    "YUKARIYUVARLA": "YUKARIYUVARLA(sayı; basamak) — Sayıyı sıfırdan uzağa yuvarlar",
    "AŞAĞIYUVARLA": "AŞAĞIYUVARLA(sayı; basamak) — Sayıyı sıfıra doğru yuvarlar",
    "ETOPLA": "ETOPLA(aralık; ölçüt; [toplam_aralığı]) — Ölçüte uyanları toplar",
    "EĞERSAY": "EĞERSAY(aralık; ölçüt) — Ölçüte uyan hücreleri sayar",
    "EĞERORTALAMA": "EĞERORTALAMA(aralık; ölçüt; [ort_aralığı]) — Ölçüte uyanların ortalamasını alır",
    "TOPLA.ÇARPIM": "TOPLA.ÇARPIM(dizi1; dizi2) — Karşılıklı öğeleri çarpıp toplar",
    "BİRLEŞTİR": "BİRLEŞTİR(metin1; metin2; …) — Metinleri birleştirir",
    "UZUNLUK": "UZUNLUK(metin) — Metnin karakter sayısını verir",
    "SOLDAN": "SOLDAN(metin; sayı) — Soldan belirtilen sayıda karakter alır",
    "SAĞDAN": "SAĞDAN(metin; sayı) — Sağdan belirtilen sayıda karakter alır",
    "PARÇAAL": "PARÇAAL(metin; başlangıç; sayı) — Ortadan metin parçası alır",
    "BÜYÜKHARF": "BÜYÜKHARF(metin) — Türkçe kurallarla büyük harfe çevirir",
    "KÜÇÜKHARF": "KÜÇÜKHARF(metin) — Türkçe kurallarla küçük harfe çevirir",
    "KIRP": "KIRP(metin) — Fazla boşlukları temizler",
    "BUGÜN": "BUGÜN() — Günün tarihini döndürür",
    "ŞİMDİ": "ŞİMDİ() — Güncel tarih ve saati döndürür",
    "TARİH": "TARİH(yıl; ay; gün) — Tarih değeri oluşturur",
    "YIL": "YIL(tarih) — Tarihin yılını döndürür",
    "AY": "AY(tarih) — Tarihin ayını döndürür",
    "GÜN": "GÜN(tarih) — Tarihin gününü döndürür",
    "METNEÇEVİR": "METNEÇEVİR(değer; biçim) — Sayı/tarihi belirtilen biçimde metne çevirir",
    "SAYIYAÇEVİR": "SAYIYAÇEVİR(metin) — Metni sayıya dönüştürür",
}

_TOKEN_BEFORE_CURSOR_RE = re.compile(r"([A-Za-zÇĞİÖŞÜçğıöşü_][A-Za-zÇĞİÖŞÜçğıöşü0-9_.]*)$")


def formula_suggestions(formula_text: str, cursor_pos: Optional[int] = None) -> Tuple[str, List[str]]:
    """Formül metnindeki imleç öncesi önek için Türkçe duyarlı fonksiyon önerilerini döndürür."""
    if not formula_text or not formula_text.startswith("="):
        return "", []
    pos = len(formula_text) if cursor_pos is None else max(0, min(cursor_pos, len(formula_text)))
    left = formula_text[:pos]
    m = _TOKEN_BEFORE_CURSOR_RE.search(left)
    if not m:
        return "", []
    prefix = m.group(1)
    # Hücre başvurusu (ör. A1, B12) için fonksiyon önerisi açma
    if re.fullmatch(r"[A-Za-z]{1,3}\d+", prefix):
        return "", []
    pf = tr_fold(prefix)
    starts = []
    contains = []
    for fn in SUPPORTED_FUNCTIONS:
        fn_f = tr_fold(fn)
        if fn_f.startswith(pf):
            starts.append(fn)
        elif tr_matches(prefix, fn):
            contains.append(fn)
    return prefix, (starts + contains)[:12]


def _parse_selection_decimal(text: str) -> Optional[Decimal]:
    """Durum çubuğu Toplam/Ort./Sayım için ortak Türkçe sayı çözücüsü (core/sayi_tr.py)."""
    t = text.strip()
    if not t or t.startswith("#"):
        return None
    if t.endswith("%"):
        inner = parse_tr_decimal(t[:-1], extra_currencies=True)
        return inner / Decimal(100) if inner is not None else None
    if t.startswith("%"):
        inner = parse_tr_decimal(t[1:], extra_currencies=True)
        return inner / Decimal(100) if inner is not None else None
    return parse_tr_decimal(t, extra_currencies=True)


class _SingleSheetView(QTableWidget):
    """Tek bir çalışma sayfası ızgarası ve canlı formül yönetimi."""

    data_changed = pyqtSignal()
    selection_summary = pyqtSignal(str)
    active_cell_changed = pyqtSignal(int, int, str)

    def __init__(self, sheet: SheetData, parent: Optional[QWidget] = None) -> None:
        super().__init__(sheet.rows, sheet.cols, parent)
        self.sheet_name = sheet.name
        self.source_title = sheet.source_title
        self.cell_store: Dict[Tuple[int, int], CellData] = dict(sheet.cells)
        self._updating = False

        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.horizontalHeader().setHighlightSections(True)
        self.verticalHeader().setHighlightSections(True)
        self.verticalHeader().setDefaultSectionSize(26)
        self.horizontalHeader().setDefaultSectionSize(96)
        self.verticalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self._refresh_headers()
        self.engine = FormulaEngine(
            self._get_raw_value, lambda: (self.rowCount(), self.columnCount())
        )

        self.cellChanged.connect(self._on_cell_edited)
        self.currentCellChanged.connect(self._on_current_cell_changed)
        self.itemSelectionChanged.connect(self._on_selection_changed)

        self.recalculate_all()

    def _refresh_headers(self) -> None:
        col_labels = [index_to_col_letters(c) for c in range(self.columnCount())]
        self.setHorizontalHeaderLabels(col_labels)
        self.setVerticalHeaderLabels([str(r + 1) for r in range(self.rowCount())])

    def _get_raw_value(self, row: int, col: int) -> str:
        cd = self.cell_store.get((row, col))
        return cd.raw if cd else ""

    def get_cell_data(self, row: int, col: int) -> CellData:
        if (row, col) not in self.cell_store:
            self.cell_store[(row, col)] = CellData()
        return self.cell_store[(row, col)]

    def set_raw_value(self, row: int, col: int, raw_text: str) -> None:
        cd = self.get_cell_data(row, col)
        cd.raw = raw_text
        self.recalculate_all()
        self.data_changed.emit()

    def _on_cell_edited(self, row: int, col: int) -> None:
        if self._updating:
            return
        item = self.item(row, col)
        raw_text = item.text() if item else ""
        cd = self.get_cell_data(row, col)
        cd.raw = raw_text
        self.recalculate_all()
        self.data_changed.emit()
        self.active_cell_changed.emit(row, col, cd.raw)

    def _on_current_cell_changed(
        self, cur_row: int, cur_col: int, _prev_r: int, _prev_c: int
    ) -> None:
        if cur_row < 0 or cur_col < 0:
            return
        raw = self._get_raw_value(cur_row, cur_col)
        self.active_cell_changed.emit(cur_row, cur_col, raw)

    def _on_selection_changed(self) -> None:
        nums: List[Decimal] = []
        count_non_empty = 0
        for item in self.selectedItems():
            txt = item.text().strip()
            if txt:
                count_non_empty += 1
                n = _parse_selection_decimal(txt)
                if n is not None:
                    nums.append(n)
        if nums:
            total = sum(nums, Decimal(0))
            avg = total / Decimal(len(nums))
            self.selection_summary.emit(
                f"Sayım: {count_non_empty}  ·  Sayısal: {len(nums)}  ·  "
                f"Ortalama: {format_tr_number(avg, grouped=True)}  ·  "
                f"Toplam: {format_tr_number(total, grouped=True)}"
            )
        elif count_non_empty:
            self.selection_summary.emit(f"Sayım: {count_non_empty} dolu hücre")
        else:
            self.selection_summary.emit("Hazır")

    def recalculate_all(self) -> None:
        """Tüm hücreleri formül motoruyla yeniden hesaplar, görünüm biçimini ve hata ipuçlarını uygular."""
        self._updating = True
        try:
            for (r, c), cd in list(self.cell_store.items()):
                if r >= self.rowCount() or c >= self.columnCount():
                    continue
                if cd.raw.startswith("="):
                    value = self.engine.evaluate_cell(r, c)
                    display = format_display_tr(value)
                else:
                    # Yazılan değer olduğu gibi görünür (Excel gibi); ' öneki gizlenir
                    value = literal_value(cd.raw)
                    display = cd.raw[1:] if cd.raw.startswith("'") else cd.raw

                is_err = isinstance(display, str) and display in FORMULA_ERROR_HINTS
                if not is_err and cd.display_format:
                    display = format_cell_display(cd.raw, value, cd.display_format)

                numeric = (
                    (not isinstance(value, (str, bool)) and value is not None)
                    or cd.display_format in ("tl", "number", "percent")
                )
                item = self.item(r, c)
                if item is None:
                    item = QTableWidgetItem()
                    self.setItem(r, c, item)
                item.setText(display)
                item.setToolTip(FORMULA_ERROR_HINTS[display] if is_err else "")
                self._apply_cell_style(item, cd, is_numeric=numeric, is_error=is_err)
        finally:
            self._updating = False

    def _apply_cell_style(
        self,
        item: QTableWidgetItem,
        cd: CellData,
        is_numeric: bool,
        *,
        is_error: bool = False,
    ) -> None:
        font = QFont("Calibri", 10)
        font.setBold(cd.bold)
        font.setItalic(cd.italic)
        item.setFont(font)

        if cd.align == "left":
            item.setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        elif cd.align == "center":
            item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        elif cd.align == "right":
            item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        elif is_numeric:
            item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        else:
            item.setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        if cd.bg_color:
            item.setBackground(QBrush(QColor(cd.bg_color)))
        if is_error:
            item.setForeground(QBrush(QColor("#E06666" if is_dark() else "#C03232")))
        elif cd.fg_color:
            item.setForeground(QBrush(QColor(cd.fg_color)))
        else:
            item.setForeground(QBrush())

    def apply_style_to_selection(self, **kwargs) -> None:
        ranges = self.selectedRanges()
        if not ranges:
            r, c = self.currentRow(), self.currentColumn()
            if r < 0 or c < 0:
                return
            coords = [(r, c)]
        else:
            coords = [
                (r, c)
                for rng in ranges
                for r in range(rng.topRow(), rng.bottomRow() + 1)
                for c in range(rng.leftColumn(), rng.rightColumn() + 1)
            ]
        for r, c in coords:
            cd = self.get_cell_data(r, c)
            if kwargs.get("toggle_bold"):
                cd.bold = not cd.bold
            if kwargs.get("toggle_italic"):
                cd.italic = not cd.italic
            if "align" in kwargs:
                cd.align = kwargs["align"]
            if "bg_color" in kwargs:
                cd.bg_color = kwargs["bg_color"]
            if "fg_color" in kwargs:
                cd.fg_color = kwargs["fg_color"]
            if "display_format" in kwargs:
                cd.display_format = str(kwargs["display_format"] or "")
        self.recalculate_all()
        self._on_selection_changed()
        self.data_changed.emit()

    def autofit_columns(self) -> None:
        """Sütun genişliklerini içeriğe göre mantıklı sınırlarda (64–320 px) ayarlar."""
        self.resizeColumnsToContents()
        for c in range(self.columnCount()):
            w = self.columnWidth(c)
            self.setColumnWidth(c, max(64, min(w + 18, 320)))

    def add_row(self) -> None:
        self.insertRow(self.rowCount())
        self._refresh_headers()
        self.data_changed.emit()

    def add_column(self) -> None:
        self.insertColumn(self.columnCount())
        self._refresh_headers()
        self.data_changed.emit()

    def to_sheet_data(self) -> SheetData:
        clean_cells = {
            pos: cd
            for pos, cd in self.cell_store.items()
            # Dosyadan gelip silinen hücreler de gönderilir (dosyada da silinsin)
            if not cd.is_empty() or cd.was_loaded()
        }
        return SheetData(
            name=self.sheet_name,
            rows=self.rowCount(),
            cols=self.columnCount(),
            cells=clean_cells,
            source_title=self.source_title,
        )


class _ChartPanel(QWidget):
    """Sayfadaki grafikleri canlı veriyle gösteren yan panel (salt okunur)."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("chartPanel")
        self._models: List[object] = []
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 0, 0, 0)
        lay.setSpacing(6)
        self.header = QLabel("Grafikler")
        self.header.setObjectName("panelHeader")
        lay.addWidget(self.header)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.inner = QWidget()
        self.inner.setObjectName("chartInner")
        self.inner_lay = QVBoxLayout(self.inner)
        self.inner_lay.setContentsMargins(0, 0, 6, 0)
        self.inner_lay.setSpacing(10)
        self.scroll.setWidget(self.inner)
        lay.addWidget(self.scroll, 1)
        note = QLabel("Grafikler dosyada korunur; tablodaki değişiklikler anında yansır.")
        note.setObjectName("mutedLabel")
        note.setWordWrap(True)
        lay.addWidget(note)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self._render)

    def set_models(self, models: List[object]) -> None:
        self._models = models
        self.header.setText(f"Grafikler ({len(models)})")
        self._render()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._timer.start(120)

    def _render(self) -> None:
        from core.chart_engine import render_chart

        while self.inner_lay.count():
            it = self.inner_lay.takeAt(0)
            w = it.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        sb = self.scroll.verticalScrollBar().sizeHint().width()
        width = max(200, self.scroll.viewport().width() - sb - 10)
        height = int(width * 0.62)
        dpr = self.devicePixelRatioF() or 1.0

        for model in self._models:
            img = render_chart(model, int(width * dpr), int(height * dpr), dark=is_dark(), scale=dpr)
            pm = QPixmap.fromImage(img)
            pm.setDevicePixelRatio(dpr)
            lbl = QLabel()
            lbl.setObjectName("chartCard")
            lbl.setPixmap(pm)
            lbl.setToolTip(f"{getattr(model, 'title', '') or 'Grafik'} — {model.type_label()}")
            self.inner_lay.addWidget(lbl)
        self.inner_lay.addStretch(1)


class SpreadsheetEditorTab(QWidget):
    """Çoklu sayfa destekli .xlsx / .csv çalışma kitabı sekmesi."""

    modified_changed = pyqtSignal(bool)
    status_message = pyqtSignal(str)
    selection_stats_changed = pyqtSignal(str)

    def __init__(self, filepath: Optional[str] = None, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.filepath: Optional[str] = filepath
        self._is_modified: bool = False
        # Kaydederken temel alınacak orijinal .xlsx (biçimler, birleşik hücreler...)
        self._source_path: Optional[str] = None
        self._lossy_parts: list = []

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        layout.addWidget(self._build_toolbar())
        layout.addLayout(self._build_formula_bar())

        self.formula_hint_label = QLabel("")
        self.formula_hint_label.setObjectName("formulaHint")
        self.formula_hint_label.setVisible(False)
        layout.addWidget(self.formula_hint_label)

        self.sheet_tabs = QTabWidget()
        self.sheet_tabs.setTabPosition(QTabWidget.TabPosition.South)
        self.sheet_tabs.setTabsClosable(True)
        self.sheet_tabs.tabCloseRequested.connect(self._close_sheet)
        self.sheet_tabs.currentChanged.connect(lambda _i: self._refresh_charts())

        # Grafik paneli (dosyadaki grafikler, canlı veriyle)
        self._chart_xml: Dict[str, bytes] = {}
        self._sheet_chart_paths: Dict[str, List[str]] = {}
        self._accents: List[str] = []
        self.chart_panel = _ChartPanel()
        self.chart_panel.setVisible(False)
        self._chart_timer = QTimer(self)
        self._chart_timer.setSingleShot(True)
        self._chart_timer.timeout.connect(self._refresh_charts)
        self._split = QSplitter(Qt.Orientation.Horizontal)
        self._split.addWidget(self.sheet_tabs)
        self._split.addWidget(self.chart_panel)
        self._split.setStretchFactor(0, 3)
        self._split.setStretchFactor(1, 2)
        layout.addWidget(self._split, 1)

        footer = QHBoxLayout()
        self.summary_label = QLabel("Hazır")
        footer.addWidget(self.summary_label)
        footer.addStretch(1)
        layout.addLayout(footer)

        if filepath and os.path.exists(filepath):
            self.load_file(filepath)
        else:
            self._add_sheet_widget(SheetData(name="Sayfa1"))

    @property
    def is_modified(self) -> bool:
        return self._is_modified

    def display_title(self) -> str:
        base = (
            os.path.basename(self.filepath)
            if self.filepath
            else getattr(self, "_template_title", None) or "Yeni Tablo.xlsx"
        )
        return f"{base}{'*' if self._is_modified else ''}"

    def detach_as_template_copy(self, template_path: str) -> None:
        """Şablondan açılan tabloyu orijinalinden koparır (kaydederken yeni ad ister)."""
        stem = os.path.splitext(os.path.basename(template_path))[0]
        ext = os.path.splitext(template_path)[1].lower() or ".xlsx"
        self.filepath = None
        self._template_title = f"{stem} (Yeni){ext}"
        self._is_modified = True
        self.modified_changed.emit(True)
        self.status_message.emit(f"Şablondan yeni tablo açıldı: {os.path.basename(template_path)}")

    def _current_sheet(self) -> Optional[_SingleSheetView]:
        w = self.sheet_tabs.currentWidget()
        return w if isinstance(w, _SingleSheetView) else None

    def _build_toolbar(self) -> QToolBar:
        tb = QToolBar()
        tb.setMovable(False)

        tb.addWidget(tool_button("Kalın", "bold", "Seçili hücreleri kalın yap",
                                 lambda: self._style_sel(toggle_bold=True)))
        tb.addWidget(tool_button("İtalik", "italic", "Seçili hücreleri italik yap",
                                 lambda: self._style_sel(toggle_italic=True)))
        tb.addSeparator()
        for label, icon_name, align in [("Sola hizala", "align-left", "left"), ("Ortala", "align-center", "center"),
                                        ("Sağa hizala", "align-right", "right")]:
            tb.addWidget(tool_button(label, icon_name, label, lambda _=False, a=align: self._style_sel(align=a)))
        tb.addWidget(tool_button("Dolgu rengi", "paint-bucket", "Hücre dolgu rengi", self._pick_bg_color))
        tb.addWidget(tool_button("Yazı rengi", "baseline", "Hücre yazı rengi", self._pick_fg_color))
        tb.addSeparator()

        # B5: Ham değeri bozmayan sayı biçimi galerisi
        fmt_lbl = QLabel("Biçim:")
        fmt_lbl.setObjectName("mutedLabel")
        tb.addWidget(fmt_lbl)
        self.format_combo = QComboBox()
        self.format_combo.setMinimumWidth(145)
        self.format_combo.setToolTip("Seçili hücrelerin görünüm biçimini değiştirir (ham değer bozulmaz)")
        for key, label in DISPLAY_FORMATS:
            self.format_combo.addItem(label, key)
        self.format_combo.currentIndexChanged.connect(self._on_format_combo_changed)
        tb.addWidget(self.format_combo)

        tb.addSeparator()
        tb.addWidget(tool_button("Otomatik Toplam", "sigma", "Seçili hücrenin üstündeki sayıları TOPLA ile toplar",
                                 self._auto_sum, show_text=True))
        tb.addWidget(tool_button("Sığdır", "columns-3", "Sütun genişliklerini içeriğe göre sığdır",
                                 self.autofit_columns))
        tb.addSeparator()
        tb.addWidget(tool_button("Satır ekle", "between-horizontal-end", "Sona satır ekle",
                                 lambda: self._current_sheet() and self._current_sheet().add_row()))
        tb.addWidget(tool_button("Sütun ekle", "between-vertical-end", "Sona sütun ekle",
                                 lambda: self._current_sheet() and self._current_sheet().add_column()))
        tb.addWidget(tool_button("Yeni sayfa", "file-plus", "Yeni çalışma sayfası", self._new_sheet_dialog))
        tb.addWidget(tool_button("CSV aktar", "download", "Aktif sayfayı CSV olarak dışa aktar", self.export_csv))
        tb.addSeparator()
        self.chart_toggle = tool_button("Grafikler", "chart-column", "Sayfadaki grafikleri göster/gizle",
                                        checkable=True, show_text=True)
        self.chart_toggle.setChecked(True)
        self.chart_toggle.toggled.connect(lambda _on: self._refresh_charts())
        tb.addWidget(self.chart_toggle)

        return tb

    def _build_formula_bar(self) -> QHBoxLayout:
        row = QHBoxLayout()
        self.coord_label = QLabel("A1")
        self.coord_label.setMinimumWidth(52)
        self.coord_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.coord_label.setStyleSheet(
            "font-weight: bold; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4px;"
        )
        row.addWidget(self.coord_label)

        fx_label = QLabel("fx")
        fx_label.setStyleSheet("font-style: italic; font-weight: bold; padding: 0 4px;")
        row.addWidget(fx_label)

        self.formula_input = QLineEdit()
        self.formula_input.setPlaceholderText(
            "Değer veya formül (örn. =TOPLA(A1:A10), =YUVARLA(B2*1,18;2), =DÜŞEYARA(A2;D:E;2;0)). Metin için başa ' koyun."
        )
        self.formula_input.returnPressed.connect(self._commit_formula_bar)
        self.formula_input.textEdited.connect(self._on_formula_text_edited)

        # B5: Türkçe duyarlı formül otomatik tamamlama
        self._completer_model = QStringListModel(self)
        self.formula_completer = QCompleter(self._completer_model, self)
        self.formula_completer.setCompletionMode(QCompleter.CompletionMode.UnfilteredPopupCompletion)
        self.formula_completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.formula_completer.setWidget(self.formula_input)
        self.formula_completer.activated.connect(self._insert_formula_completion)
        row.addWidget(self.formula_input, 1)

        apply_btn = QPushButton("Uygula")
        apply_btn.setObjectName("primaryBtn")
        apply_btn.clicked.connect(self._commit_formula_bar)
        row.addWidget(apply_btn)
        return row

    def _on_formula_text_edited(self, text: str) -> None:
        prefix, matches = formula_suggestions(text, self.formula_input.cursorPosition())
        if prefix and matches:
            self._completer_model.setStringList(matches)
            self.formula_completer.complete()
            sig = FORMULA_SIGNATURES.get(matches[0])
            if sig:
                self._show_formula_hint(sig, is_error=False)
        else:
            popup = self.formula_completer.popup()
            if popup is not None:
                popup.hide()
            if text.startswith("="):
                # Açık parantezdeki fonksiyonun imza ipucunu göster
                m = re.search(r"([A-Za-zÇĞİÖŞÜçğıöşü_.]+)\([^()]*$", text[: self.formula_input.cursorPosition()])
                if m:
                    fn_up = m.group(1).replace("i", "İ").replace("ı", "I").upper()
                    sig = FORMULA_SIGNATURES.get(fn_up)
                    if sig:
                        self._show_formula_hint(sig, is_error=False)
                        return
            self._hide_formula_hint()

    def _insert_formula_completion(self, func_name: str) -> None:
        text = self.formula_input.text()
        pos = self.formula_input.cursorPosition()
        left = text[:pos]
        right = text[pos:]
        m = _TOKEN_BEFORE_CURSOR_RE.search(left)
        if not m:
            return
        start = m.start(1)
        inserted = f"{func_name}("
        new_text = left[:start] + inserted + right
        self.formula_input.setText(new_text)
        self.formula_input.setCursorPosition(start + len(inserted))
        sig = FORMULA_SIGNATURES.get(func_name)
        if sig:
            self._show_formula_hint(sig, is_error=False)

    def _show_formula_hint(self, text: str, *, is_error: bool = False) -> None:
        self.formula_hint_label.setText(text)
        self.formula_hint_label.setObjectName("formulaErrorHint" if is_error else "formulaHint")
        self.formula_hint_label.style().unpolish(self.formula_hint_label)
        self.formula_hint_label.style().polish(self.formula_hint_label)
        self.formula_hint_label.setVisible(True)

    def _hide_formula_hint(self) -> None:
        self.formula_hint_label.setText("")
        self.formula_hint_label.setVisible(False)

    def _add_sheet_widget(self, sheet: SheetData) -> _SingleSheetView:
        view = _SingleSheetView(sheet, self)
        view.data_changed.connect(self._mark_modified)
        view.data_changed.connect(lambda: self._chart_timer.start(300))
        view.selection_summary.connect(self._on_selection_summary)
        view.active_cell_changed.connect(self._on_active_cell)
        self.sheet_tabs.addTab(view, sheet.name)
        return view

    def _on_selection_summary(self, text: str) -> None:
        self.summary_label.setText(text)
        self.selection_stats_changed.emit(text)

    def _load_chart_parts(self, filepath: str) -> None:
        import zipfile

        from core.chart_engine import theme_accents_from_zip
        from core.xlsx_engine import sheet_charts

        self._chart_xml.clear()
        self._sheet_chart_paths = {}
        self._accents = []
        if not filepath.lower().endswith((".xlsx", ".xlsm")):
            return
        try:
            self._sheet_chart_paths = sheet_charts(filepath)
            with zipfile.ZipFile(filepath) as zf:
                self._accents = theme_accents_from_zip(zf)
                for paths in self._sheet_chart_paths.values():
                    for pth in paths:
                        self._chart_xml[pth] = zf.read(pth)
        except Exception:  # noqa: BLE001
            self._sheet_chart_paths = {}

    def _live_value(self, sheet_name: str, row: int, col: int):
        target = None
        low = sheet_name.lower()
        for idx in range(self.sheet_tabs.count()):
            w = self.sheet_tabs.widget(idx)
            if isinstance(w, _SingleSheetView) and (
                (w.source_title or "").lower() == low or w.sheet_name.lower() == low
            ):
                target = w
                break
        if target is None:
            return None
        r, c = row - 1, col - 1
        raw = target._get_raw_value(r, c)
        if not raw:
            return None
        if raw.startswith("="):
            val = target.engine.evaluate_cell(r, c)
            return None if isinstance(val, str) and val.startswith("#") else val
        return literal_value(raw)

    def _refresh_charts(self) -> None:
        sheet = self._current_sheet()
        paths = self._sheet_chart_paths.get(sheet.source_title, []) if sheet else []
        if not paths:
            self.chart_panel.setVisible(False)
            return
        from core.chart_engine import cell_resolver, parse_chart_xml

        resolver = cell_resolver(self._live_value, prefer=True)
        models = [parse_chart_xml(self._chart_xml[p], accents=self._accents, resolver=resolver)
                  for p in paths if p in self._chart_xml]
        self.chart_panel.setVisible(self.chart_toggle.isChecked())
        self.chart_panel.set_models(models)

    def _on_active_cell(self, row: int, col: int, raw: str) -> None:
        self.coord_label.setText(format_cell_coord(row, col))
        self.formula_input.setText(raw)
        sheet = self._current_sheet()
        if sheet is not None:
            cd = sheet.cell_store.get((row, col))
            fmt = cd.display_format if cd else ""
            idx = self.format_combo.findData(fmt)
            self.format_combo.blockSignals(True)
            self.format_combo.setCurrentIndex(idx if idx >= 0 else 0)
            self.format_combo.blockSignals(False)

            item = sheet.item(row, col)
            disp = item.text() if item else ""
            if disp in FORMULA_ERROR_HINTS:
                self._show_formula_hint(f"{disp} — {FORMULA_ERROR_HINTS[disp]}", is_error=True)
            else:
                self._hide_formula_hint()

    def _on_format_combo_changed(self, idx: int) -> None:
        key = self.format_combo.itemData(idx)
        self.apply_display_format(str(key or ""))

    def apply_display_format(self, fmt_key: str) -> None:
        """Seçili hücrelere ham değeri bozmayan görünüm biçimi uygular (B5)."""
        sheet = self._current_sheet()
        if not sheet:
            return
        sheet.apply_style_to_selection(display_format=fmt_key)
        idx = self.format_combo.findData(fmt_key)
        if idx >= 0:
            self.format_combo.blockSignals(True)
            self.format_combo.setCurrentIndex(idx)
            self.format_combo.blockSignals(False)

    def autofit_columns(self) -> None:
        sheet = self._current_sheet()
        if sheet:
            sheet.autofit_columns()
            self.status_message.emit("Sütun genişlikleri içeriğe sığdırıldı.")

    def _commit_formula_bar(self) -> None:
        sheet = self._current_sheet()
        if not sheet:
            return
        popup = self.formula_completer.popup()
        if popup is not None and popup.isVisible():
            popup.hide()
        r, c = sheet.currentRow(), sheet.currentColumn()
        if r < 0 or c < 0:
            r, c = 0, 0
        sheet.set_raw_value(r, c, self.formula_input.text())
        self._on_active_cell(r, c, self.formula_input.text())

    def _style_sel(self, **kwargs) -> None:
        sheet = self._current_sheet()
        if sheet:
            sheet.apply_style_to_selection(**kwargs)

    def _pick_bg_color(self) -> None:
        color = QColorDialog.getColor(QColor("#fef08a"), self, "Hücre Dolgu Rengi")
        if color.isValid():
            self._style_sel(bg_color=color.name())

    def _pick_fg_color(self) -> None:
        color = QColorDialog.getColor(QColor("#0f172a"), self, "Hücre Yazı Rengi")
        if color.isValid():
            self._style_sel(fg_color=color.name())

    def _auto_sum(self) -> None:
        sheet = self._current_sheet()
        if not sheet:
            return
        r, c = sheet.currentRow(), sheet.currentColumn()
        if r <= 0 or c < 0:
            QMessageBox.information(
                self, "Otomatik Toplam", "Toplam yazmak için sayıların altındaki bir hücreyi seçin."
            )
            return
        start_r = r - 1
        while start_r > 0 and to_number(sheet._get_raw_value(start_r - 1, c)) is not None:
            start_r -= 1
        col_let = index_to_col_letters(c)
        formula = f"=TOPLA({col_let}{start_r + 1}:{col_let}{r})"
        sheet.set_raw_value(r, c, formula)
        self.formula_input.setText(formula)

    def _new_sheet_dialog(self) -> None:
        default_name = f"Sayfa{self.sheet_tabs.count() + 1}"
        name, ok = QInputDialog.getText(self, "Yeni Sayfa", "Sayfa adı:", text=default_name)
        if ok and name.strip():
            view = self._add_sheet_widget(SheetData(name=name.strip()))
            self.sheet_tabs.setCurrentWidget(view)
            self._mark_modified()

    def _close_sheet(self, index: int) -> None:
        if self.sheet_tabs.count() <= 1:
            QMessageBox.warning(self, "Uyarı", "Çalışma kitabında en az bir sayfa bulunmalıdır.")
            return
        self.sheet_tabs.removeTab(index)
        self._mark_modified()

    def _mark_modified(self) -> None:
        if not self._is_modified:
            self._is_modified = True
            self.modified_changed.emit(True)

    def collect_sheets(self) -> List[SheetData]:
        """Açık çalışma kitabındaki tüm sayfaların güncel anlık verisini döndürür."""
        all_sheets: List[SheetData] = []
        for idx in range(self.sheet_tabs.count()):
            w = self.sheet_tabs.widget(idx)
            if isinstance(w, _SingleSheetView):
                all_sheets.append(w.to_sheet_data())
        return all_sheets

    def load_file(self, filepath: str) -> None:
        self.sheet_tabs.clear()
        ext = os.path.splitext(filepath)[1].lower()
        sheets = load_csv(filepath) if ext == ".csv" else load_xlsx(filepath)
        self._source_path = filepath if ext in (".xlsx", ".xlsm") else None
        self._lossy_parts = []
        self._load_chart_parts(filepath)
        for sh in sheets:
            self._add_sheet_widget(sh)
        self._refresh_charts()
        self.filepath = filepath
        self._is_modified = False
        self.modified_changed.emit(False)
        note = ""
        if self._lossy_parts:
            note = f" — dikkat: {', '.join(self._lossy_parts)} kaydederken korunamaz"
        self.status_message.emit(f"Tablo açıldı: {os.path.basename(filepath)}{note}")

    def save_file(self, force_dialog: bool = False) -> bool:
        target = self.filepath
        if force_dialog or not target:
            target, _ = QFileDialog.getSaveFileName(
                self,
                "Tabloyu Kaydet",
                target or "Yeni Tablo.xlsx",
                "Excel Çalışma Kitabı (*.xlsx);;Makrolu Çalışma Kitabı (*.xlsm);;CSV Dosyası (*.csv)",
            )
            if not target:
                return False
            if not target.lower().endswith((".xlsx", ".xlsm", ".csv")):
                target += ".xlsx"

        all_sheets = self.collect_sheets()

        try:
            if target.lower().endswith(".csv"):
                active = self._current_sheet()
                save_csv(active.to_sheet_data() if active else all_sheets[0], target)
            else:
                # Sayfa eklenip silinmediyse paket yamalanır ve hiçbir parça kaybolmaz
                self._lossy_parts = lossy_parts(all_sheets, self._source_path) if self._source_path else []
                decision = confirm_lossy_overwrite(self, target, self._source_path, self._lossy_parts)
                if decision == "cancel":
                    return False
                if decision == "saveas":
                    return self.save_file(force_dialog=True)
                save_xlsx(all_sheets, target, source_path=self._source_path)
                mark_saved(all_sheets)
                for idx in range(self.sheet_tabs.count()):
                    w = self.sheet_tabs.widget(idx)
                    if isinstance(w, _SingleSheetView):
                        w.source_title = w.sheet_name[:31]
                self._source_path = target
                self._lossy_parts = []
                self._load_chart_parts(target)
                self._refresh_charts()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Kaydetme hatası", f"Tablo kaydedilemedi:\n{exc}")
            return False

        self.filepath = target
        self._is_modified = False
        self.modified_changed.emit(False)
        self.status_message.emit(f"Tablo kaydedildi: {os.path.basename(target)}")
        return True

    def export_csv(self) -> None:
        sheet = self._current_sheet()
        if not sheet:
            return
        target, _ = QFileDialog.getSaveFileName(
            self, "Aktif Sayfayı CSV Olarak Aktar", f"{sheet.sheet_name}.csv", "CSV Dosyası (*.csv)"
        )
        if not target:
            return
        if not target.lower().endswith(".csv"):
            target += ".csv"
        save_csv(sheet.to_sheet_data(), target)
        self.status_message.emit(f"CSV aktarıldı: {os.path.basename(target)}")
