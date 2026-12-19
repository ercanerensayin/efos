"""EFOS-Ofis Ev Ekranı ve İçeriksiz Şablon Kasası sekmesi (B2 + B7)."""

from __future__ import annotations

import os
from typing import Optional

from PyQt6.QtCore import Qt, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices
from PyQt6.QtWidgets import (
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.template_vault import TemplateEntry, TemplateVault
from core.workspace_store import RecentFileEntry, WorkspaceStore
from ui import icons
from ui.theme import DOC_ACCENTS, doc_accent


class HomeTab(QWidget):
    """Son dosyalar, sabitleme, oturum ayarı ve içeriksiz şablon galerisi."""

    modified_changed = pyqtSignal(bool)
    status_message = pyqtSignal(str)
    open_file_requested = pyqtSignal(str)
    open_template_requested = pyqtSignal(str)
    new_doc_requested = pyqtSignal()
    new_sheet_requested = pyqtSignal()
    new_slide_requested = pyqtSignal()
    new_note_requested = pyqtSignal()
    open_dialog_requested = pyqtSignal()
    open_palette_requested = pyqtSignal()

    def __init__(
        self,
        store: WorkspaceStore,
        vault: TemplateVault,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("homeRoot")
        self.store = store
        self.vault = vault
        self._dark = store.dark_mode
        self._template_filter = "all"

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 12)
        root.setSpacing(12)

        # Üst başlık + hızlı arama + yeni boş belge düğmeleri
        header = QHBoxLayout()
        header.setSpacing(10)

        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        title_lbl = QLabel("EFOS-Ofis")
        title_lbl.setObjectName("homeTitle")
        sub_lbl = QLabel("Son dosyalar, sabitlenen belgeler ve kişisel şablon kasanız")
        sub_lbl.setObjectName("mutedLabel")
        title_col.addWidget(title_lbl)
        title_col.addWidget(sub_lbl)
        header.addLayout(title_col)

        header.addStretch(1)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Son dosyalarda veya şablonlarda ara…")
        self.search_input.setMinimumWidth(260)
        self.search_input.setMaximumWidth(360)
        self.search_input.textChanged.connect(self.refresh)
        header.addWidget(self.search_input)

        palette_btn = QPushButton("Komutlar (Ctrl+K)")
        icons.set_icon(palette_btn, "command", size=15)
        palette_btn.clicked.connect(self.open_palette_requested.emit)
        header.addWidget(palette_btn)

        root.addLayout(header)

        # Hızlı oluşturma şeridi
        quick_bar = QFrame()
        quick_bar.setObjectName("homeCard")
        quick_lay = QHBoxLayout(quick_bar)
        quick_lay.setContentsMargins(12, 10, 12, 10)
        quick_lay.setSpacing(8)

        quick_lbl = QLabel("Yeni Boş Belge:")
        quick_lbl.setObjectName("sectionTitle")
        quick_lay.addWidget(quick_lbl)

        for label, icon_name, sig in [
            ("Word (.docx)", "file-text", self.new_doc_requested),
            ("Tablo (.xlsx)", "sheet", self.new_sheet_requested),
            ("Sunu (.pptx)", "presentation", self.new_slide_requested),
            ("Not (.md)", "notebook-pen", self.new_note_requested),
        ]:
            btn = QPushButton(label)
            icons.set_icon(btn, icon_name, size=16)
            btn.clicked.connect(sig.emit)
            quick_lay.addWidget(btn)

        quick_lay.addStretch(1)

        open_btn = QPushButton("Dosya Aç…")
        open_btn.setObjectName("primaryBtn")
        icons.set_icon(open_btn, "folder-open", size=16, color=icons.ACCENT_ON)
        open_btn.clicked.connect(self.open_dialog_requested.emit)
        quick_lay.addWidget(open_btn)

        root.addWidget(quick_bar)

        # Ana iki sütun: Sol = Son Dosyalar & Sabitlenenler | Sağ = Şablon Kasası
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(10)

        # --- SOL KART: Son Dosyalar ---
        left_card = QFrame()
        left_card.setObjectName("homeCard")
        left_lay = QVBoxLayout(left_card)
        left_lay.setContentsMargins(14, 12, 14, 12)
        left_lay.setSpacing(8)

        left_hdr = QHBoxLayout()
        rec_title = QLabel("Sabitlenenler ve Son Dosyalar")
        rec_title.setObjectName("sectionTitle")
        left_hdr.addWidget(rec_title)
        left_hdr.addStretch(1)
        self.session_chk = QCheckBox("Açılışta son oturumu geri yükle")
        self.session_chk.setChecked(self.store.session_restore_enabled)
        self.session_chk.toggled.connect(self._on_session_toggle)
        left_hdr.addWidget(self.session_chk)
        left_lay.addLayout(left_hdr)

        self.recent_scroll = QScrollArea()
        self.recent_scroll.setWidgetResizable(True)
        self.recent_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.recent_container = QWidget()
        self.recent_list_layout = QVBoxLayout(self.recent_container)
        self.recent_list_layout.setContentsMargins(0, 0, 4, 0)
        self.recent_list_layout.setSpacing(6)
        self.recent_scroll.setWidget(self.recent_container)
        left_lay.addWidget(self.recent_scroll, 1)

        drop_hint = QLabel("İpucu: Bir ofis dosyasını (.docx, .xlsx, .pptx, .pdf, .md) doğrudan pencereye sürükleyip bırakabilirsiniz.")
        drop_hint.setObjectName("mutedLabel")
        drop_hint.setWordWrap(True)
        left_lay.addWidget(drop_hint)

        splitter.addWidget(left_card)

        # --- SAĞ KART: Şablon Kasası (İçeriksiz) ---
        right_card = QFrame()
        right_card.setObjectName("homeCard")
        right_lay = QVBoxLayout(right_card)
        right_lay.setContentsMargins(14, 12, 14, 12)
        right_lay.setSpacing(8)

        right_hdr = QHBoxLayout()
        tpl_title = QLabel("Şablon Kasası")
        tpl_title.setObjectName("sectionTitle")
        right_hdr.addWidget(tpl_title)
        right_hdr.addStretch(1)

        add_tpl_btn = QPushButton("Şablon Ekle…")
        icons.set_icon(add_tpl_btn, "folder-plus", size=15)
        add_tpl_btn.clicked.connect(self.add_template_dialog)
        right_hdr.addWidget(add_tpl_btn)

        open_dir_btn = QPushButton("Klasörü Aç")
        icons.set_icon(open_dir_btn, "folder-open", size=15)
        open_dir_btn.clicked.connect(self.open_vault_folder)
        right_hdr.addWidget(open_dir_btn)

        refresh_btn = QPushButton("")
        refresh_btn.setToolTip("Şablon klasörünü yenile")
        icons.set_icon(refresh_btn, "refresh-cw", size=15)
        refresh_btn.clicked.connect(self.refresh)
        right_hdr.addWidget(refresh_btn)

        right_lay.addLayout(right_hdr)

        filter_row = QHBoxLayout()
        filter_row.setSpacing(4)
        self._filter_buttons = {}
        for key, lbl in [("all", "Tümü"), ("doc", "Word"), ("sheet", "Tablo"), ("slide", "Sunu")]:
            fb = QPushButton(lbl)
            fb.setCheckable(True)
            fb.setChecked(key == "all")
            fb.clicked.connect(lambda _=False, k=key: self._set_template_filter(k))
            self._filter_buttons[key] = fb
            filter_row.addWidget(fb)
        filter_row.addStretch(1)
        right_lay.addLayout(filter_row)

        self.template_scroll = QScrollArea()
        self.template_scroll.setWidgetResizable(True)
        self.template_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.template_container = QWidget()
        self.template_list_layout = QVBoxLayout(self.template_container)
        self.template_list_layout.setContentsMargins(0, 0, 4, 0)
        self.template_list_layout.setSpacing(6)
        self.template_scroll.setWidget(self.template_container)
        right_lay.addWidget(self.template_scroll, 1)

        self.vault_path_lbl = QLabel(f"Kasa klasörü: {self.vault.vault_dir}")
        self.vault_path_lbl.setObjectName("mutedLabel")
        self.vault_path_lbl.setWordWrap(True)
        right_lay.addWidget(self.vault_path_lbl)

        splitter.addWidget(right_card)
        splitter.setStretchFactor(0, 6)
        splitter.setStretchFactor(1, 5)
        root.addWidget(splitter, 1)

        self.refresh()

    @property
    def is_modified(self) -> bool:
        return False

    def display_title(self) -> str:
        return "Ev Ekranı"

    def set_theme_mode(self, dark: bool) -> None:
        self._dark = dark
        self.refresh()

    def _on_session_toggle(self, checked: bool) -> None:
        self.store.session_restore_enabled = checked
        state = "açık" if checked else "kapalı"
        self.status_message.emit(f"Açılışta oturum geri yükleme: {state}")

    def _set_template_filter(self, key: str) -> None:
        self._template_filter = key
        for k, btn in self._filter_buttons.items():
            btn.setChecked(k == key)
        self.refresh()

    def _clear_layout(self, layout: QVBoxLayout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()

    @staticmethod
    def _short_dir(path: str, max_len: int = 44) -> str:
        folder = os.path.dirname(path)
        if len(folder) <= max_len:
            return folder
        parts = folder.replace("\\", "/").split("/")
        tail = "/".join(parts[-2:]) if len(parts) >= 2 else folder[-(max_len - 2):]
        return f"…/{tail}" if len(tail) + 2 <= max_len else f"…{folder[-(max_len - 1):]}"

    def _make_badge(self, kind: str) -> QLabel:
        color = doc_accent(kind, self._dark)
        text = DOC_ACCENTS.get(kind, DOC_ACCENTS["home"])["label"]
        badge = QLabel(text)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setFixedSize(40, 24)
        badge.setStyleSheet(
            f"background-color: {color}; color: #ffffff; border-radius: 5px; "
            f"font-weight: 700; font-size: 8.5pt;"
        )
        return badge

    def refresh(self) -> None:
        query = self.search_input.text().strip()
        self._refresh_recent(query)
        self._refresh_templates(query)
        self.vault_path_lbl.setText(f"Kasa klasörü: {self.vault.vault_dir}")

    def _refresh_recent(self, query: str) -> None:
        self._clear_layout(self.recent_list_layout)
        entries = self.store.get_recent_files(query=query)
        if not entries:
            msg = (
                "Aramanızla eşleşen son dosya bulunamadı."
                if query
                else "Henüz açılmış dosya yok.\nYukarıdan yeni belge oluşturabilir veya pencereye dosya sürükleyip bırakabilirsiniz."
            )
            empty = QLabel(msg)
            empty.setObjectName("mutedLabel")
            empty.setWordWrap(True)
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty.setMinimumHeight(120)
            self.recent_list_layout.addWidget(empty)
            self.recent_list_layout.addStretch(1)
            return

        for entry in entries:
            self.recent_list_layout.addWidget(self._build_recent_row(entry))
        self.recent_list_layout.addStretch(1)

    def _build_recent_row(self, entry: RecentFileEntry) -> QFrame:
        row = QFrame()
        row.setObjectName("homeRow")
        lay = QHBoxLayout(row)
        lay.setContentsMargins(10, 7, 8, 7)
        lay.setSpacing(10)

        lay.addWidget(self._make_badge(entry.kind))

        info_col = QVBoxLayout()
        info_col.setSpacing(1)
        exists = entry.exists()
        name_text = entry.name if exists else f"{entry.name} (bulunamadı)"
        name_lbl = QLabel(name_text)
        name_lbl.setToolTip(entry.path)
        name_lbl.setStyleSheet("font-weight: 600;" if exists else "font-weight: 600; color: #E06666;")
        path_lbl = QLabel(f"{self._short_dir(entry.path)}  ·  {entry.last_opened}")
        path_lbl.setToolTip(entry.path)
        path_lbl.setObjectName("mutedLabel")
        path_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.NoTextInteraction)
        info_col.addWidget(name_lbl)
        info_col.addWidget(path_lbl)
        lay.addLayout(info_col, 1)

        open_btn = QPushButton("Aç")
        open_btn.clicked.connect(lambda _=False, p=entry.path: self._on_click_recent(p))
        lay.addWidget(open_btn)

        pin_btn = QPushButton("")
        pin_btn.setObjectName("ghostBtn")
        pin_btn.setToolTip("Sabitlemeyi kaldır" if entry.pinned else "Üste sabitle")
        icons.set_icon(
            pin_btn,
            "pin" if entry.pinned else "pin-off",
            size=15,
            color=doc_accent("doc", self._dark) if entry.pinned else "",
        )
        pin_btn.clicked.connect(lambda _=False, p=entry.path: self._on_toggle_pin(p))
        lay.addWidget(pin_btn)

        rm_btn = QPushButton("")
        rm_btn.setObjectName("ghostBtn")
        rm_btn.setToolTip("Listeden kaldır")
        icons.set_icon(rm_btn, "x", size=14)
        rm_btn.clicked.connect(lambda _=False, p=entry.path: self._on_remove_recent(p))
        lay.addWidget(rm_btn)

        return row

    def _on_click_recent(self, filepath: str) -> None:
        if not os.path.isfile(filepath):
            reply = QMessageBox.warning(
                self,
                "Dosya Bulunamadı",
                f"Bu dosya taşınmış veya silinmiş görünüyor:\n{filepath}\n\n"
                "Son dosyalar listesinden kaldırmak ister misiniz?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                self.store.remove_recent(filepath)
                self.refresh()
            return
        self.open_file_requested.emit(filepath)

    def _on_toggle_pin(self, filepath: str) -> None:
        pinned = self.store.toggle_pin(filepath)
        self.refresh()
        self.status_message.emit(
            f"{'Sabitlendi' if pinned else 'Sabitleme kaldırıldı'}: {os.path.basename(filepath)}"
        )

    def _on_remove_recent(self, filepath: str) -> None:
        self.store.remove_recent(filepath)
        self.refresh()

    def _refresh_templates(self, query: str) -> None:
        self._clear_layout(self.template_list_layout)
        templates = self.vault.list_templates(kind_filter=self._template_filter, query=query)
        if not templates:
            if query or self._template_filter != "all":
                msg = "Seçili filtre veya aramayla eşleşen şablon bulunamadı."
            else:
                msg = (
                    "Şablon klasörü henüz boş.\n\n"
                    "Kendi .docx, .xlsx veya .pptx şablonlarınızı 'Şablon Ekle…' düğmesiyle "
                    "ekleyebilir ya da doğrudan şablon klasörüne kopyalayabilirsiniz.\n"
                    "Şablondan açılan her belge orijinaline dokunmadan yeni kopya olarak açılır."
                )
            empty = QLabel(msg)
            empty.setObjectName("mutedLabel")
            empty.setWordWrap(True)
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty.setMinimumHeight(140)
            self.template_list_layout.addWidget(empty)
            self.template_list_layout.addStretch(1)
            return

        for tpl in templates:
            self.template_list_layout.addWidget(self._build_template_row(tpl))
        self.template_list_layout.addStretch(1)

    def _build_template_row(self, tpl: TemplateEntry) -> QFrame:
        row = QFrame()
        row.setObjectName("homeRow")
        lay = QHBoxLayout(row)
        lay.setContentsMargins(10, 7, 8, 7)
        lay.setSpacing(10)

        lay.addWidget(self._make_badge(tpl.kind))

        info_col = QVBoxLayout()
        info_col.setSpacing(1)
        name_lbl = QLabel(tpl.stem)
        name_lbl.setStyleSheet("font-weight: 600;")
        meta_kb = max(1, round(tpl.size_bytes / 1024))
        meta_lbl = QLabel(f"{tpl.ext.upper().lstrip('.')}  ·  {meta_kb} KB  ·  {tpl.modified}")
        meta_lbl.setObjectName("mutedLabel")
        info_col.addWidget(name_lbl)
        info_col.addWidget(meta_lbl)
        lay.addLayout(info_col, 1)

        use_btn = QPushButton("Yeni Dosya")
        use_btn.setToolTip("Orijinal şablona dokunmadan bu şablondan yeni dosya aç")
        use_btn.clicked.connect(lambda _=False, p=tpl.path: self.open_template_requested.emit(p))
        lay.addWidget(use_btn)

        del_btn = QPushButton("")
        del_btn.setObjectName("ghostBtn")
        del_btn.setToolTip("Şablonu kasadan kaldır")
        icons.set_icon(del_btn, "trash-2", size=14)
        del_btn.clicked.connect(lambda _=False, t=tpl: self._on_remove_template(t))
        lay.addWidget(del_btn)

        return row

    def add_template_dialog(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Şablon Kasasına Dosya Ekle",
            "",
            "Ofis Şablonları (*.docx *.xlsx *.xlsm *.pptx)",
        )
        if not files:
            return
        added = 0
        for path in files:
            try:
                self.vault.add_template(path)
                added += 1
            except Exception as exc:
                QMessageBox.warning(self, "Şablon Eklenemedi", f"{os.path.basename(path)}:\n{exc}")
        self.refresh()
        if added:
            self.status_message.emit(f"{added} şablon kasaya eklendi.")

    def _on_remove_template(self, tpl: TemplateEntry) -> None:
        reply = QMessageBox.question(
            self,
            "Şablonu Kaldır",
            f"'{tpl.name}' şablonunu kasadan kaldırmak istiyor musunuz?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        try:
            self.vault.remove_template(tpl.path)
            self.refresh()
            self.status_message.emit(f"Şablon kaldırıldı: {tpl.name}")
        except Exception as exc:
            QMessageBox.critical(self, "Hata", str(exc))

    def open_vault_folder(self) -> None:
        path = self.vault.ensure_dir()
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))
        self.status_message.emit(f"Şablon klasörü açıldı: {path}")
