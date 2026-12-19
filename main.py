"""EFOS-Ofis — Windows için Belge, Tablo, Sunu, PDF, Notlar ve Antigravity MCP Ofis Paketi."""

from __future__ import annotations

from datetime import datetime
import json
import os
import sys
from typing import List, Optional

# "EFOS-Ofis.exe --mcp" veya klasör sürümündeki "efos-mcp.exe": arayüz açmadan
# MCP sunucusu olarak çalış (Antigravity için)
_EXE_NAME = os.path.basename(sys.executable).lower() if getattr(sys, "frozen", False) else ""
if __name__ == "__main__" and ("--mcp" in sys.argv[1:] or _EXE_NAME.startswith("efos-mcp")):
    from mcp_server.efos_mcp_server import serve_stdio

    serve_stdio()
    raise SystemExit(0)

from PyQt6.QtCore import QSize, Qt
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QApplication,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QStatusBar,
    QTabBar,
    QTabWidget,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

from core.archive_engine import create_zip, extract_archive
from core.pdf_engine import merge_pdfs
from core.template_vault import TemplateVault
from core.workspace_store import WorkspaceStore, has_backup_for
from mcp_server.register_antigravity import (
    build_mcp_entry,
    default_allowed_dirs,
    get_antigravity_config_path,
    register_with_report,
)
from ui import icons
from ui.action_registry import ActionRegistry, ActionSpec
from ui.command_palette import CommandPaletteDialog
from ui.doc_editor import DocumentEditorTab
from ui.home_tab import HomeTab
from ui.notes_editor import NotesEditorTab
from ui.pdf_viewer import PdfViewerTab
from ui.sheet_editor import SpreadsheetEditorTab
from ui.slide_editor import SlideEditorTab
from ui.theme import build_stylesheet, doc_accent, theme_palette


APP_VERSION = "2.4.0"

SUPPORTED_OPEN_EXTS = (".docx", ".xlsx", ".xlsm", ".csv", ".pptx", ".pdf", ".md", ".txt")


class _AntigravityDialog(QDialog):
    """EFOS-Ofis MCP sunucusunu Google Antigravity'ye tek tıkla bağlar."""

    def __init__(self, parent: Optional[QMainWindow] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("EFOS-Ofis — Google Antigravity (MCP) Bağlantısı")
        self.resize(620, 420)

        layout = QVBoxLayout(self)
        cfg_path = get_antigravity_config_path()
        info = QLabel(
            "EFOS-Ofis, standart Model Context Protocol (MCP) sunucusu içerir.\n"
            "Antigravity IDE / Desktop App / CLI ajanları bu sunucu üzerinden yerel\n"
            "Excel (.xlsx/.csv), Word (.docx), PowerPoint (.pptx), PDF, ZIP/arşiv,\n"
            "Markdown ve görsel dosyalarını doğrudan okuyup yazabilir (23 ofis aracı).\n"
            "Güvenlik için yalnızca aşağıda izin verdiğiniz klasörlerde çalışır; üzerine\n"
            "yazılan dosyaların önce .efos-yedek kopyası alınır.\n\n"
            f"Hedef yapılandırma dosyası: {cfg_path}"
        )
        info.setWordWrap(True)
        layout.addWidget(info)

        dirs_row = QHBoxLayout()
        dirs_row.addWidget(QLabel("İzinli klasörler:"))
        self.dirs_input = QLineEdit(os.pathsep.join(default_allowed_dirs()))
        self.dirs_input.setToolTip(
            "Antigravity ajanları yalnızca bu klasörlerdeki dosyaları okuyup yazabilir. "
            f"Birden fazla klasörü '{os.pathsep}' ile ayırın."
        )
        self.dirs_input.textChanged.connect(self._refresh_preview)
        dirs_row.addWidget(self.dirs_input, 1)
        add_dir_btn = QPushButton("Klasör Ekle…")
        add_dir_btn.clicked.connect(self._add_dir)
        dirs_row.addWidget(add_dir_btn)
        layout.addLayout(dirs_row)

        self.preview = QPlainTextEdit()
        self.preview.setReadOnly(True)
        layout.addWidget(self.preview, 1)
        self._refresh_preview()

        connect_btn = QPushButton("Antigravity Yapılandırmasına Otomatik Kaydet")
        connect_btn.setObjectName("primaryBtn")
        connect_btn.clicked.connect(self._register)
        layout.addWidget(connect_btn)

    def _dirs(self) -> list:
        return [d.strip() for d in self.dirs_input.text().split(os.pathsep) if d.strip()]

    def _refresh_preview(self) -> None:
        sample_cfg = {"mcpServers": {"efos-ofis": build_mcp_entry(allowed_dirs=self._dirs() or None)}}
        self.preview.setPlainText(json.dumps(sample_cfg, ensure_ascii=False, indent=2))

    def _add_dir(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "MCP için izinli klasör seç")
        if folder:
            dirs = self._dirs()
            if folder not in dirs:
                dirs.append(folder)
            self.dirs_input.setText(os.pathsep.join(dirs))

    def _register(self) -> None:
        dirs = self._dirs()
        missing = [d for d in dirs if not os.path.isdir(d)]
        if not dirs or missing:
            QMessageBox.warning(
                self, "Klasör bulunamadı", "Geçerli en az bir klasör girin.\n" + "\n".join(missing)
            )
            return
        try:
            report = register_with_report(allowed_dirs=dirs)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Bağlantı Hatası", f"Kayıt yapılamadı:\n{exc}")
            return
        extra = ""
        if report["broken_backup"]:
            extra = (
                "\n\nUyarı: Eski yapılandırma dosyası bozuktu ve okunamadı. "
                f"Yedeği alındı:\n{report['broken_backup']}\n"
                "Oradaki diğer MCP sunucularını bu yedekten geri ekleyebilirsiniz."
            )
        elif report["other_servers"]:
            extra = "\n\nKorunan diğer sunucular: " + ", ".join(report["other_servers"])
        QMessageBox.information(
            self,
            "Antigravity Bağlantısı Hazır",
            f"EFOS-Ofis MCP sunucusu kaydedildi:\n{report['config_path']}\n\n"
            f"Komut: {report['entry']['command']}{extra}\n\n"
            "Değişikliklerin aktif olması için Antigravity uygulamasını yeniden başlatın.",
        )
        self.accept()


class EfosOfisWindow(QMainWindow):
    def __init__(
        self,
        state_dir: Optional[str] = None,
        restore_session: bool = True,
    ) -> None:
        super().__init__()
        self.setWindowTitle("EFOS-Ofis — Belge, Tablo, Sunu, PDF ve Antigravity")
        self.resize(1320, 840)
        self.setAcceptDrops(True)

        self.store = WorkspaceStore(state_dir=state_dir)
        self.vault = TemplateVault(self.store.template_dir)
        self._dark_mode = self.store.dark_mode
        self._density = self.store.density

        self.actions = ActionRegistry()

        # Merkez alan: 2 px belge türü aksan şeridi + sekmeler
        central = QWidget()
        central_lay = QVBoxLayout(central)
        central_lay.setContentsMargins(0, 0, 0, 0)
        central_lay.setSpacing(0)

        self.accent_bar = QFrame()
        self.accent_bar.setObjectName("docAccentBar")
        self.accent_bar.setFixedHeight(2)
        central_lay.addWidget(self.accent_bar)

        self.tabs = QTabWidget()
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self._on_tab_changed)
        central_lay.addWidget(self.tabs, 1)
        self.setCentralWidget(central)

        # Zenginleştirilmiş durum çubuğu (B8-Çekirdek)
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.save_status_label = QLabel("Ev Ekranı")
        self.save_status_label.setObjectName("mutedLabel")
        self.backup_status_label = QLabel("")
        self.backup_status_label.setObjectName("statusOk")
        self.status_bar.addPermanentWidget(self.save_status_label)
        self.status_bar.addPermanentWidget(self.backup_status_label)

        self._register_actions()
        self._build_menu_and_toolbar()

        # İkincil komut paleti kısayolu (Ctrl+Shift+P; birincil Ctrl+K ActionRegistry'de)
        self._palette_alt_shortcut = QShortcut(QKeySequence("Ctrl+Shift+P"), self)
        self._palette_alt_shortcut.setContext(Qt.ShortcutContext.WindowShortcut)
        self._palette_alt_shortcut.activated.connect(self.open_command_palette)

        # Sabit Ev Ekranı sekmesi (B2 + B7)
        self.home_tab = HomeTab(self.store, self.vault, parent=self)
        self.home_tab.open_file_requested.connect(self.open_by_path)
        self.home_tab.open_template_requested.connect(self.open_from_template)
        self.home_tab.new_doc_requested.connect(lambda: self.new_document())
        self.home_tab.new_sheet_requested.connect(lambda: self.new_spreadsheet())
        self.home_tab.new_slide_requested.connect(lambda: self.new_presentation())
        self.home_tab.new_note_requested.connect(lambda: self.new_note())
        self.home_tab.open_dialog_requested.connect(self.open_file)
        self.home_tab.open_palette_requested.connect(self.open_command_palette)
        self._register_tab(self.home_tab, closable=False)

        self.apply_theme(dark=self._dark_mode, persist=False)

        restored_count = 0
        missing_count = 0
        if restore_session:
            existing, missing = self.store.get_restorable_session()
            missing_count = len(missing)
            for path in existing:
                try:
                    self.open_by_path(path, record_recent=False)
                    restored_count += 1
                except Exception:
                    pass

        if restored_count == 0:
            self.tabs.setCurrentWidget(self.home_tab)
        self._on_tab_changed(self.tabs.currentIndex())

        if restored_count:
            extra = f" ({missing_count} dosya bulunamadı)" if missing_count else ""
            self.status_bar.showMessage(
                f"Önceki oturumdan {restored_count} dosya geri yüklendi{extra}. Komutlar için Ctrl+K."
            )
        else:
            self.status_bar.showMessage(
                "EFOS-Ofis hazır. Komut paleti için Ctrl+K veya dosya açmak için sürükleyip bırakın."
            )

    # ---- B1: Merkezi Eylem Kayıt Defteri ----

    def widget_scope(self, widget: Optional[QWidget]) -> str:
        return {
            "HomeTab": "home",
            "DocumentEditorTab": "doc",
            "SpreadsheetEditorTab": "sheet",
            "SlideEditorTab": "slide",
            "PdfViewerTab": "pdf",
            "NotesEditorTab": "notes",
        }.get(type(widget).__name__ if widget is not None else "", "home")

    def active_scope(self) -> str:
        return self.widget_scope(self.tabs.currentWidget())

    def _current_has_save(self) -> bool:
        w = self.tabs.currentWidget()
        return w is not None and hasattr(w, "save_file")

    def _current_is_closable(self) -> bool:
        return self.tabs.currentWidget() is not self.home_tab and self.tabs.currentIndex() >= 0

    def _register_actions(self) -> None:
        reg = self.actions

        # Dosya
        reg.register(ActionSpec(
            id="file.home", title="Ev Ekranını Göster", category="Dosya",
            handler=self.show_home, shortcut="Ctrl+H", icon_name="home",
            keywords=("başlangıç", "son dosyalar", "şablon", "ev"),
            tooltip="Ev Ekranı ve Şablon Kasası",
        ))
        reg.register(ActionSpec(
            id="file.new_doc", title="Yeni Belge (.docx)", category="Dosya",
            handler=lambda: self.new_document(), shortcut="Ctrl+N", icon_name="file-text",
            keywords=("word", "belge", "yeni", "yazı"),
            tooltip="Yeni Word belgesi (.docx)",
        ))
        reg.register(ActionSpec(
            id="file.new_sheet", title="Yeni Tablo (.xlsx)", category="Dosya",
            handler=lambda: self.new_spreadsheet(), shortcut="Ctrl+Shift+N", icon_name="sheet",
            keywords=("excel", "tablo", "hesap", "yeni"),
            tooltip="Yeni Excel tablosu (.xlsx)",
        ))
        reg.register(ActionSpec(
            id="file.new_slide", title="Yeni Sunu (.pptx)", category="Dosya",
            handler=lambda: self.new_presentation(), shortcut="Ctrl+Alt+N", icon_name="presentation",
            keywords=("powerpoint", "sunu", "slayt", "yeni"),
            tooltip="Yeni PowerPoint sunusu (.pptx)",
        ))
        reg.register(ActionSpec(
            id="file.new_note", title="Yeni Not / Markdown (.md)", category="Dosya",
            handler=lambda: self.new_note(), icon_name="notebook-pen",
            keywords=("not", "markdown", "metin", "yeni"),
            tooltip="Yeni not / Markdown (.md)",
        ))
        reg.register(ActionSpec(
            id="file.open", title="Dosya Aç…", category="Dosya",
            handler=self.open_file, shortcut="Ctrl+O", icon_name="folder-open",
            keywords=("aç", "dosya", "gözat"),
            tooltip="Ofis dosyası aç",
        ))
        reg.register(ActionSpec(
            id="file.open_pdf", title="PDF Dosyası Aç…", category="Dosya",
            handler=self.open_pdf_dialog, icon_name="book-open",
            keywords=("pdf", "aç", "oku"),
            tooltip="PDF görüntüle ve düzenle",
        ))
        reg.register(ActionSpec(
            id="file.save", title="Kaydet", category="Dosya",
            handler=lambda: self.save_current(False), shortcut="Ctrl+S", icon_name="save",
            keywords=("kaydet", "sakla"),
            is_enabled=self._current_has_save,
            tooltip="Aktif belgeyi kaydet",
        ))
        reg.register(ActionSpec(
            id="file.save_as", title="Farklı Kaydet…", category="Dosya",
            handler=lambda: self.save_current(True), shortcut="Ctrl+Shift+S", icon_name="save",
            keywords=("farklı kaydet", "kopya"),
            is_enabled=self._current_has_save,
            tooltip="Yeni adla kaydet",
        ))
        reg.register(ActionSpec(
            id="file.close_tab", title="Aktif Sekmeyi Kapat", category="Dosya",
            handler=lambda: self.close_tab(self.tabs.currentIndex()), shortcut="Ctrl+W", icon_name="x",
            keywords=("kapat", "sekme"),
            is_enabled=self._current_is_closable,
        ))
        reg.register(ActionSpec(
            id="file.exit", title="Çıkış", category="Dosya",
            handler=self.close, shortcut="Alt+F4",
            keywords=("çık", "kapat"),
        ))

        # Şablon Kasası (B7)
        reg.register(ActionSpec(
            id="templates.add", title="Şablon Kasasına Ekle…", category="Şablonlar",
            handler=self._add_template_from_menu, icon_name="folder-plus",
            keywords=("şablon", "ekle", "kasa", "galeri"),
        ))
        reg.register(ActionSpec(
            id="templates.open_dir", title="Şablon Klasörünü Aç", category="Şablonlar",
            handler=lambda: self.home_tab.open_vault_folder(), icon_name="layout-template",
            keywords=("şablon", "klasör", "kasa"),
        ))

        # Belge (.docx) bağlamsal eylemler
        reg.register(ActionSpec(
            id="doc.find_replace", title="Bul ve Değiştir…", category="Belge",
            handler=lambda: self._call_active(DocumentEditorTab, "open_find_replace"),
            icon_name="search", scopes=("doc",),
            keywords=("bul", "değiştir", "ara"),
        ))
        reg.register(ActionSpec(
            id="doc.export_pdf", title="Belgeyi PDF Olarak Dışa Aktar…", category="Belge",
            handler=lambda: self._call_active(DocumentEditorTab, "export_pdf"),
            icon_name="file-down", scopes=("doc",),
            keywords=("çevir", "pdf", "dışa aktar", "dönüştür"),
        ))
        reg.register(ActionSpec(
            id="doc.insert_table", title="Belgeye Tablo Ekle…", category="Belge",
            handler=lambda: self._call_active(DocumentEditorTab, "_insert_table_dialog"),
            icon_name="table", scopes=("doc",),
            keywords=("tablo", "ekle", "çizelge"),
        ))

        # Tablo (.xlsx / .csv) bağlamsal eylemler
        reg.register(ActionSpec(
            id="sheet.auto_sum", title="Otomatik Toplam (=TOPLA)", category="Tablo",
            handler=lambda: self._call_active(SpreadsheetEditorTab, "_auto_sum"),
            icon_name="sigma", scopes=("sheet",),
            keywords=("topla", "sum", "formül", "hesapla"),
        ))
        reg.register(ActionSpec(
            id="sheet.new_sheet", title="Yeni Çalışma Sayfası Ekle…", category="Tablo",
            handler=lambda: self._call_active(SpreadsheetEditorTab, "_new_sheet_dialog"),
            icon_name="file-plus", scopes=("sheet",),
            keywords=("sayfa", "sekme", "ekle"),
        ))
        reg.register(ActionSpec(
            id="sheet.export_csv", title="Aktif Sayfayı CSV Olarak Aktar…", category="Tablo",
            handler=lambda: self._call_active(SpreadsheetEditorTab, "export_csv"),
            icon_name="download", scopes=("sheet",),
            keywords=("çevir", "csv", "dışa aktar"),
        ))

        # Sunu (.pptx) bağlamsal eylemler
        reg.register(ActionSpec(
            id="slide.present", title="Sunumu Başlat (F5)", category="Sunu",
            handler=self._start_active_slideshow, shortcut="F5",
            icon_name="play", scopes=("slide",),
            keywords=("sunum", "tam ekran", "oynat"),
        ))
        reg.register(ActionSpec(
            id="slide.add", title="Yeni Slayt Ekle", category="Sunu",
            handler=lambda: self._call_active(SlideEditorTab, "add_slide"),
            icon_name="plus", scopes=("slide",),
            keywords=("slayt", "ekle", "yeni"),
        ))
        reg.register(ActionSpec(
            id="slide.duplicate", title="Aktif Slaytı Çoğalt", category="Sunu",
            handler=lambda: self._call_active(SlideEditorTab, "duplicate_slide"),
            icon_name="copy", scopes=("slide",),
            keywords=("slayt", "çoğalt", "kopyala"),
        ))

        # PDF bağlamsal eylemler
        reg.register(ActionSpec(
            id="pdf.rotate", title="PDF Sayfasını 90° Döndür", category="PDF",
            handler=lambda: self._call_active(PdfViewerTab, "_rotate_90"),
            icon_name="refresh-cw", scopes=("pdf",),
            keywords=("döndür", "çevir", "sayfa"),
        ))
        reg.register(ActionSpec(
            id="pdf.split", title="PDF Sayfalarını Ayır…", category="PDF",
            handler=lambda: self._call_active(PdfViewerTab, "_split_current_pdf"),
            icon_name="file-down", scopes=("pdf",),
            keywords=("ayır", "böl", "sayfa"),
        ))
        reg.register(ActionSpec(
            id="pdf.copy_text", title="PDF Sayfa Metnini Kopyala", category="PDF",
            handler=lambda: self._call_active(PdfViewerTab, "_copy_page_text"),
            icon_name="copy", scopes=("pdf",),
            keywords=("kopyala", "metin", "pano"),
        ))

        # Araçlar
        reg.register(ActionSpec(
            id="tools.merge_pdf", title="PDF Dosyalarını Birleştir…", category="Araçlar",
            handler=self.merge_pdf_tool, icon_name="book-open",
            keywords=("pdf", "birleştir", "ekle"),
        ))
        reg.register(ActionSpec(
            id="tools.zip_extract", title="ZIP / Arşiv Ayıkla…", category="Araçlar",
            handler=self.extract_zip_tool, icon_name="archive",
            keywords=("zip", "arşiv", "ayıkla", "çıkar"),
        ))
        reg.register(ActionSpec(
            id="tools.zip_create", title="ZIP Arşivi Oluştur…", category="Araçlar",
            handler=self.create_zip_tool, icon_name="archive",
            keywords=("zip", "arşiv", "sıkıştır", "paketle"),
        ))
        reg.register(ActionSpec(
            id="tools.antigravity", title="Antigravity'ye Bağlan (MCP Kurulumu)…", category="Araçlar",
            handler=self.open_antigravity_dialog, icon_name="plug-zap",
            keywords=("mcp", "antigravity", "ajan", "bağlan"),
            tooltip="Antigravity'ye bağlan (MCP kurulumu)",
        ))

        # Görünüm
        reg.register(ActionSpec(
            id="view.palette", title="Komut Paletini Aç", category="Görünüm",
            handler=self.open_command_palette, shortcut="Ctrl+K", icon_name="command",
            keywords=("komut", "palet", "ara", "hızlı"),
            tooltip="Komut paleti (Ctrl+K / Ctrl+Shift+P)",
        ))
        reg.register(ActionSpec(
            id="view.toggle_theme", title="Açık / Koyu Antrasit Tema Değiştir", category="Görünüm",
            handler=self.toggle_theme, shortcut="Ctrl+T", icon_name="moon",
            keywords=("tema", "koyu", "açık", "ışık", "karanlık", "antrasit"),
            tooltip="Açık / koyu antrasit tema",
        ))
        reg.register(ActionSpec(
            id="view.toggle_density", title="Yoğunluk Değiştir (Rahat / Sıkı)", category="Görünüm",
            handler=self.toggle_density, icon_name="sliders-horizontal",
            keywords=("yoğunluk", "rahat", "sıkı", "kompakt"),
        ))
        reg.register(ActionSpec(
            id="view.toggle_session", title="Oturum Geri Yüklemeyi Aç / Kapat", category="Görünüm",
            handler=self.toggle_session_restore, icon_name="clock",
            keywords=("oturum", "geri yükle", "başlangıç"),
        ))

        # Yardım
        reg.register(ActionSpec(
            id="help.about", title="EFOS-Ofis Hakkında", category="Yardım",
            handler=self._show_about,
            keywords=("hakkında", "sürüm", "bilgi"),
        ))

    def _call_active(self, cls, method_name: str) -> None:
        w = self.tabs.currentWidget()
        if isinstance(w, cls) and hasattr(w, method_name):
            getattr(w, method_name)()

    def _build_menu_and_toolbar(self) -> None:
        menubar = self.menuBar()
        file_menu = menubar.addMenu("Dosya")
        for aid in ("file.home", "file.new_doc", "file.new_sheet", "file.new_slide", "file.new_note", "file.open"):
            file_menu.addAction(self.actions.create_qaction(aid, self))
        file_menu.addSeparator()
        for aid in ("file.save", "file.save_as", "file.close_tab"):
            file_menu.addAction(self.actions.create_qaction(aid, self))
        file_menu.addSeparator()
        for aid in ("templates.add", "templates.open_dir"):
            file_menu.addAction(self.actions.create_qaction(aid, self))
        file_menu.addSeparator()
        file_menu.addAction(self.actions.create_qaction("file.exit", self))

        tools_menu = menubar.addMenu("Araçlar")
        for aid in ("tools.merge_pdf", "tools.zip_extract", "tools.zip_create"):
            tools_menu.addAction(self.actions.create_qaction(aid, self))
        tools_menu.addSeparator()
        tools_menu.addAction(self.actions.create_qaction("tools.antigravity", self))

        view_menu = menubar.addMenu("Görünüm")
        for aid in ("view.palette", "view.toggle_theme", "view.toggle_density", "view.toggle_session"):
            view_menu.addAction(self.actions.create_qaction(aid, self))
        view_menu.addSeparator()
        view_menu.addAction(self.actions.create_qaction("slide.present", self))

        help_menu = menubar.addMenu("Yardım")
        help_menu.addAction(self.actions.create_qaction("help.about", self))

        # Sade, bağlamsal ana araç çubuğu (şerit yok)
        top_bar = QToolBar("Ana Araç Çubuğu")
        top_bar.setMovable(False)
        top_bar.setIconSize(QSize(18, 18))
        self.addToolBar(top_bar)

        top_bar.addWidget(self.actions.create_tool_button("file.home", label="Ev", show_text=True))
        top_bar.addSeparator()
        for aid, short_label in [
            ("file.new_doc", "Belge"),
            ("file.new_sheet", "Tablo"),
            ("file.new_slide", "Sunu"),
            ("file.new_note", "Not"),
        ]:
            top_bar.addWidget(self.actions.create_tool_button(aid, label=short_label, show_text=True))

        top_bar.addSeparator()
        top_bar.addWidget(self.actions.create_tool_button("file.open", label="Aç", show_text=True))
        top_bar.addWidget(self.actions.create_tool_button("file.open_pdf", label="PDF Aç", show_text=True))

        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        top_bar.addWidget(spacer)

        top_bar.addWidget(self.actions.create_tool_button("view.palette", label="Komutlar", show_text=True))
        top_bar.addWidget(self.actions.create_tool_button("tools.antigravity", label="MCP", show_text=True))
        self.theme_btn = self.actions.create_tool_button("view.toggle_theme", label="Tema", show_text=False)
        top_bar.addWidget(self.theme_btn)
        self.save_btn = self.actions.create_tool_button("file.save", label="Kaydet", show_text=True, primary=True)
        top_bar.addWidget(self.save_btn)

    def open_command_palette(self) -> Optional[str]:
        dlg = CommandPaletteDialog(self.actions, self.active_scope(), parent=self)
        dlg.exec()
        return dlg.executed_action_id

    def show_home(self) -> None:
        self.home_tab.refresh()
        self.tabs.setCurrentWidget(self.home_tab)

    def _add_template_from_menu(self) -> None:
        self.show_home()
        self.home_tab.add_template_dialog()

    # ---- Sekme ve Aksan Yönetimi ----

    def _tab_icon_name(self, widget: QWidget) -> str:
        return {
            "HomeTab": "home",
            "DocumentEditorTab": "file-text",
            "SpreadsheetEditorTab": "sheet",
            "SlideEditorTab": "presentation",
            "NotesEditorTab": "notebook-pen",
            "PdfViewerTab": "book-open",
        }.get(type(widget).__name__, "file-text")

    def _register_tab(self, widget: QWidget, closable: bool = True) -> None:
        idx = self.tabs.addTab(widget, widget.display_title())
        scope = self.widget_scope(widget)
        self.tabs.setTabIcon(idx, icons.icon(self._tab_icon_name(widget), doc_accent(scope, self._dark_mode)))
        if not closable:
            bar = self.tabs.tabBar()
            bar.setTabButton(idx, QTabBar.ButtonPosition.RightSide, None)
            bar.setTabButton(idx, QTabBar.ButtonPosition.LeftSide, None)
        self.tabs.setCurrentIndex(idx)
        widget.modified_changed.connect(lambda _=False, w=widget: self._on_widget_modified(w))
        widget.status_message.connect(self.status_bar.showMessage)

    def _on_widget_modified(self, widget: QWidget) -> None:
        self._refresh_tab_title(widget)
        if widget is self.tabs.currentWidget():
            self._update_status_indicators()

    def _refresh_tab_title(self, widget: QWidget) -> None:
        idx = self.tabs.indexOf(widget)
        if idx >= 0:
            self.tabs.setTabText(idx, widget.display_title())

    def _refresh_tab_icons(self) -> None:
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            scope = self.widget_scope(w)
            self.tabs.setTabIcon(i, icons.icon(self._tab_icon_name(w), doc_accent(scope, self._dark_mode)))

    def _on_tab_changed(self, _index: int) -> None:
        scope = self.active_scope()
        self._apply_stylesheet_for_scope(scope)
        self.actions.sync_widgets(scope)
        self._update_status_indicators()
        if self.tabs.currentWidget() is self.home_tab:
            self.home_tab.refresh()

    def _apply_stylesheet_for_scope(self, scope: str) -> None:
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(build_stylesheet(self._dark_mode, active_scope=scope, density=self._density))

    def _update_status_indicators(self) -> None:
        w = self.tabs.currentWidget()
        scope = self.widget_scope(w)
        if w is None or scope == "home":
            self.save_status_label.setText("Ev Ekranı")
            self.save_status_label.setObjectName("mutedLabel")
            self.backup_status_label.setText("")
        elif scope == "pdf":
            self.save_status_label.setText("PDF · Salt okunur")
            self.save_status_label.setObjectName("mutedLabel")
            fp = getattr(w, "filepath", None)
            self.backup_status_label.setText("Yedek var" if has_backup_for(fp) else "")
        else:
            fp = getattr(w, "filepath", None)
            last_saved = getattr(w, "_last_saved_at", None)
            if getattr(w, "is_modified", False):
                self.save_status_label.setText("Kaydedilmemiş değişiklik")
                self.save_status_label.setObjectName("statusWarn")
            elif last_saved:
                self.save_status_label.setText(f"Kaydedildi {last_saved}")
                self.save_status_label.setObjectName("statusOk")
            elif fp:
                self.save_status_label.setText("Kaydedildi")
                self.save_status_label.setObjectName("statusOk")
            else:
                self.save_status_label.setText("Yeni belge")
                self.save_status_label.setObjectName("mutedLabel")
            self.backup_status_label.setText("Yedek var" if has_backup_for(fp) else "")
        self.save_status_label.style().unpolish(self.save_status_label)
        self.save_status_label.style().polish(self.save_status_label)

    # ---- Belge Oluşturma, Açma ve Şablon Kopyası (B2 + B7) ----

    def new_document(self, filepath: Optional[str] = None) -> DocumentEditorTab:
        tab = DocumentEditorTab(filepath=filepath, parent=self)
        self._register_tab(tab)
        return tab

    def new_spreadsheet(self, filepath: Optional[str] = None) -> SpreadsheetEditorTab:
        tab = SpreadsheetEditorTab(filepath=filepath, parent=self)
        self._register_tab(tab)
        return tab

    def new_presentation(self, filepath: Optional[str] = None) -> SlideEditorTab:
        tab = SlideEditorTab(filepath=filepath, parent=self)
        self._register_tab(tab)
        return tab

    def new_note(self, filepath: Optional[str] = None) -> NotesEditorTab:
        tab = NotesEditorTab(filepath=filepath, parent=self)
        self._register_tab(tab)
        return tab

    def open_pdf(self, filepath: str) -> PdfViewerTab:
        tab = PdfViewerTab(filepath=filepath, parent=self)
        self._register_tab(tab)
        return tab

    def open_pdf_dialog(self) -> None:
        filepath, _ = QFileDialog.getOpenFileName(
            self, "PDF Dosyası Aç", "", "PDF Dosyası (*.pdf)"
        )
        if filepath:
            self.open_by_path(filepath)

    def _find_open_tab(self, filepath: str) -> Optional[int]:
        norm = os.path.normcase(os.path.abspath(filepath))
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            fp = getattr(w, "filepath", None)
            if fp and os.path.normcase(os.path.abspath(fp)) == norm:
                return i
        return None

    def open_file(self) -> None:
        filepath, _ = QFileDialog.getOpenFileName(
            self,
            "Ofis Dosyası Aç",
            "",
            "Tüm EFOS-Ofis Dosyaları (*.docx *.xlsx *.xlsm *.csv *.pptx *.pdf *.md *.txt);;"
            "Word (*.docx);;Excel (*.xlsx *.xlsm *.csv);;PowerPoint (*.pptx);;PDF (*.pdf);;Notlar (*.md *.txt)",
        )
        if filepath:
            self.open_by_path(filepath)

    def open_by_path(self, filepath: str, *, record_recent: bool = True) -> Optional[QWidget]:
        if not filepath or not os.path.isfile(filepath):
            QMessageBox.warning(self, "Dosya Bulunamadı", f"Dosya bulunamadı:\n{filepath}")
            return None

        existing_idx = self._find_open_tab(filepath)
        if existing_idx is not None:
            self.tabs.setCurrentIndex(existing_idx)
            if record_recent:
                self.store.record_recent(filepath)
                self.home_tab.refresh()
            return self.tabs.widget(existing_idx)

        ext = os.path.splitext(filepath)[1].lower()
        try:
            if ext == ".docx":
                tab = self.new_document(filepath)
            elif ext in (".xlsx", ".xlsm", ".csv"):
                tab = self.new_spreadsheet(filepath)
            elif ext == ".pptx":
                tab = self.new_presentation(filepath)
            elif ext == ".pdf":
                tab = self.open_pdf(filepath)
            elif ext in (".md", ".txt"):
                tab = self.new_note(filepath)
            else:
                QMessageBox.warning(self, "Desteklenmeyen Format", f"Desteklenmeyen dosya türü: {ext}")
                return None
        except Exception as exc:
            QMessageBox.critical(self, "Açma Hatası", f"Dosya açılamadı:\n{exc}")
            return None

        if record_recent:
            self.store.record_recent(filepath)
            self.home_tab.refresh()
        self._update_status_indicators()
        return tab

    def open_from_template(self, template_path: str) -> Optional[QWidget]:
        """Şablondan orijinal dosyaya dokunmadan yeni bir kopya belge açar (B7)."""
        if not template_path or not os.path.isfile(template_path):
            QMessageBox.warning(self, "Şablon Bulunamadı", f"Şablon bulunamadı:\n{template_path}")
            self.home_tab.refresh()
            return None
        ext = os.path.splitext(template_path)[1].lower()
        try:
            if ext == ".docx":
                tab = self.new_document(template_path)
            elif ext in (".xlsx", ".xlsm"):
                tab = self.new_spreadsheet(template_path)
            elif ext == ".pptx":
                tab = self.new_presentation(template_path)
            else:
                QMessageBox.warning(self, "Desteklenmeyen Şablon", f"Desteklenmeyen şablon türü: {ext}")
                return None
        except Exception as exc:
            QMessageBox.critical(self, "Şablon Açma Hatası", f"Şablon açılamadı:\n{exc}")
            return None

        tab.detach_as_template_copy(template_path)
        self._refresh_tab_title(tab)
        self._update_status_indicators()
        return tab

    # ---- Sürükle-Bırak Açma (B2) ----

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile() and os.path.splitext(url.toLocalFile())[1].lower() in SUPPORTED_OPEN_EXTS:
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        opened = 0
        for url in event.mimeData().urls():
            if not url.isLocalFile():
                continue
            path = url.toLocalFile()
            if os.path.isfile(path) and os.path.splitext(path)[1].lower() in SUPPORTED_OPEN_EXTS:
                if self.open_by_path(path) is not None:
                    opened += 1
        if opened:
            event.acceptProposedAction()
        else:
            event.ignore()

    # ---- Araçlar ----

    def merge_pdf_tool(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "Birleştirilecek PDF Dosyalarını Seçin", "", "PDF Dosyası (*.pdf)"
        )
        if len(files) < 2:
            return
        out, _ = QFileDialog.getSaveFileName(
            self, "Birleştirilmiş PDF'yi Kaydet", "birlestirilmis.pdf", "PDF Dosyası (*.pdf)"
        )
        if not out:
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"
        try:
            total = merge_pdfs(files, out)
            self.status_bar.showMessage(f"{len(files)} PDF ({total} sayfa) birleştirildi: {os.path.basename(out)}")
            self.open_by_path(out)
        except Exception as exc:
            QMessageBox.critical(self, "Birleştirme Hatası", str(exc))

    def extract_zip_tool(self) -> None:
        archive, _ = QFileDialog.getOpenFileName(
            self,
            "Ayıklanacak Arşiv Dosyasını Seçin",
            "",
            "Arşiv Dosyaları (*.zip *.tar *.tar.gz *.tgz *.tar.bz2 *.tar.xz)",
        )
        if not archive:
            return
        out_dir = QFileDialog.getExistingDirectory(self, "Ayıklanacak Hedef Klasörü Seçin")
        if not out_dir:
            return
        try:
            res = extract_archive(archive, out_dir)
            self.status_bar.showMessage(
                f"Arşiv ayıklandı ({res['extracted_count']} dosya): {out_dir}"
            )
            QMessageBox.information(
                self,
                "Arşiv Ayıklandı",
                f"{res['extracted_count']} dosya başarıyla ayıklandı:\n{out_dir}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Arşiv Ayıklama Hatası", str(exc))

    def create_zip_tool(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "ZIP İçine Eklenecek Dosyaları Seçin", "", "Tüm Dosyalar (*.*)"
        )
        if not files:
            return
        out_zip, _ = QFileDialog.getSaveFileName(
            self, "ZIP Dosyasını Kaydet", "arsiv.zip", "ZIP Arşivi (*.zip)"
        )
        if not out_zip:
            return
        if not out_zip.lower().endswith(".zip"):
            out_zip += ".zip"
        try:
            res = create_zip(files, out_zip)
            self.status_bar.showMessage(
                f"ZIP oluşturuldu ({res['file_count']} dosya): {os.path.basename(out_zip)}"
            )
            QMessageBox.information(
                self,
                "ZIP Oluşturuldu",
                f"{res['file_count']} dosya sıkıştırıldı:\n{out_zip}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "ZIP Oluşturma Hatası", str(exc))

    def open_antigravity_dialog(self) -> None:
        dlg = _AntigravityDialog(self)
        dlg.exec()

    def save_widget(self, w: Optional[QWidget], force_dialog: bool = False) -> bool:
        """Tüm kaydetme yolları (Ctrl+S, Farklı Kaydet, sekme kapatma, çıkış) için tek giriş noktası."""
        if w is None or not hasattr(w, "save_file"):
            self.status_bar.showMessage("Bu sekme salt okunurdur.")
            return False
        # Şablon kasasındaki bir dosyanın doğrudan üzerine yazılmasını engelle (B7)
        prev_fp = getattr(w, "filepath", None)
        if prev_fp and self.vault.is_inside_vault(prev_fp):
            force_dialog = True
            w.filepath = None
        try:
            saved = bool(w.save_file(force_dialog=force_dialog))
        except Exception as exc:
            QMessageBox.critical(self, "Kaydetme Hatası", f"Dosya kaydedilemedi:\n{exc}")
            return False
        if saved:
            w._last_saved_at = datetime.now().strftime("%H:%M")
            if getattr(w, "filepath", None):
                self.store.record_recent(w.filepath)
                self.home_tab.refresh()
            self._refresh_tab_title(w)
            self._update_status_indicators()
        return saved

    def save_current(self, force_dialog: bool = False) -> bool:
        return self.save_widget(self.tabs.currentWidget(), force_dialog=force_dialog)

    def _start_active_slideshow(self) -> None:
        w = self.tabs.currentWidget()
        if isinstance(w, SlideEditorTab):
            w.start_slideshow()

    def close_tab(self, index: int) -> None:
        w = self.tabs.widget(index)
        if w is None or w is self.home_tab:
            return
        if getattr(w, "is_modified", False):
            reply = QMessageBox.question(
                self,
                "Kaydedilmemiş Değişiklikler",
                f"'{self.tabs.tabText(index)}' kaydedilmedi. Kaydetmek ister misiniz?",
                QMessageBox.StandardButton.Yes
                | QMessageBox.StandardButton.No
                | QMessageBox.StandardButton.Cancel,
            )
            if reply == QMessageBox.StandardButton.Cancel:
                return
            if reply == QMessageBox.StandardButton.Yes:
                if not self.save_widget(w, force_dialog=False):
                    return
        if isinstance(w, PdfViewerTab):
            w._reader.close()
        self.tabs.removeTab(index)

    # ---- Tema ve Yoğunluk (B8-Çekirdek) ----

    def apply_theme(self, dark: bool, *, persist: bool = True) -> None:
        self._dark_mode = bool(dark)
        if persist:
            self.store.dark_mode = self._dark_mode
        app = QApplication.instance()
        if app is not None:
            app.setPalette(theme_palette(self._dark_mode))
            app.setStyleSheet(
                build_stylesheet(self._dark_mode, active_scope=self.active_scope(), density=self._density)
            )
        icons.refresh(self._dark_mode)
        icons.set_icon(self.theme_btn, "sun" if self._dark_mode else "moon")
        self.theme_btn.setToolTip("Açık temaya geç" if self._dark_mode else "Koyu Antrasit temaya geç")
        self._refresh_tab_icons()
        self.home_tab.set_theme_mode(self._dark_mode)
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, SpreadsheetEditorTab):
                w._refresh_charts()

    def toggle_theme(self) -> None:
        self.apply_theme(not self._dark_mode)

    def apply_density(self, density: str, *, persist: bool = True) -> None:
        if density not in ("comfortable", "compact"):
            return
        self._density = density
        if persist:
            self.store.density = density
        self._apply_stylesheet_for_scope(self.active_scope())
        row_h = 22 if density == "compact" else 26
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, SpreadsheetEditorTab):
                for j in range(w.sheet_tabs.count()):
                    sv = w.sheet_tabs.widget(j)
                    if hasattr(sv, "verticalHeader"):
                        sv.verticalHeader().setDefaultSectionSize(row_h)
        label = "Sıkı" if density == "compact" else "Rahat"
        self.status_bar.showMessage(f"Görünüm yoğunluğu: {label}")

    def toggle_density(self) -> None:
        self.apply_density("compact" if self._density == "comfortable" else "comfortable")

    def toggle_session_restore(self) -> None:
        new_val = not self.store.session_restore_enabled
        self.store.session_restore_enabled = new_val
        self.home_tab.session_chk.setChecked(new_val)
        self.status_bar.showMessage(
            f"Açılışta oturum geri yükleme: {'açık' if new_val else 'kapalı'}"
        )

    def open_filepaths(self) -> List[str]:
        paths: List[str] = []
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            fp = getattr(w, "filepath", None)
            if fp and os.path.isfile(fp):
                paths.append(fp)
        return paths

    def _show_about(self) -> None:
        QMessageBox.information(
            self,
            "EFOS-Ofis Hakkında",
            f"EFOS-Ofis v{APP_VERSION}\n\n"
            "• Ev Ekranı, Son Dosyalar, Sabitleme ve Oturum Geri Yükleme\n"
            "• İçeriksiz Kişisel Şablon Kasası (.docx / .xlsx / .pptx)\n"
            "• Komut Paleti (Ctrl+K / Ctrl+Shift+P) ve Belge Aksan Teması\n"
            "• Belge Düzenleyici (.docx / PDF aktarma)\n"
            "• Tablo ve Hesaplama (.xlsx / CSV, Türkçe-İngilizce formüller)\n"
            "• Sunu Düzenleyici (.pptx ve F5 Tam Ekran Sunum)\n"
            "• Dahili PDF Okuyucu + Birleştirme/Ayırma + ZIP Araçları\n"
            "• Google Antigravity MCP Sunucusu",
        )

    def closeEvent(self, event) -> None:
        for i in range(self.tabs.count() - 1, -1, -1):
            w = self.tabs.widget(i)
            if w is self.home_tab:
                continue
            if getattr(w, "is_modified", False):
                self.tabs.setCurrentIndex(i)
                reply = QMessageBox.question(
                    self,
                    "Çıkış Onayı",
                    f"'{self.tabs.tabText(i)}' kaydedilmedi. Kapatmadan önce kaydetmek ister misiniz?",
                    QMessageBox.StandardButton.Yes
                    | QMessageBox.StandardButton.No
                    | QMessageBox.StandardButton.Cancel,
                )
                if reply == QMessageBox.StandardButton.Cancel:
                    event.ignore()
                    return
                if reply == QMessageBox.StandardButton.Yes:
                    if not self.save_widget(w, force_dialog=False):
                        event.ignore()
                        return
        # Kapanmadan önce açık dosya oturumunu kaydet (B2)
        self.store.save_session(self.open_filepaths())
        for i in range(self.tabs.count() - 1, -1, -1):
            w = self.tabs.widget(i)
            if isinstance(w, PdfViewerTab):
                w._reader.close()
        event.accept()


def _screenshot_check(window: "EfosOfisWindow", app: QApplication, args: list) -> int:
    """Derleme denetimi: --efos-ekran <klasör> <dosyalar...> verilen dosyaları açar,
    her sekmenin açık ve koyu tema ekran görüntüsünü kaydeder ve çıkar (CI için)."""
    out_dir = args[0]
    os.makedirs(out_dir, exist_ok=True)
    for path in args[1:]:
        if os.path.isfile(path):
            window.open_by_path(path)
    # CI en az 12 ekran görüntüsü (6 sekme × 2 tema) bekler
    if window.tabs.count() < 6:
        window.new_document()
        window.new_spreadsheet()
    window.resize(1440, 900)
    app.processEvents()
    for dark in (False, True):
        window.apply_theme(dark, persist=False)
        for i in range(window.tabs.count()):
            window.tabs.setCurrentIndex(i)
            for _ in range(3):
                app.processEvents()
            name = f"{'koyu' if dark else 'acik'}_{i}.png"
            window.grab().save(os.path.join(out_dir, name))
    return 0


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("EFOS-Ofis")
    if "--efos-ekran" in sys.argv:
        idx = sys.argv.index("--efos-ekran")
        window = EfosOfisWindow(restore_session=False)
        return _screenshot_check(window, app, sys.argv[idx + 1:])

    window = EfosOfisWindow()
    window.show()

    for arg in sys.argv[1:]:
        if os.path.isfile(arg):
            window.open_by_path(arg)

    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
