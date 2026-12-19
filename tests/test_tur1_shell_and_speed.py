"""EFOS-Ofis v2.4 Tur 1 (B8-Çekirdek + B1 + B2 + B7) kabul ölçütü testleri."""

from __future__ import annotations

import ast
import hashlib
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from PyQt6.QtWidgets import QApplication, QFileDialog, QMessageBox

from core.docx_engine import save_html_to_docx
from core.pptx_engine import SlideData, save_pptx
from core.text_tr import tr_fold, tr_matches
from core.workspace_store import WorkspaceStore, has_backup_for
from core.xlsx_engine import CellData, SheetData, save_xlsx
from main import EfosOfisWindow
from ui.action_registry import ActionRegistry, ActionSpec
from ui.command_palette import CommandPaletteDialog
from ui.theme import PALETTES, build_stylesheet, doc_accent


def _app() -> QApplication:
    inst = QApplication.instance()
    return inst if inst is not None else QApplication(["efos-test"])


def _sha256(path: str) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


class TestB1ActionRegistryAndPalette(unittest.TestCase):
    def test_turkish_case_folding_and_search(self) -> None:
        self.assertEqual(tr_fold("ÇEVİR"), "çevir")
        self.assertEqual(tr_fold("IŞIK"), "ışık")
        self.assertEqual(tr_fold("İSTANBUL"), "istanbul")
        self.assertTrue(tr_matches("çevir", "PDF'ye ÇEVİR"))
        self.assertTrue(tr_matches("ÇEVİR", "Belgeyi çevir"))
        self.assertTrue(tr_matches("ışık", "IŞIK ve Tema"))
        self.assertTrue(tr_matches("IŞIK", "ışık modu"))
        self.assertTrue(tr_matches("birlestir", "PDF Dosyalarını Birleştir"))

    def test_scope_filtering_and_single_registry_execution(self) -> None:
        calls = []
        reg = ActionRegistry()
        reg.register(ActionSpec("g.save", "Kaydet", "Dosya", lambda: calls.append("save"), scopes=("global",)))
        reg.register(ActionSpec("d.find", "Bul ve Değiştir", "Belge", lambda: calls.append("find"), scopes=("doc",)))
        reg.register(ActionSpec("s.sum", "Otomatik Toplam", "Tablo", lambda: calls.append("sum"), scopes=("sheet",)))

        doc_ids = {a.id for a in reg.available_actions("doc")}
        sheet_ids = {a.id for a in reg.available_actions("sheet")}
        self.assertEqual(doc_ids, {"g.save", "d.find"})
        self.assertEqual(sheet_ids, {"g.save", "s.sum"})

        self.assertFalse(reg.trigger("s.sum", active_scope="doc"))
        self.assertTrue(reg.trigger("d.find", active_scope="doc"))
        self.assertEqual(calls, ["find"])
        self.assertEqual(reg.recent_ids[0], "d.find")

    def test_command_palette_speed_and_focus_restore(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            win = EfosOfisWindow(state_dir=tmp, restore_session=False)
            doc_tab = win.new_document()
            win.show()
            doc_tab.editor.setFocus()
            app.processEvents()

            t0 = time.perf_counter()
            dlg = CommandPaletteDialog(win.actions, win.active_scope(), parent=win)
            elapsed_ms = (time.perf_counter() - t0) * 1000.0
            self.assertLess(elapsed_ms, 250.0)

            dlg.search_input.setText("ÇEVİR")
            matched_ids = [
                dlg.results_list.item(i).data(256)  # Qt.ItemDataRole.UserRole == 256
                for i in range(dlg.results_list.count())
            ]
            self.assertIn("doc.export_pdf", matched_ids)
            # Tablo komutu Belge sekmesinde görünmemeli
            self.assertNotIn("sheet.auto_sum", matched_ids)

            dlg.reject()
            app.processEvents()
            win.close()


class TestB2WorkspaceStoreAndSession(unittest.TestCase):
    def test_recent_files_pinning_and_corrupt_json_resilience(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            store = WorkspaceStore(state_dir=tmp)
            paths = []
            for i in range(18):
                p = os.path.join(tmp, f"belge_{i:02d}.docx")
                Path(p).write_text("x", encoding="utf-8")
                paths.append(p)
                store.record_recent(p)

            # En az 15 kayıt kalıcı
            reloaded = WorkspaceStore(state_dir=tmp)
            self.assertGreaterEqual(len(reloaded.get_recent_files()), 15)

            # Eski bir dosyayı sabitle -> listenin en üstünde olmalı
            pinned_target = paths[0]
            self.assertTrue(reloaded.toggle_pin(pinned_target))
            ordered = reloaded.get_recent_files()
            self.assertEqual(ordered[0].path, os.path.abspath(pinned_target))
            self.assertTrue(ordered[0].pinned)

            # Bozuk JSON çökertmemeli
            Path(store.state_file).write_text("{bozuk json", encoding="utf-8")
            broken_store = WorkspaceStore(state_dir=tmp)
            self.assertEqual(broken_store.get_recent_files(), [])

    def test_session_restore_and_window_reopen(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            state_dir = os.path.join(tmp, "state")
            doc_p = os.path.join(tmp, "rapor.docx")
            xls_p = os.path.join(tmp, "butce.xlsx")
            save_html_to_docx("<p>Oturum Testi</p>", doc_p)
            save_xlsx([SheetData(name="Sayfa1", cells={(0, 0): CellData(raw="100")})], xls_p)

            win1 = EfosOfisWindow(state_dir=state_dir, restore_session=False)
            win1.open_by_path(doc_p)
            win1.open_by_path(xls_p)
            win1.close()
            app.processEvents()

            win2 = EfosOfisWindow(state_dir=state_dir, restore_session=True)
            restored_paths = {os.path.abspath(p) for p in win2.open_filepaths()}
            self.assertIn(os.path.abspath(doc_p), restored_paths)
            self.assertIn(os.path.abspath(xls_p), restored_paths)
            win2.close()
            app.processEvents()


class TestB7TemplateVaultAndB8Tokens(unittest.TestCase):
    def test_empty_vault_and_read_only_template_copy(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            state_dir = os.path.join(tmp, "state")
            win = EfosOfisWindow(state_dir=state_dir, restore_session=False)
            # Başlangıçta şablon kasası tamamen içeriksiz/boş olmalı
            self.assertEqual(win.vault.list_templates(), [])

            src_doc = os.path.join(tmp, "dilekce_sablon.docx")
            src_xls = os.path.join(tmp, "mutabakat_sablon.xlsx")
            src_ppt = os.path.join(tmp, "sunum_sablon.pptx")
            save_html_to_docx("<p><b>Şablon İçeriği</b></p>", src_doc)
            save_xlsx([SheetData(name="Sayfa1", cells={(0, 0): CellData(raw="Tutar")})], src_xls)
            save_pptx([SlideData(title="Kapak", body="Alt Başlık", layout="title")], src_ppt)

            t_doc = win.vault.add_template(src_doc)
            t_xls = win.vault.add_template(src_xls)
            t_ppt = win.vault.add_template(src_ppt)
            self.assertEqual(len(win.vault.list_templates()), 3)
            self.assertEqual(len(win.vault.list_templates(kind_filter="doc")), 1)
            self.assertTrue(win.vault.is_inside_vault(t_doc.path))

            orig_hash = _sha256(t_doc.path)
            tab = win.open_from_template(t_doc.path)
            self.assertIsNotNone(tab)
            self.assertIsNone(tab.filepath)
            self.assertTrue(tab.is_modified)
            self.assertIn("(Yeni)", tab.display_title())
            # Orijinal şablon dosyası bayt düzeyinde değişmedi
            self.assertEqual(_sha256(t_doc.path), orig_hash)

            # Yeni dosyaya kaydetme orijinale dokunmadan çalışmalı
            new_out = os.path.join(tmp, "yeni_belge.docx")
            tab.filepath = new_out
            self.assertTrue(win.save_current(force_dialog=False))
            self.assertTrue(os.path.isfile(new_out))
            self.assertEqual(_sha256(t_doc.path), orig_hash)
            win.close()
            app.processEvents()

    def test_direct_vault_file_close_and_save_preserves_template(self) -> None:
        """Kasadaki şablon doğrudan Aç ile açılıp değiştirilse bile kapat-kaydet şablona yazmamalı."""
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            state_dir = os.path.join(tmp, "state")
            win = EfosOfisWindow(state_dir=state_dir, restore_session=False)

            src_doc = os.path.join(tmp, "sozlesme_sablon.docx")
            save_html_to_docx("<p>Orijinal Şablon Metni</p>", src_doc)
            t_doc = win.vault.add_template(src_doc)
            orig_hash = _sha256(t_doc.path)

            # 1) Sekme kapatma (close_tab) yolunda "Kaydet" -> Farklı Kaydet'e yönlendirmeli
            tab1 = win.open_by_path(t_doc.path)
            self.assertIsNotNone(tab1)
            tab1.editor.setPlainText("Değiştirilmiş içerik 1")
            app.processEvents()
            self.assertTrue(tab1.is_modified)

            saved_copy_1 = os.path.join(tmp, "kopya_close_tab.docx")
            idx1 = win.tabs.indexOf(tab1)
            with (
                patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes),
                patch.object(
                    QFileDialog, "getSaveFileName", return_value=(saved_copy_1, "Word Belgesi (*.docx)")
                ) as mock_dlg1,
            ):
                win.close_tab(idx1)
            self.assertEqual(mock_dlg1.call_count, 1)
            self.assertTrue(os.path.isfile(saved_copy_1))
            self.assertEqual(_sha256(t_doc.path), orig_hash)

            # 2) Pencere kapatma (closeEvent) yolunda "Kaydet" -> Farklı Kaydet'e yönlendirmeli
            tab2 = win.open_by_path(t_doc.path)
            self.assertIsNotNone(tab2)
            tab2.editor.setPlainText("Değiştirilmiş içerik 2")
            app.processEvents()
            self.assertTrue(tab2.is_modified)

            saved_copy_2 = os.path.join(tmp, "kopya_close_event.docx")
            with (
                patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes),
                patch.object(
                    QFileDialog, "getSaveFileName", return_value=(saved_copy_2, "Word Belgesi (*.docx)")
                ) as mock_dlg2,
            ):
                win.close()
                app.processEvents()
            self.assertEqual(mock_dlg2.call_count, 1)
            self.assertTrue(os.path.isfile(saved_copy_2))
            self.assertEqual(_sha256(t_doc.path), orig_hash)

    def test_core_layer_has_no_ui_dependency(self) -> None:
        """core/ paketindeki hiçbir modül ui katmanına bağımlı olmamalı."""
        core_dir = Path(__file__).resolve().parent.parent / "core"
        for py_file in sorted(core_dir.glob("*.py")):
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        self.assertFalse(
                            alias.name == "ui" or alias.name.startswith("ui."),
                            f"{py_file.name} ui modülünü içe aktarıyor: {alias.name}",
                        )
                elif isinstance(node, ast.ImportFrom) and node.module:
                    self.assertFalse(
                        node.module == "ui" or node.module.startswith("ui."),
                        f"{py_file.name} ui modülünden içe aktarıyor: {node.module}",
                    )

    def test_b8_anthracite_tokens_accents_and_backup_indicator(self) -> None:
        app = _app()
        # Koyu Antrasit token doğrulaması
        self.assertEqual(PALETTES["dark"]["window"], "#1E1F22")
        self.assertEqual(PALETTES["dark"]["input"], "#18191C")
        self.assertEqual(doc_accent("doc", False), "#2B6CB0")
        self.assertEqual(doc_accent("sheet", False), "#1E7E4E")
        self.assertEqual(doc_accent("slide", False), "#C85A24")
        self.assertEqual(doc_accent("pdf", False), "#B83232")
        self.assertEqual(doc_accent("denk", True), "#8B7CE8")
        qss_dark = build_stylesheet(dark=True, active_scope="sheet", density="compact")
        self.assertIn("#3FB978", qss_dark)
        self.assertIn("#1E1F22", qss_dark)

        with tempfile.TemporaryDirectory() as tmp:
            f = os.path.join(tmp, "veri.xlsx")
            save_xlsx([SheetData(name="Sayfa1", cells={(0, 0): CellData(raw="1")})], f)
            self.assertFalse(has_backup_for(f))
            Path(f"{f}.efos-yedek.20261219-223000").write_bytes(b"yedek")
            self.assertTrue(has_backup_for(f))

            win = EfosOfisWindow(state_dir=os.path.join(tmp, "st"), restore_session=False)
            win.open_by_path(f)
            self.assertEqual(win.active_scope(), "sheet")
            self.assertEqual(win.backup_status_label.text(), "Yedek var")
            win.toggle_theme()
            self.assertTrue(win._dark_mode)
            win.toggle_density()
            self.assertEqual(win._density, "compact")
            win.close()
            app.processEvents()


if __name__ == "__main__":
    unittest.main()
