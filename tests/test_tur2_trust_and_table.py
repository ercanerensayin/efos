"""EFOS-Ofis v2.4 Tur 2 (B3 + B4 + B5 + Ev Ekranı pin düzeltmesi) kabul ölçütü testleri."""

from __future__ import annotations

import ast
from decimal import Decimal
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from unittest.mock import patch

from PIL import Image

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from PyQt6.QtWidgets import QApplication, QLabel, QMessageBox, QPushButton, QTableWidgetSelectionRange

from core.agent_journal import AgentJournal
from core.backup_manager import (
    BackupManager,
    DESKTOP_BACKUP_COOLDOWN_SECONDS,
    DESKTOP_BACKUP_MAX_PER_FILE,
    RecoveryManager,
    is_efos_backup_filename,
)
from core.docx_engine import save_html_to_docx
from core.pdf_engine import create_pdf_document
from core.pptx_engine import SlideData, save_pptx
from core.sayi_tr import (
    SayiBicimi,
    format_cell_display,
    format_tr_kurus,
    format_tr_number,
    guess_column_format,
    parse_tr_decimal,
    parse_tr_kurus,
)
from core.xlsx_engine import CellData, SheetData, save_xlsx
from main import EfosOfisWindow
from mcp_server.efos_mcp_server import TOOLS_SPEC, WRITE_TOOL_NAMES, handle_rpc_request
from ui.command_palette import CommandPaletteDialog
from ui.sheet_editor import FORMULA_ERROR_HINTS, formula_suggestions


def _app() -> QApplication:
    inst = QApplication.instance()
    return inst if inst is not None else QApplication(["efos-test"])


def _sha256(path: str) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _call_mcp(tool_name: str, arguments: dict, req_id: int = 100) -> dict:
    resp = handle_rpc_request(
        {
            "jsonrpc": "2.0",
            "id": req_id,
            "method": "tools/call",
            "params": {"name": tool_name, "arguments": arguments},
        }
    )
    assert resp is not None
    if resp["result"].get("isError"):
        raise AssertionError(f"{tool_name} hata: {resp['result']['content'][0]['text']}")
    return json.loads(resp["result"]["content"][0]["text"])


class TestB5TurkishNumberParser(unittest.TestCase):
    """Denk Cozumleme/TutarCozucu.cs ile birebir uyumlu Türkçe sayı çözücü testleri."""

    def test_denk_tutar_cozucu_vectors(self) -> None:
        # Denk.Testler/Program.cs + Claude'un 7 zorunlu vektörü
        cases = [
            ("1.250,50", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("-1.250,50", SayiBicimi.OTOMATIK, Decimal("-1250.50"), -125050),
            ("(1.250,50)", SayiBicimi.OTOMATIK, Decimal("-1250.50"), -125050),
            ("1250.50", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("2,5", SayiBicimi.OTOMATIK, Decimal("2.5"), 250),
            ("TL 1.000", SayiBicimi.OTOMATIK, Decimal("1000"), 100000),
            ("00123", SayiBicimi.OTOMATIK, Decimal("123"), 12300),
            ("1,250.50", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("1.250,50 TL", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("₺1.250,50", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("-1250.5", SayiBicimi.OTOMATIK, Decimal("-1250.5"), -125050),
            ("1250,50-", SayiBicimi.OTOMATIK, Decimal("-1250.50"), -125050),
            ("1.250.000", SayiBicimi.OTOMATIK, Decimal("1250000"), 125000000),
            ("1,250,000.75", SayiBicimi.OTOMATIK, Decimal("1250000.75"), 125000075),
            ("1.250", SayiBicimi.OTOMATIK, Decimal("1250"), 125000),
            ("1.250", SayiBicimi.TURKCE, Decimal("1250"), 125000),
            ("1.250", SayiBicimi.INGILIZCE, Decimal("1.250"), 125),
            ("1,25", SayiBicimi.OTOMATIK, Decimal("1.25"), 125),
            ("0,005", SayiBicimi.TURKCE, Decimal("0.005"), 1),
            ("1 250,50", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("1\u00a0250,50\u200b", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
            ("12.345,678", SayiBicimi.TURKCE, Decimal("12345.678"), 1234568),
            ("  42 ", SayiBicimi.OTOMATIK, Decimal("42"), 4200),
            ("1.250,50 TRY", SayiBicimi.OTOMATIK, Decimal("1250.50"), 125050),
        ]
        for raw, mode, expected_dec, expected_kurus in cases:
            with self.subTest(raw=raw, mode=mode):
                self.assertEqual(parse_tr_decimal(raw, mode), expected_dec)
                self.assertEqual(parse_tr_kurus(raw, mode), expected_kurus)

        for invalid in ("", "   ", "abc", "12a", "1,2,3.4.5", "TL"):
            with self.subTest(invalid=invalid):
                self.assertIsNone(parse_tr_decimal(invalid))
                self.assertIsNone(parse_tr_kurus(invalid))

        self.assertEqual(format_tr_kurus(125050), "1.250,50")
        self.assertEqual(format_tr_kurus(-5), "-0,05")
        self.assertEqual(format_tr_number(Decimal("1250.5")), "1.250,5")

    def test_column_format_guess_and_display_masks(self) -> None:
        self.assertEqual(guess_column_format(["1.250,50", "12,00", "3"]), (SayiBicimi.TURKCE, False))
        self.assertEqual(guess_column_format(["1,250.50", "12.00", "3"]), (SayiBicimi.INGILIZCE, False))
        self.assertEqual(guess_column_format(["1.250", "2.500"]), (SayiBicimi.TURKCE, True))

        self.assertEqual(format_cell_display("1250,5", Decimal("1250.5"), "tl"), "1.250,50 ₺")
        self.assertEqual(
            format_cell_display("tr330006100519786457841326", "tr330006100519786457841326", "iban"),
            "TR33 0006 1005 1978 6457 8413 26",
        )
        self.assertEqual(format_cell_display("12345678901", "12345678901", "tckn"), "123*****901")


class TestB3McpTrustTriple(unittest.TestCase):
    """B3: Tüm yazma araçlarında dry_run=True, gizlilik korumalı günlük ve SHA-256 undo_last."""

    def test_all_write_tools_schema_and_dry_run_no_disk_change(self) -> None:
        spec_by_name = {t["name"]: t for t in TOOLS_SPEC}
        for name in WRITE_TOOL_NAMES:
            self.assertIn(name, spec_by_name)
            props = spec_by_name[name]["inputSchema"]["properties"]
            self.assertIn("dry_run", props, f"{name} şemasında dry_run eksik")
            self.assertIs(props["dry_run"]["default"], False)

        with tempfile.TemporaryDirectory() as tmp:
            journal_path = os.path.join(tmp, "journal.jsonl")
            env_patch = {"EFOS_MCP_ALLOWED_DIRS": tmp, "EFOS_AGENT_JOURNAL": journal_path}
            with patch.dict(os.environ, env_patch):
                # Örnek kaynak ve var olan hedef dosyaları hazırla
                src_csv = os.path.join(tmp, "src.csv")
                Path(src_csv).write_text("Ad;Tutar\nKalem;100\n", encoding="utf-8")

                src_xlsx = os.path.join(tmp, "src.xlsx")
                save_xlsx([SheetData(name="Sayfa1", cells={(0, 0): CellData(raw="100")})], src_xlsx)

                src_docx = os.path.join(tmp, "src.docx")
                save_html_to_docx("<p>Merhaba {{AD}}</p>", src_docx)

                src_pptx = os.path.join(tmp, "src.pptx")
                save_pptx([SlideData(title="Kapak", body="İçerik", layout="title")], src_pptx)

                src_pdf = os.path.join(tmp, "src.pdf")
                create_pdf_document(src_pdf, title="Test", paragraphs=["Sayfa 1"])

                src_pdf2 = os.path.join(tmp, "src2.pdf")
                create_pdf_document(src_pdf2, title="Test 2", paragraphs=["Sayfa 2"])

                src_md = os.path.join(tmp, "not.md")
                Path(src_md).write_text("# Eski Not\n", encoding="utf-8")

                src_img = os.path.join(tmp, "resim.png")
                Image.new("RGB", (120, 80), (20, 80, 180)).save(src_img)

                src_zip = os.path.join(tmp, "arsiv.zip")
                _call_mcp("zip_create", {"source_paths": [src_md], "output_zip": src_zip})
                # Günlüğü sıfırla (ön hazırlık kaydını temizle)
                if os.path.exists(journal_path):
                    os.remove(journal_path)

                out_dir_imgs = os.path.join(tmp, "dry_imgs")
                out_dir_zip = os.path.join(tmp, "dry_unzip")

                # 17 yazma aracının tamamı için dry_run=True vakaları
                dry_cases = [
                    ("excel_write", {"filepath": src_xlsx, "rows": [["X", 1]], "dry_run": True}, src_xlsx),
                    ("csv_to_excel", {"input_csv": src_csv, "output_xlsx": src_xlsx, "dry_run": True}, src_xlsx),
                    ("excel_to_csv", {"input_xlsx": src_xlsx, "output_csv": src_csv, "dry_run": True}, src_csv),
                    ("word_write", {"filepath": src_docx, "paragraphs": ["Yeni"], "dry_run": True}, src_docx),
                    ("word_find_replace", {"filepath": src_docx, "find": "{{AD}}", "replace": "Ercan", "dry_run": True}, src_docx),
                    ("pptx_write", {"filepath": src_pptx, "slides": [{"title": "Yeni", "body": "B"}], "dry_run": True}, src_pptx),
                    ("pdf_write", {"filepath": src_pdf, "title": "Yeni", "paragraphs": ["P"], "dry_run": True}, src_pdf),
                    ("pdf_merge", {"input_paths": [src_pdf, src_pdf2], "output_path": src_pdf, "dry_run": True}, src_pdf),
                    ("pdf_split", {"input_path": src_pdf, "output_path": src_pdf2, "start_page": 1, "end_page": 1, "dry_run": True}, src_pdf2),
                    ("pdf_rotate", {"input_path": src_pdf, "output_path": src_pdf2, "angle": 90, "dry_run": True}, src_pdf2),
                    ("pdf_to_images", {"input_path": src_pdf, "output_dir": out_dir_imgs, "dry_run": True}, None),
                    ("pdf_metadata", {"filepath": src_pdf, "updates": {"author": "Test"}, "dry_run": True}, src_pdf),
                    ("zip_extract", {"archive_path": src_zip, "output_dir": out_dir_zip, "dry_run": True}, None),
                    ("zip_create", {"source_paths": [src_md], "output_zip": src_zip, "dry_run": True}, src_zip),
                    ("office_to_pdf", {"input_path": src_docx, "output_pdf": src_pdf, "dry_run": True}, src_pdf),
                    ("markdown_note", {"filepath": src_md, "action": "write", "content": "DEĞİŞTİ", "dry_run": True}, src_md),
                    ("markdown_note", {"filepath": src_md, "action": "append", "content": "EK", "dry_run": True}, src_md),
                    ("image_office_tool", {"input_path": src_img, "output_path": src_img, "action": "resize", "max_width": 40, "dry_run": True}, src_img),
                ]
                self.assertEqual({name for name, _, _ in dry_cases}, set(WRITE_TOOL_NAMES))

                for tool_name, args, target_file in dry_cases:
                    with self.subTest(tool=tool_name, action=args.get("action")):
                        before_names = set(os.listdir(tmp))
                        before_hash = _sha256(target_file) if target_file else None

                        res = _call_mcp(tool_name, args)
                        self.assertEqual(res["status"], "dry_run")
                        self.assertTrue(res["dry_run"])

                        after_names = set(os.listdir(tmp))
                        # Hiç yedek veya yeni dosya oluşmamalı
                        self.assertEqual(before_names, after_names)
                        if target_file:
                            self.assertEqual(_sha256(target_file), before_hash)
                        self.assertFalse(os.path.exists(out_dir_imgs))
                        self.assertFalse(os.path.exists(out_dir_zip))
                        self.assertFalse(os.path.exists(journal_path))

    def test_journal_never_logs_document_content_and_undo_conflict_guard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            journal_path = os.path.join(tmp, "journal.jsonl")
            env_patch = {"EFOS_MCP_ALLOWED_DIRS": tmp, "EFOS_AGENT_JOURNAL": journal_path}
            with patch.dict(os.environ, env_patch):
                doc_p = os.path.join(tmp, "sozlesme.docx")
                save_html_to_docx("<p>SÖZLEŞME_BASLANGIC</p>", doc_p)
                orig_hash = _sha256(doc_p)

                xls_p = os.path.join(tmp, "gizli_tablo.xlsx")
                secret_cell = "COK_GIZLI_HUCRE_884422"
                secret_para = "COK_GIZLI_PARAGRAF_773311"

                _call_mcp(
                    "excel_write",
                    {"filepath": xls_p, "rows": [["Bilgi"], [secret_cell]]},
                )
                _call_mcp(
                    "word_find_replace",
                    {"filepath": doc_p, "find": "SÖZLEŞME_BASLANGIC", "replace": secret_para},
                )

                # Günlük dosyasında hiçbir hücre değeri veya paragraf metni geçmemeli!
                raw_log = Path(journal_path).read_text(encoding="utf-8")
                self.assertNotIn(secret_cell, raw_log)
                self.assertNotIn(secret_para, raw_log)
                self.assertNotIn("SÖZLEŞME_BASLANGIC", raw_log)

                # Elle düzenleme → SHA-256 uyuşmazlığı → force=False reddeder, dosya korunur
                save_html_to_docx("<p>KULLANICI_ELLE_DUZENLEDI</p>", doc_p)
                manual_hash = _sha256(doc_p)
                conflict = _call_mcp("undo_last", {"force": False})
                self.assertEqual(conflict["status"], "conflict")
                self.assertTrue(conflict["requires_force"])
                self.assertEqual(_sha256(doc_p), manual_hash)

                # Açık onay (force=True) → önceki yedeğe birebir döner ve günlükte undo kaydı oluşur
                undone = _call_mcp("undo_last", {"force": True})
                self.assertEqual(undone["status"], "undone")
                self.assertEqual(_sha256(doc_p), orig_hash)
                self.assertTrue(os.path.isfile(undone["safety_backup"]))

                log_res = _call_mcp("agent_log_list", {"limit": 10})
                self.assertEqual(log_res["entries"][0]["kind"], "undo")


class TestB4BackupTimelineAndRecovery(unittest.TestCase):
    """B4: Önbellekli yedek zaman çizelgesi, 14 gün güvenli temizlik ve Kurtarma taslakları."""

    def test_cached_backup_lookup_and_restore_creates_safety_backup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            bm = BackupManager()
            doc = os.path.join(tmp, "rapor.docx")
            Path(doc).write_bytes(b"SURUM_1")
            h1 = _sha256(doc)

            b1 = bm.create_backup(doc)
            self.assertIsNotNone(b1)
            Path(doc).write_bytes(b"SURUM_2")
            h2 = _sha256(doc)

            # Önbellek doğrulaması: art arda çağrılarda tek klasör taraması yapılmalı
            bm.scan_count = 0
            self.assertTrue(bm.has_backup_for(doc))
            self.assertEqual(bm.backup_count(doc), 1)
            self.assertEqual(len(bm.list_backups(doc)), 1)
            self.assertEqual(bm.scan_count, 1)

            # Geri yükleme mevcut SURUM_2'yi önce yedekleyip SURUM_1'e dönmeli
            restored, safety = bm.restore_backup(doc, b1.path)
            self.assertEqual(restored, os.path.abspath(doc))
            self.assertIsNotNone(safety)
            self.assertEqual(_sha256(doc), h1)
            self.assertEqual(_sha256(safety), h2)

    def test_desktop_backup_cooldown_10min_and_max_5_per_file(self) -> None:
        """Masaüstü kayıtlarında 10 dk soğuma ve dosya başına en fazla 5 yedek; MCP muaf."""
        with tempfile.TemporaryDirectory() as tmp:
            bm = BackupManager()
            doc_a = os.path.join(tmp, "musteri_a.docx")
            doc_b = os.path.join(tmp, "musteri_b.docx")
            Path(doc_a).write_bytes(b"A0")
            Path(doc_b).write_bytes(b"B0")

            t0 = 1_766_000_000.0
            # Diğer dosyanın yedeği korunmalı
            b_other = bm.create_backup(doc_b, now=t0)
            self.assertIsNotNone(b_other)

            # 1) 10 dakika soğuma testi
            first = bm.create_backup(
                doc_a,
                min_interval_seconds=DESKTOP_BACKUP_COOLDOWN_SECONDS,
                max_per_file=DESKTOP_BACKUP_MAX_PER_FILE,
                now=t0,
            )
            self.assertIsNotNone(first)
            # 5 dakika sonra -> ikinci yedek alınmamalı
            skipped = bm.create_backup(
                doc_a,
                min_interval_seconds=DESKTOP_BACKUP_COOLDOWN_SECONDS,
                max_per_file=DESKTOP_BACKUP_MAX_PER_FILE,
                now=t0 + 300,
            )
            self.assertIsNone(skipped)
            self.assertEqual(bm.backup_count(doc_a), 1)

            # 10 dk + 1 sn sonra -> yeni yedek alınmalı
            second = bm.create_backup(
                doc_a,
                min_interval_seconds=DESKTOP_BACKUP_COOLDOWN_SECONDS,
                max_per_file=DESKTOP_BACKUP_MAX_PER_FILE,
                now=t0 + 601,
            )
            self.assertIsNotNone(second)
            self.assertEqual(bm.backup_count(doc_a), 2)

            # 2) Dosya başına en fazla 5 yedek sınırı (toplam 7 kayıt -> en yeni 5 kalır)
            created_paths = [first.path, second.path]
            for step in range(2, 7):
                entry = bm.create_backup(
                    doc_a,
                    min_interval_seconds=DESKTOP_BACKUP_COOLDOWN_SECONDS,
                    max_per_file=DESKTOP_BACKUP_MAX_PER_FILE,
                    now=t0 + step * 700,
                )
                self.assertIsNotNone(entry)
                created_paths.append(entry.path)

            remaining = bm.list_backups(doc_a)
            self.assertEqual(len(remaining), 5)
            # En eski 2 yedek silinmiş, en yeni 5 yedek duruyor olmalı
            self.assertFalse(os.path.exists(created_paths[0]))
            self.assertFalse(os.path.exists(created_paths[1]))
            for kept in created_paths[-5:]:
                self.assertTrue(os.path.exists(kept))
            # Başka dosyanın yedeğine dokunulmamış olmalı
            self.assertTrue(os.path.exists(b_other.path))

            # 3) MCP yazmaları sınırdan muaf: arka arkaya 6 yedek alınabilmeli
            mcp_doc = os.path.join(tmp, "mcp_hedef.docx")
            Path(mcp_doc).write_bytes(b"M0")
            for idx in range(6):
                ent = bm.create_backup(mcp_doc, now=t0 + idx)
                self.assertIsNotNone(ent)
            self.assertEqual(bm.backup_count(mcp_doc), 6)

    def test_14_day_cleanup_deletes_only_efos_backups_and_recovery_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            doc_dir = os.path.join(tmp, "belgeler")
            rec_dir = os.path.join(tmp, "Kurtarma")
            os.makedirs(doc_dir)
            os.makedirs(rec_dir)

            now = time.time()
            old_ts = now - 20 * 86400
            fresh_ts = now - 2 * 86400

            old_efos_bak = Path(doc_dir) / "rapor.docx.efos-yedek.20261101-120000"
            fresh_efos_bak = Path(doc_dir) / "rapor.docx.efos-yedek.20261217-120000"
            old_user_doc = Path(doc_dir) / "onemli.docx"
            old_other_file = Path(doc_dir) / "yedek_notum.txt"
            old_rec_draft = Path(rec_dir) / "abc123.efos-kurtarma.docx"
            old_rec_meta = Path(rec_dir) / "efos-kurtarma-abc123.meta.json"
            old_stray_in_rec = Path(rec_dir) / "kullanici_notu.txt"

            for p in (
                old_efos_bak,
                fresh_efos_bak,
                old_user_doc,
                old_other_file,
                old_rec_draft,
                old_rec_meta,
                old_stray_in_rec,
            ):
                p.write_text("veri", encoding="utf-8")

            for p in (old_efos_bak, old_user_doc, old_other_file, old_rec_draft, old_rec_meta, old_stray_in_rec):
                os.utime(p, (old_ts, old_ts))
            os.utime(fresh_efos_bak, (fresh_ts, fresh_ts))

            self.assertTrue(is_efos_backup_filename(old_efos_bak.name))
            self.assertFalse(is_efos_backup_filename(old_user_doc.name))
            self.assertFalse(is_efos_backup_filename(old_other_file.name))

            bm = BackupManager()
            res = bm.cleanup_expired_backups([doc_dir], recovery_dir=rec_dir, max_age_days=14, now=now)
            self.assertEqual(res["deleted_count"], 3)
            self.assertFalse(old_efos_bak.exists())
            self.assertFalse(old_rec_draft.exists())
            self.assertFalse(old_rec_meta.exists())
            # Taze yedek ve kullanıcı dosyalarının HİÇBİRİ silinmemeli
            self.assertTrue(fresh_efos_bak.exists())
            self.assertTrue(old_user_doc.exists())
            self.assertTrue(old_other_file.exists())
            self.assertTrue(old_stray_in_rec.exists())

    def test_crash_recovery_uses_appdata_kurtarma_and_cleans_on_save_and_exit(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            state_dir = os.path.join(tmp, "appdata")
            user_dir = os.path.join(tmp, "kullanici")
            os.makedirs(user_dir)
            doc_p = os.path.join(user_dir, "dilekce.docx")
            save_html_to_docx("<p>İlk Metin</p>", doc_p)

            win1 = EfosOfisWindow(state_dir=state_dir, restore_session=False, autosave_interval_ms=0)
            tab = win1.open_by_path(doc_p)
            tab.editor.setPlainText("Kaydedilmemiş Çökme Verisi")
            app.processEvents()

            written = win1.save_recovery_snapshots()
            self.assertEqual(written, 1)
            # Kullanıcının klasörüne kurtarma dosyası yazılmamış olmalı!
            self.assertEqual(os.listdir(user_dir), ["dilekce.docx"])
            # Taslak yalnızca state_dir/Kurtarma altında olmalı
            rec = RecoveryManager(state_dir)
            drafts = rec.list_recoverable()
            self.assertEqual(len(drafts), 1)
            self.assertTrue(drafts[0].draft_path.startswith(os.path.join(os.path.abspath(state_dir), "Kurtarma")))

            # Çökme simülasyonu: win1 normal kapatılmadan yeni pencere kurtarmalı
            win2 = EfosOfisWindow(state_dir=state_dir, restore_session=False, autosave_interval_ms=0)
            recovered_tab = win2.recover_draft(drafts[0])
            self.assertIsNotNone(recovered_tab)
            self.assertIn("Kaydedilmemiş Çökme Verisi", recovered_tab.editor.toPlainText())
            self.assertTrue(recovered_tab.is_modified)
            self.assertEqual(os.path.abspath(recovered_tab.filepath), os.path.abspath(doc_p))

            # Başarılı kayıtta kurtarma taslağı temizlenmeli
            win2.save_recovery_snapshots()
            self.assertEqual(len(rec.list_recoverable()), 1)
            self.assertTrue(win2.save_widget(recovered_tab, force_dialog=False))
            self.assertEqual(rec.list_recoverable(), [])

            # Normal kapanışta kalan taslaklar temizlenmeli
            recovered_tab.editor.setPlainText("Kapanış testi")
            app.processEvents()
            win2.save_recovery_snapshots()
            self.assertEqual(len(rec.list_recoverable()), 1)
            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
                win2.close()
                app.processEvents()
            self.assertEqual(rec.list_recoverable(), [])

            # win1 kaynaklarını temiz kapat
            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
                win1.close()
                app.processEvents()


class TestB5SpreadsheetAndHomePin(unittest.TestCase):
    """B5 tablo kolaylıkları (Toplam/Ort./Sayım, tamamlama, hata ipucu, maskeler) + Ev Ekranı pin."""

    def test_selection_stats_autocomplete_error_hint_and_non_destructive_formats(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            state_dir = os.path.join(tmp, "state")
            win = EfosOfisWindow(state_dir=state_dir, restore_session=False, autosave_interval_ms=0)
            tab = win.new_spreadsheet()
            sheet = tab._current_sheet()
            assert sheet is not None

            # Karışık Türkçe sayı biçimleri: 1.250,50 + (-250,50) + TL 1.000 + (500,00) = 1.500, Ort = 375
            sheet.set_raw_value(0, 0, "1.250,50")
            sheet.set_raw_value(1, 0, "-250,50")
            sheet.set_raw_value(2, 0, "TL 1.000")
            sheet.set_raw_value(3, 0, "(500,00)")
            app.processEvents()

            t0 = time.perf_counter()
            sheet.setRangeSelected(QTableWidgetSelectionRange(0, 0, 3, 0), True)
            app.processEvents()
            elapsed_ms = (time.perf_counter() - t0) * 1000.0
            self.assertLess(elapsed_ms, 100.0)
            self.assertIn("Toplam: 1.500", tab.summary_label.text())
            self.assertIn("Ortalama: 375", tab.summary_label.text())
            self.assertIn("Sayım: 4", tab.summary_label.text())
            self.assertEqual(win.selection_stats_label.text(), tab.summary_label.text())

            # Formül tamamlama (Türkçe + ASCII yedek)
            _, sug_top = formula_suggestions("=top")
            self.assertIn("TOPLA", sug_top)
            _, sug_dusey = formula_suggestions("=dusey")
            self.assertIn("DÜŞEYARA", sug_dusey)

            # Hatalı formülde Türkçe ipucu
            sheet.set_raw_value(4, 0, "=1/0")
            err_item = sheet.item(4, 0)
            self.assertEqual(err_item.text(), "#SAYI/0!")
            self.assertEqual(err_item.toolTip(), FORMULA_ERROR_HINTS["#SAYI/0!"])

            # Ham değeri bozmayan sayı biçimi galerisi (TL, IBAN, TCKN)
            sheet.set_raw_value(0, 1, "1250,5")
            sheet.set_raw_value(1, 1, "TR330006100519786457841326")
            sheet.set_raw_value(2, 1, "12345678901")

            sheet.clearSelection()
            sheet.setCurrentCell(0, 1)
            tab.apply_display_format("tl")
            self.assertEqual(sheet.item(0, 1).text(), "1.250,50 ₺")
            self.assertEqual(sheet._get_raw_value(0, 1), "1250,5")

            sheet.clearSelection()
            sheet.setCurrentCell(1, 1)
            tab.apply_display_format("iban")
            self.assertEqual(sheet.item(1, 1).text(), "TR33 0006 1005 1978 6457 8413 26")
            self.assertEqual(sheet._get_raw_value(1, 1), "TR330006100519786457841326")

            sheet.clearSelection()
            sheet.setCurrentCell(2, 1)
            tab.apply_display_format("tckn")
            self.assertEqual(sheet.item(2, 1).text(), "123*****901")
            self.assertEqual(sheet._get_raw_value(2, 1), "12345678901")

            # B3 durum çubuğu bağlantısı testi
            doc_p = os.path.join(tmp, "ajan_hedef.docx")
            save_html_to_docx("<p>Eski</p>", doc_p)
            j = AgentJournal(state_dir=state_dir)
            bak = win.backups.create_backup(doc_p)
            j.record_write(
                tool="word_find_replace",
                target_path=doc_p,
                existed_before=True,
                backup_path=bak.path if bak else None,
                counts={"replacements": 1},
            )
            win.refresh_agent_status(force=True)
            self.assertEqual(win.agent_status_btn.text(), "Son ajan işlemi · Geri al")

            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
                win.close()
                app.processEvents()

    def test_home_tab_pin_tooltip_unpinned_vs_pinned(self) -> None:
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            f = os.path.join(tmp, "not.md")
            Path(f).write_text("merhaba", encoding="utf-8")
            win = EfosOfisWindow(state_dir=os.path.join(tmp, "st"), restore_session=False, autosave_interval_ms=0)
            win.store.record_recent(f)
            win.home_tab.refresh()
            app.processEvents()

            pin_btns = [
                b for b in win.home_tab.findChildren(QPushButton)
                if b.toolTip() in ("Sabitle", "Sabitlemeyi kaldır")
            ]
            self.assertEqual(len(pin_btns), 1)
            self.assertEqual(pin_btns[0].toolTip(), "Sabitle")

            win.store.toggle_pin(f)
            win.home_tab.refresh()
            app.processEvents()

            pin_btns_after = [
                b for b in win.home_tab.findChildren(QPushButton)
                if b.toolTip() in ("Sabitle", "Sabitlemeyi kaldır")
            ]
            self.assertEqual(len(pin_btns_after), 1)
            self.assertEqual(pin_btns_after[0].toolTip(), "Sabitlemeyi kaldır")

            win.close()
            app.processEvents()

    def test_command_palette_rows_not_clipped_vertically(self) -> None:
        """Ctrl+K komut paletindeki her satır dikeyde metni kırpmadan göstermeli."""
        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            win = EfosOfisWindow(state_dir=tmp, restore_session=False, autosave_interval_ms=0)
            win.new_document()
            for dark in (False, True):
                for density in ("comfortable", "compact"):
                    win.apply_theme(dark, persist=False)
                    win.apply_density(density, persist=False)
                    dlg = CommandPaletteDialog(win.actions, win.active_scope(), parent=win)
                    dlg.show()
                    app.processEvents()
                    self.assertGreater(dlg.results_list.count(), 10)
                    for i in range(dlg.results_list.count()):
                        item = dlg.results_list.item(i)
                        row_w = dlg.results_list.itemWidget(item)
                        self.assertIsNotNone(row_w)
                        title_lbl = row_w.findChild(QLabel, "paletteTitle")
                        self.assertIsNotNone(title_lbl)
                        rect = dlg.results_list.visualItemRect(item)
                        min_required = title_lbl.fontMetrics().height() + 8
                        self.assertGreaterEqual(
                            rect.height(),
                            min_required,
                            f"Satır {i} kırpılıyor (dark={dark}, density={density}): "
                            f"rect.height={rect.height()} < {min_required}",
                        )
                    dlg.close()
            win.close()
            app.processEvents()

    def test_icon_data_has_no_duplicate_keys_and_sort_deferred(self) -> None:
        """ui/icon_data.py çift anahtar içermemeli; sütun sıralama v2.5'e ertelenmiş olmalı."""
        icon_file = Path(__file__).resolve().parent.parent / "ui" / "icon_data.py"
        tree = ast.parse(icon_file.read_text(encoding="utf-8"), filename=str(icon_file))
        dict_node = next(
            n.value for n in ast.walk(tree) if isinstance(n, ast.Assign) and isinstance(n.value, ast.Dict)
        )
        keys = [k.value for k in dict_node.keys]
        self.assertEqual(len(keys), len(set(keys)), "ui/icon_data.py içinde yinelenen ikon anahtarı var")

        app = _app()
        with tempfile.TemporaryDirectory() as tmp:
            win = EfosOfisWindow(state_dir=tmp, restore_session=False, autosave_interval_ms=0)
            self.assertIsNone(win.actions.get("sheet.sort_asc"))
            self.assertIsNone(win.actions.get("sheet.sort_desc"))
            tab = win.new_spreadsheet()
            self.assertFalse(hasattr(tab, "sort_current_column"))
            self.assertFalse(hasattr(tab._current_sheet(), "sort_by_column"))
            self.assertTrue(hasattr(tab, "autofit_columns"))
            win.close()
            app.processEvents()


if __name__ == "__main__":
    unittest.main()
