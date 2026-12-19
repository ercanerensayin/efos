"""EFOS-Ofis Model Context Protocol (MCP) Sunucusu (Google Antigravity uyumlu).

Standart JSON-RPC 2.0 stdio protokolü üzerinden Antigravity IDE / Desktop App / CLI
ajanlarına yerel Excel (.xlsx/.csv), Word (.docx), PowerPoint (.pptx), PDF,
ZIP/arşiv ayıklama-oluşturma, belge dönüştürme, çoklu ofis arama, Markdown not,
görsel işleme ve B3 güven üçlüsü (dry_run, gizlilik korumalı işlem günlüğü,
SHA-256 doğrulamalı undo_last) yetenekleri sunar.
"""

from __future__ import annotations

import fnmatch
import html as html_lib
import json
import os
import re
import sys
from typing import Any, Dict, List, Optional

# Proje kökünü Python yoluna ekle
ROOT_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from PIL import Image
from docx import Document

from core.agent_journal import AgentJournal, file_sha256
from core.archive_engine import create_zip, extract_archive, list_archive
from core.backup_manager import default_backup_manager
from core.docx_engine import load_docx_to_html, save_html_to_docx
from core.formula_engine import FormulaEngine, format_display_value, parse_cell_ref
from core.pdf_engine import (
    PdfDocumentReader,
    create_pdf_document,
    create_pdf_from_html,
    images_to_pdf,
    merge_pdfs,
    pdf_to_images,
    rotate_pdf,
    split_pdf,
    update_pdf_metadata,
)
from core.pptx_engine import SLIDE_THEMES, SlideData, load_pptx, save_pptx
from core.xlsx_engine import CellData, SheetData, load_csv, load_xlsx, save_csv, save_xlsx


SERVER_INFO = {"name": "efos-ofis", "version": "2.4.0"}
PROTOCOL_VERSION = "2024-11-05"

_DRY_RUN_PROP: Dict[str, Any] = {
    "type": "boolean",
    "default": False,
    "description": "True iken dosyaya yazmaz ve yedek oluşturmaz; yalnızca beklenen değişiklik özetini döndürür",
}

WRITE_TOOL_NAMES = (
    "excel_write",
    "csv_to_excel",
    "excel_to_csv",
    "word_write",
    "word_find_replace",
    "pptx_write",
    "pdf_write",
    "pdf_merge",
    "pdf_split",
    "pdf_rotate",
    "pdf_to_images",
    "pdf_metadata",
    "zip_extract",
    "zip_create",
    "office_to_pdf",
    "markdown_note",
    "image_office_tool",
)

TOOLS_SPEC: List[Dict[str, Any]] = [
    # --- EXCEL / CSV ---
    {
        "name": "excel_read",
        "description": "Bir .xlsx veya .csv dosyasındaki sayfaları, hücre değerlerini ve hesaplanmış formül sonuçlarını okur.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Okunacak .xlsx veya .csv dosya yolu"},
                "sheet_name": {"type": "string", "description": "İsteğe bağlı belirli sayfa adı"},
                "evaluate_formulas": {"type": "boolean", "default": True},
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "excel_write",
        "description": "Yeni bir .xlsx dosyası oluşturur veya mevcut .xlsx dosyasına satır/hücre yazar (Türkçe/İngilizce formül destekli).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Hedef .xlsx dosya yolu"},
                "sheet_name": {"type": "string", "default": "Sayfa1"},
                "rows": {
                    "type": "array",
                    "description": "Satır listesi (her satır hücre değerlerinden oluşan liste)",
                    "items": {"type": "array"},
                },
                "cell_updates": {
                    "type": "object",
                    "description": "Koordinat bazlı güncellemeler (örn. {'B5': '=TOPLA(B2:B4)'})",
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "csv_to_excel",
        "description": "Bir .csv dosyasını ayırıcıyı otomatik algılayarak biçimlendirilmiş .xlsx Excel çalışma kitabına dönüştürür.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_csv": {"type": "string", "description": "Kaynak .csv dosya yolu"},
                "output_xlsx": {"type": "string", "description": "Hedef .xlsx dosya yolu"},
                "sheet_name": {"type": "string", "default": "Veriler"},
                "bold_header": {"type": "boolean", "default": True},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_csv", "output_xlsx"],
        },
    },
    {
        "name": "excel_to_csv",
        "description": "Bir .xlsx dosyasının belirtilen sayfasını (formülleri hesaplayarak) UTF-8 BOM destekli .csv dosyasına aktarır.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_xlsx": {"type": "string", "description": "Kaynak .xlsx dosya yolu"},
                "output_csv": {"type": "string", "description": "Hedef .csv dosya yolu"},
                "sheet_name": {"type": "string", "description": "Aktarılacak sayfa adı (boşsa ilk sayfa)"},
                "delimiter": {"type": "string", "default": ";", "description": "Sütun ayırıcı (';' veya ',')"},
                "evaluate_formulas": {"type": "boolean", "default": True},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_xlsx", "output_csv"],
        },
    },
    # --- WORD ---
    {
        "name": "word_read",
        "description": "Bir .docx Word belgesindeki paragrafları ve tabloları okur.",
        "inputSchema": {
            "type": "object",
            "properties": {"filepath": {"type": "string"}},
            "required": ["filepath"],
        },
    },
    {
        "name": "word_write",
        "description": "Başlık, paragraflar, tablolar veya zengin HTML içeriğiyle yeni bir .docx Word belgesi oluşturur.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string"},
                "title": {"type": "string"},
                "paragraphs": {"type": "array", "items": {"type": "string"}},
                "tables": {"type": "array", "description": "2B metin dizilerinden oluşan tablolar"},
                "html": {"type": "string", "description": "İsteğe bağlı zengin HTML içerik (biçimlendirmeler korunur)"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "word_find_replace",
        "description": "Mevcut bir .docx Word belgesinde (paragraflar, tablolar, üstbilgi ve altbilgilerde) toplu bul-değiştir veya şablon doldurma yapar.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Kaynak .docx dosya yolu"},
                "output_path": {"type": "string", "description": "İsteğe bağlı hedef dosya yolu (boşsa dosyanın üzerine yazar; önce zaman damgalı .efos-yedek alınır)"},
                "find": {"type": "string", "description": "Tekil arama metni"},
                "replace": {"type": "string", "description": "Tekil değiştirme metni"},
                "replacements": {
                    "type": "object",
                    "description": "Çoklu eşleme sözlüğü (örn. {'{{MUSTERI}}': 'EFOS A.Ş.', '{{TARIH}}': '2026-11-25'})",
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    # --- POWERPOINT ---
    {
        "name": "pptx_read",
        "description": "Bir .pptx PowerPoint sunusundaki tüm slaytları ve konuşmacı notlarını okur.",
        "inputSchema": {
            "type": "object",
            "properties": {"filepath": {"type": "string"}},
            "required": ["filepath"],
        },
    },
    {
        "name": "pptx_write",
        "description": "Slayt listesinden tema ve görsel destekli 16:9 .pptx PowerPoint sunusu oluşturur.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string"},
                "theme": {
                    "type": "string",
                    "description": "İsteğe bağlı tema adı (Modern Açık, Kurumsal Lacivert, Orman Yeşili, Sıcak Bordo, Koyu Antrasit)",
                },
                "slides": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "title": {"type": "string"},
                            "body": {"type": "string"},
                            "right_body": {"type": "string"},
                            "notes": {"type": "string"},
                            "image_path": {"type": "string"},
                            "layout": {"type": "string", "enum": ["title", "content", "two_col"]},
                        },
                    },
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath", "slides"],
        },
    },
    # --- PDF ---
    {
        "name": "pdf_read_and_search",
        "description": "PDF dosyasından sayfa metni çıkarır veya tüm belgede kelime araması yapar.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string"},
                "query": {"type": "string", "description": "İsteğe bağlı arama kelimesi"},
                "page": {"type": "integer", "description": "1-tabanlı sayfa numarası (opsiyonel)"},
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "pdf_write",
        "description": "Başlık, paragraflar, tablolar, Markdown veya HTML içeriğinden Türkçe/UTF-8 destekli yeni bir PDF dosyası oluşturur.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Hedef .pdf dosya yolu"},
                "title": {"type": "string", "description": "Belge başlığı"},
                "paragraphs": {"type": "array", "items": {"type": "string"}},
                "tables": {"type": "array", "description": "2B dizilerden oluşan tablolar"},
                "markdown": {"type": "string", "description": "İsteğe bağlı Markdown içeriği"},
                "html": {"type": "string", "description": "İsteğe bağlı doğrudan HTML içeriği"},
                "landscape": {"type": "boolean", "default": False, "description": "Yatay A4 sayfa düzeni"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "pdf_merge",
        "description": "Birden fazla PDF dosyasını tek bir PDF dosyasında birleştirir.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_paths": {"type": "array", "items": {"type": "string"}},
                "output_path": {"type": "string"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_paths", "output_path"],
        },
    },
    {
        "name": "pdf_split",
        "description": "Bir PDF dosyasının belirtilen sayfa aralığını yeni bir PDF dosyasına ayırır.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "start_page": {"type": "integer"},
                "end_page": {"type": "integer"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_path", "output_path", "start_page", "end_page"],
        },
    },
    {
        "name": "pdf_rotate",
        "description": "Bir PDF dosyasının tüm sayfalarını veya seçili 1-tabanlı sayfalarını 90/180/270 derece döndürür.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "angle": {"type": "integer", "description": "Döndürme açısı (90, 180, 270 veya -90)"},
                "pages": {
                    "type": "array",
                    "items": {"type": "integer"},
                    "description": "İsteğe bağlı 1-tabanlı sayfa listesi (boşsa tüm sayfalar)",
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_path", "output_path", "angle"],
        },
    },
    {
        "name": "pdf_to_images",
        "description": "PDF sayfalarını yüksek çözünürlüklü PNG, JPEG veya WEBP görsellerine dönüştürür.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Kaynak .pdf dosya yolu"},
                "output_dir": {"type": "string", "description": "Görsellerin kaydedileceği klasör"},
                "pages": {"type": "array", "items": {"type": "integer"}, "description": "İsteğe bağlı 1-tabanlı sayfa listesi"},
                "scale": {"type": "number", "default": 2.0, "description": "Render ölçeği (varsayılan 2.0)"},
                "image_format": {"type": "string", "enum": ["PNG", "JPEG", "JPG", "WEBP"], "default": "PNG"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_path", "output_dir"],
        },
    },
    {
        "name": "pdf_metadata",
        "description": "PDF üstverilerini (başlık, yazar, konu, anahtar kelimeler, sayfa sayısı) okur veya günceller.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Kaynak .pdf dosya yolu"},
                "output_path": {"type": "string", "description": "Güncelleme için hedef dosya yolu (boşsa üzerine yazar; önce zaman damgalı .efos-yedek alınır)"},
                "updates": {
                    "type": "object",
                    "description": "Güncellenecek alanlar (title, author, subject, keywords, creator)",
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    # --- ZIP / ARŞİV ---
    {
        "name": "zip_extract",
        "description": "Bir .zip (veya .tar/.tar.gz/.tgz) arşivini Zip Slip güvenlik korumasıyla hedef klasöre ayıklar; desen/üye filtresi ve şifre destekler.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "archive_path": {"type": "string", "description": "Ayıklanacak .zip veya .tar.* arşiv yolu"},
                "output_dir": {"type": "string", "description": "Hedef çıkış klasörü"},
                "members": {"type": "array", "items": {"type": "string"}, "description": "Yalnızca belirtilen arşiv üyelerini ayıkla"},
                "pattern": {"type": "string", "description": "İsteğe bağlı glob filtresi (örn. '*.xlsx' veya 'raporlar/*.pdf')"},
                "password": {"type": "string", "description": "Şifreli ZIP dosyaları için parola"},
                "overwrite": {"type": "boolean", "default": True},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["archive_path", "output_dir"],
        },
    },
    {
        "name": "zip_create",
        "description": "Dosya ve/veya klasörleri sıkıştırarak yeni bir .zip arşivi oluşturur.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_paths": {"type": "array", "items": {"type": "string"}, "description": "Arşivlenecek dosya/klasör yolları"},
                "output_zip": {"type": "string", "description": "Oluşturulacak .zip dosya yolu"},
                "exclude_patterns": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Hariç tutulacak desenler (örn. ['*.tmp', '__pycache__/*'])",
                },
                "compression": {
                    "type": "string",
                    "enum": ["deflated", "stored", "bzip2", "lzma"],
                    "default": "deflated",
                },
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["source_paths", "output_zip"],
        },
    },
    {
        "name": "zip_list",
        "description": "Bir .zip veya .tar.* arşivinin içindeki dosya adlarını, boyutlarını ve tarihlerini ayıklamadan listeler.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "archive_path": {"type": "string", "description": "İncelenecek arşiv dosya yolu"},
            },
            "required": ["archive_path"],
        },
    },
    # --- GENEL OFİS, DÖNÜŞTÜRME, ARAMA, NOT & GÖRSEL ---
    {
        "name": "office_to_pdf",
        "description": "Word (.docx), Markdown (.md), metin (.txt), HTML (.html) veya görsel dosyalarını (.png/.jpg/.webp/.bmp) PDF'ye dönüştürür.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Kaynak ofis/görsel dosya yolu"},
                "input_paths": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Çoklu görselden tek PDF oluşturmak için dosya yolları listesi",
                },
                "output_pdf": {"type": "string", "description": "Hedef .pdf dosya yolu"},
                "landscape": {"type": "boolean", "default": False},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["output_pdf"],
        },
    },
    {
        "name": "office_search_folder",
        "description": "Bir klasördeki tüm ofis belgelerinde (.docx, .xlsx, .csv, .pptx, .pdf, .md, .txt) özyinelemeli tam metin araması yapar.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder_path": {"type": "string", "description": "Taranacak klasör yolu"},
                "query": {"type": "string", "description": "Aranacak kelime veya ifade"},
                "extensions": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "İsteğe bağlı uzantı filtresi (örn. ['.docx', '.pdf', '.xlsx'])",
                },
                "max_results": {"type": "integer", "default": 50},
            },
            "required": ["folder_path", "query"],
        },
    },
    {
        "name": "markdown_note",
        "description": "Markdown (.md) veya metin (.txt) not dosyalarını okur, yazar, sonuna ekler; başlıkları ve görev listelerini ([ ] / [x]) analiz eder.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "filepath": {"type": "string", "description": "Hedef .md veya .txt dosya yolu"},
                "action": {"type": "string", "enum": ["read", "write", "append"], "default": "read"},
                "content": {"type": "string", "description": "Yazılacak veya eklenecek içerik (write/append için)"},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["filepath"],
        },
    },
    {
        "name": "image_office_tool",
        "description": "Ofis belgeleri ve sunular için görsel bilgisi okur, en-boy oranını koruyarak yeniden boyutlandırır veya format dönüştürür (PNG/JPEG/WEBP/BMP/PDF).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Kaynak görsel dosya yolu"},
                "output_path": {"type": "string", "description": "Hedef görsel dosya yolu (resize/convert için)"},
                "action": {"type": "string", "enum": ["info", "resize", "convert"], "default": "info"},
                "max_width": {"type": "integer", "description": "Maksimum genişlik (piksel)"},
                "max_height": {"type": "integer", "description": "Maksimum yükseklik (piksel)"},
                "target_format": {"type": "string", "enum": ["PNG", "JPEG", "JPG", "WEBP", "BMP", "PDF"]},
                "quality": {"type": "integer", "default": 90},
                "dry_run": _DRY_RUN_PROP,
            },
            "required": ["input_path"],
        },
    },
    # --- AJAN GÜVENLİĞİ: GÜNLÜK VE GERİ ALMA (B3) ---
    {
        "name": "agent_log_list",
        "description": "EFOS-Ofis MCP üzerinden yapılan son yazma ve geri alma işlemlerinin gizlilik korumalı özet günlüğünü listeler (belge içeriği içermez).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "limit": {"type": "integer", "default": 20, "description": "Döndürülecek en fazla kayıt sayısı"},
            },
        },
    },
    {
        "name": "undo_last",
        "description": "Son MCP yazma işlemini önceki yedeğe güvenli biçimde geri alır. Dosya işlem sonrası elle değiştirildiyse SHA-256 çakışması bildirir; zorlamak için force=true gerekir.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "entry_id": {"type": "string", "description": "İsteğe bağlı belirli günlük kayıt kimliği"},
                "force": {
                    "type": "boolean",
                    "default": False,
                    "description": "True iken SHA-256 uyuşmazlığı olsa bile mevcut dosyayı yedekleyip zorla geri alır",
                },
            },
        },
    },
]


# ---------------------------------------------------------------------------
# Güvenlik: izinli klasörler, otomatik yedek, dry_run ve günlük (B3)
# ---------------------------------------------------------------------------

PATH_KEYS = {
    "filepath",
    "archive_path",
    "folder_path",
    "input_csv",
    "input_path",
    "input_xlsx",
    "output_csv",
    "output_dir",
    "output_path",
    "output_pdf",
    "output_xlsx",
    "output_zip",
}
PATH_LIST_KEYS = {"input_paths", "source_paths"}


def allowed_roots() -> List[str]:
    """EFOS_MCP_ALLOWED_DIRS (os.pathsep ile ayrılmış) veya ev klasörü. '*' = sınırsız."""
    raw = os.environ.get("EFOS_MCP_ALLOWED_DIRS", "").strip()
    if raw == "*":
        return ["*"]
    parts = [p.strip() for p in raw.split(os.pathsep) if p.strip()] if raw else []
    if not parts:
        parts = [os.path.expanduser("~")]
    return [os.path.normcase(os.path.realpath(os.path.expanduser(p))) for p in parts]


def check_path_allowed(path: str) -> str:
    """Yol izinli klasörlerden birinin içindeyse gerçek yolunu döndürür, değilse hata verir."""
    if not isinstance(path, str) or not path.strip():
        raise ValueError("Geçerli bir dosya yolu verilmedi.")
    roots = allowed_roots()
    real = os.path.normcase(os.path.realpath(os.path.expanduser(path)))
    if roots == ["*"]:
        return real
    for root in roots:
        try:
            if os.path.commonpath([real, root]) == root:
                return real
        except ValueError:  # farklı sürücüler
            continue
    raise PermissionError(
        f"İzin verilmeyen konum: {path}. EFOS-Ofis MCP yalnızca şu klasörlerde çalışır: "
        + "; ".join(roots)
        + " (EFOS_MCP_ALLOWED_DIRS ayarıyla değiştirilebilir)"
    )


def validate_tool_paths(arguments: Dict[str, Any]) -> None:
    for key, val in arguments.items():
        if key in PATH_KEYS and val:
            check_path_allowed(str(val))
        elif key in PATH_LIST_KEYS and isinstance(val, list):
            for item in val:
                check_path_allowed(str(item))
        elif key == "slides" and isinstance(val, list):
            for item in val:
                if isinstance(item, dict) and item.get("image_path"):
                    check_path_allowed(str(item["image_path"]))


def backup_before_overwrite(filepath: str) -> Optional[str]:
    """Var olan dosyanın üzerine yazılmadan önce zaman damgalı EFOS yedeği alır."""
    entry = default_backup_manager().create_backup(filepath)
    return entry.path if entry else None


def _is_dry_run(args: Dict[str, Any]) -> bool:
    return bool(args.get("dry_run", False))


def _dry_run_result(
    tool: str,
    target_path: str,
    summary: Dict[str, Any],
    *,
    is_dir_target: bool = False,
) -> Dict[str, Any]:
    abs_target = os.path.abspath(target_path)
    exists = os.path.isdir(abs_target) if is_dir_target else os.path.isfile(abs_target)
    return {
        "status": "dry_run",
        "dry_run": True,
        "tool": tool,
        "target_path": abs_target,
        "target_exists": exists,
        "would_overwrite": exists and not is_dir_target,
        "would_create_backup": exists and not is_dir_target,
        "summary": summary,
    }


def _prepare_file_write(filepath: str) -> tuple[bool, Optional[str], Optional[str]]:
    """Dosya yazımı öncesi (existed_before, pre_sha256, backup_path) hazırlar."""
    _ensure_parent_dir(filepath)
    existed = os.path.isfile(filepath)
    pre_sha = file_sha256(filepath) if existed else None
    backup = backup_before_overwrite(filepath) if existed else None
    return existed, pre_sha, backup


def _log_write(
    *,
    tool: str,
    target_path: str,
    existed_before: bool,
    backup_path: Optional[str],
    pre_sha256: Optional[str],
    counts: Dict[str, int],
) -> str:
    entry = AgentJournal().record_write(
        tool=tool,
        target_path=target_path,
        existed_before=existed_before,
        backup_path=backup_path,
        pre_sha256=pre_sha256,
        counts=counts,
    )
    return entry.id


def _ensure_parent_dir(filepath: str) -> None:
    parent = os.path.dirname(os.path.abspath(filepath))
    if parent:
        os.makedirs(parent, exist_ok=True)


def _markdown_to_basic_html(md_text: str) -> str:
    """Markdown metnini başlık, liste, kod ve kalın/italik biçimlendirmesiyle HTML'e çevirir."""
    lines = md_text.splitlines()
    out: List[str] = []
    in_ul = False
    in_code = False

    def _inline(text: str) -> str:
        esc = html_lib.escape(text)
        esc = re.sub(r"`([^`]+)`", r"<code>\1</code>", esc)
        esc = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", esc)
        esc = re.sub(r"\*([^*]+)\*", r"<i>\1</i>", esc)
        return esc

    for raw in lines:
        stripped = raw.strip()
        if stripped.startswith("```"):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            if in_code:
                out.append("</pre>")
                in_code = False
            else:
                out.append("<pre>")
                in_code = True
            continue
        if in_code:
            out.append(html_lib.escape(raw))
            continue
        if not stripped:
            if in_ul:
                out.append("</ul>")
                in_ul = False
            continue
        if stripped.startswith("### "):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            out.append(f"<h3>{_inline(stripped[4:])}</h3>")
        elif stripped.startswith("## "):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            out.append(f"<h2>{_inline(stripped[3:])}</h2>")
        elif stripped.startswith("# "):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            out.append(f"<h1>{_inline(stripped[2:])}</h1>")
        elif stripped.startswith(("- ", "* ")):
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            item = stripped[2:]
            item = item.replace("[ ] ", "☐ ").replace("[x] ", "☑ ").replace("[X] ", "☑ ")
            out.append(f"<li>{_inline(item)}</li>")
        else:
            if in_ul:
                out.append("</ul>")
                in_ul = False
            out.append(f"<p>{_inline(raw)}</p>")

    if in_ul:
        out.append("</ul>")
    if in_code:
        out.append("</pre>")
    return "\n".join(out) or "<p>&nbsp;</p>"


def _tool_excel_read(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    sheet_filter = args.get("sheet_name")
    eval_formulas = args.get("evaluate_formulas", True)
    ext = os.path.splitext(filepath)[1].lower()
    sheets = load_csv(filepath) if ext == ".csv" else load_xlsx(filepath)

    out_sheets = []
    for sh in sheets:
        if sheet_filter and sh.name != sheet_filter:
            continue
        engine = FormulaEngine(
            lambda r, c, s=sh: s.cells[(r, c)].raw if (r, c) in s.cells else "",
            lambda s=sh: (max(s.rows, 1), max(s.cols, 1)),
        )
        if not sh.cells:
            out_sheets.append({"name": sh.name, "rows": []})
            continue
        max_r = max(r for r, _ in sh.cells.keys()) + 1
        max_c = max(c for _, c in sh.cells.keys()) + 1
        grid_rows = []
        for r in range(max_r):
            row_vals = []
            for c in range(max_c):
                raw = sh.cells[(r, c)].raw if (r, c) in sh.cells else ""
                if eval_formulas and raw.startswith("="):
                    val = format_display_value(engine.evaluate_cell(r, c))
                    row_vals.append(val)
                else:
                    row_vals.append(raw[1:] if raw.startswith("'") else raw)
            grid_rows.append(row_vals)
        out_sheets.append({"name": sh.name, "rows": grid_rows})
    return {"filepath": filepath, "sheet_names": [s.name for s in sheets], "sheets": out_sheets}


def _tool_excel_write(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    sheet_name = args.get("sheet_name", "Sayfa1")
    rows = args.get("rows")
    cell_updates = args.get("cell_updates") or {}

    row_count = len(rows) if rows is not None else 0
    cell_count = sum(len(r) for r in rows) if rows is not None else 0
    update_count = sum(1 for coord in cell_updates.keys() if parse_cell_ref(coord))

    if _is_dry_run(args):
        return _dry_run_result(
            "excel_write",
            filepath,
            {"sheet": sheet_name, "rows": row_count, "cells_in_rows": cell_count, "cell_updates": update_count},
        )

    existed, pre_sha, backup = _prepare_file_write(filepath)
    if existed:
        sheets = load_xlsx(filepath)
    else:
        sheets = [SheetData(name=sheet_name)]

    target = next((s for s in sheets if s.name == sheet_name), None)
    if target is None:
        target = SheetData(name=sheet_name)
        sheets.append(target)

    if rows is not None:
        # Eski hücreler dosyadan da silinsin diye boşaltılarak bırakılır
        for cd in target.cells.values():
            cd.raw = ""
        for r_idx, row in enumerate(rows):
            for c_idx, val in enumerate(row):
                target.cells[(r_idx, c_idx)] = CellData(raw="" if val is None else str(val), bold=(r_idx == 0))
        target.rows = max(len(rows), 50)
        target.cols = max((len(r) for r in rows), default=10)

    for coord, val in cell_updates.items():
        parsed = parse_cell_ref(coord)
        if parsed:
            r, c = parsed
            existing = target.cells.get((r, c), CellData())
            existing.raw = "" if val is None else str(val)
            target.cells[(r, c)] = existing
            target.rows = max(target.rows, r + 1)
            target.cols = max(target.cols, c + 1)

    save_xlsx(sheets, filepath)
    entry_id = _log_write(
        tool="excel_write",
        target_path=filepath,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"rows": row_count, "cells": cell_count, "cell_updates": update_count},
    )
    result: Dict[str, Any] = {
        "status": "saved",
        "filepath": filepath,
        "sheet": sheet_name,
        "journal_entry_id": entry_id,
    }
    if backup:
        result["backup_path"] = backup
    return result


def _tool_csv_to_excel(args: Dict[str, Any]) -> Dict[str, Any]:
    input_csv = args["input_csv"]
    output_xlsx = args["output_xlsx"]
    sheet_name = args.get("sheet_name", "Veriler")
    bold_header = args.get("bold_header", True)

    sheets = load_csv(input_csv)
    sh = sheets[0]
    sh.name = sheet_name
    max_r = max((r for r, _ in sh.cells.keys()), default=-1) + 1
    max_c = max((c for _, c in sh.cells.keys()), default=-1) + 1

    if _is_dry_run(args):
        return _dry_run_result("csv_to_excel", output_xlsx, {"rows": max_r, "cols": max_c})

    if bold_header:
        for (r, c), cell in sh.cells.items():
            if r == 0:
                cell.bold = True
                cell.bg_color = "#E2E8F0"

    existed, pre_sha, backup = _prepare_file_write(output_xlsx)
    save_xlsx([sh], output_xlsx)
    entry_id = _log_write(
        tool="csv_to_excel",
        target_path=output_xlsx,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"rows": max_r, "cols": max_c},
    )
    result: Dict[str, Any] = {
        "status": "converted",
        "input_csv": input_csv,
        "output_xlsx": output_xlsx,
        "sheet_name": sheet_name,
        "rows": max_r,
        "cols": max_c,
        "journal_entry_id": entry_id,
    }
    if backup:
        result["backup_path"] = backup
    return result


def _tool_excel_to_csv(args: Dict[str, Any]) -> Dict[str, Any]:
    input_xlsx = args["input_xlsx"]
    output_csv = args["output_csv"]
    sheet_name = args.get("sheet_name")
    delimiter = args.get("delimiter", ";")
    eval_formulas = args.get("evaluate_formulas", True)

    sheets = load_xlsx(input_xlsx)
    target = next((s for s in sheets if s.name == sheet_name), sheets[0]) if sheet_name else sheets[0]
    cell_count = len(target.cells)

    if _is_dry_run(args):
        return _dry_run_result("excel_to_csv", output_csv, {"sheet_name": target.name, "cells": cell_count})

    export_sheet = SheetData(name=target.name, rows=target.rows, cols=target.cols)
    engine = FormulaEngine(lambda r, c: target.cells[(r, c)].raw if (r, c) in target.cells else "")
    for (r, c), cell in target.cells.items():
        val = cell.raw
        if eval_formulas and val.startswith("="):
            val = format_display_value(engine.evaluate_cell(r, c))
        export_sheet.cells[(r, c)] = CellData(raw=val)

    existed, pre_sha, backup = _prepare_file_write(output_csv)
    save_csv(export_sheet, output_csv, delimiter=delimiter)
    entry_id = _log_write(
        tool="excel_to_csv",
        target_path=output_csv,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"cells": cell_count},
    )
    result: Dict[str, Any] = {
        "status": "converted",
        "input_xlsx": input_xlsx,
        "output_csv": output_csv,
        "sheet_name": target.name,
        "delimiter": delimiter,
        "journal_entry_id": entry_id,
    }
    if backup:
        result["backup_path"] = backup
    return result


def _tool_word_read(args: Dict[str, Any]) -> Dict[str, Any]:
    doc = Document(args["filepath"])
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    tables = [
        [[cell.text.strip() for cell in row.cells] for row in t.rows]
        for t in doc.tables
    ]
    return {
        "filepath": args["filepath"],
        "paragraph_count": len(paragraphs),
        "table_count": len(tables),
        "paragraphs": paragraphs,
        "tables": tables,
    }


def _tool_word_write(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    paragraphs = args.get("paragraphs") or []
    raw_tables = args.get("tables") or []
    if raw_tables and isinstance(raw_tables[0], list) and (
        not raw_tables[0] or not isinstance(raw_tables[0][0], list)
    ):
        raw_tables = [raw_tables]
    has_html = bool(args.get("html"))
    has_title = bool(args.get("title"))

    counts = {
        "paragraphs": len(paragraphs) + (1 if has_title else 0),
        "tables": len(raw_tables),
        "html_length": len(str(args["html"])) if has_html else 0,
    }
    if _is_dry_run(args):
        return _dry_run_result("word_write", filepath, counts)

    existed, pre_sha, backup = _prepare_file_write(filepath)
    if has_html:
        save_html_to_docx(str(args["html"]), filepath)
        entry_id = _log_write(
            tool="word_write",
            target_path=filepath,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts=counts,
        )
        res: Dict[str, Any] = {
            "status": "saved",
            "filepath": filepath,
            "mode": "html",
            "journal_entry_id": entry_id,
        }
        if backup:
            res["backup_path"] = backup
        return res

    doc = Document()
    if has_title:
        doc.add_heading(args["title"], level=1)
    for para in paragraphs:
        doc.add_paragraph(str(para))
    for tbl in raw_tables:
        if not tbl:
            continue
        cols = max(len(r) for r in tbl)
        t = doc.add_table(rows=len(tbl), cols=cols)
        for r_idx, row in enumerate(tbl):
            for c_idx, val in enumerate(row):
                t.cell(r_idx, c_idx).text = str(val)
    doc.save(filepath)
    entry_id = _log_write(
        tool="word_write",
        target_path=filepath,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts=counts,
    )
    res = {"status": "saved", "filepath": filepath, "journal_entry_id": entry_id}
    if backup:
        res["backup_path"] = backup
    return res


def _replace_in_paragraph(paragraph, replacements: Dict[str, str]) -> int:
    count = 0
    for old, new in replacements.items():
        if not old or old not in paragraph.text:
            continue
        replaced_in_runs = False
        for run in paragraph.runs:
            if old in run.text:
                occ = run.text.count(old)
                run.text = run.text.replace(old, new)
                count += occ
                replaced_in_runs = True
        if not replaced_in_runs and old in paragraph.text:
            occ = paragraph.text.count(old)
            full_text = paragraph.text.replace(old, new)
            if paragraph.runs:
                paragraph.runs[0].text = full_text
                for extra in paragraph.runs[1:]:
                    extra.text = ""
            else:
                paragraph.text = full_text
            count += occ
    return count


def _tool_word_find_replace(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    output_path = args.get("output_path") or filepath
    replacements: Dict[str, str] = {}
    if isinstance(args.get("replacements"), dict):
        replacements.update({str(k): str(v) for k, v in args["replacements"].items()})
    if args.get("find"):
        replacements[str(args["find"])] = str(args.get("replace", ""))
    if not replacements:
        raise ValueError("Değiştirme için 'replacements' sözlüğü veya 'find' parametresi gerekli.")

    doc = Document(filepath)
    total = 0

    for p in doc.paragraphs:
        total += _replace_in_paragraph(p, replacements)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    total += _replace_in_paragraph(p, replacements)
    for section in doc.sections:
        for container in (section.header, section.footer):
            for p in container.paragraphs:
                total += _replace_in_paragraph(p, replacements)

    if _is_dry_run(args):
        return _dry_run_result(
            "word_find_replace",
            output_path,
            {"replacements_planned": total, "rules": len(replacements)},
        )

    existed, pre_sha, backup = _prepare_file_write(output_path)
    doc.save(output_path)
    entry_id = _log_write(
        tool="word_find_replace",
        target_path=output_path,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"replacements": total, "rules": len(replacements)},
    )
    result: Dict[str, Any] = {
        "status": "updated",
        "filepath": output_path,
        "replacements_made": total,
        "journal_entry_id": entry_id,
    }
    if backup:
        result["backup_path"] = backup
    return result


def _tool_pptx_read(args: Dict[str, Any]) -> Dict[str, Any]:
    slides = load_pptx(args["filepath"])
    return {
        "filepath": args["filepath"],
        "slide_count": len(slides),
        "slides": [
            {
                "title": s.title,
                "body": s.body,
                "right_body": s.right_body,
                "notes": s.notes,
                "layout": s.layout,
            }
            for s in slides
        ],
    }


def _tool_pptx_write(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    raw_slides = args["slides"]

    if _is_dry_run(args):
        return _dry_run_result("pptx_write", filepath, {"slides": len(raw_slides)})

    theme_name = args.get("theme")
    theme_colors = SLIDE_THEMES.get(theme_name, {}) if theme_name else {}

    slides = [
        SlideData(
            title=item.get("title", "Slayt"),
            body=item.get("body", ""),
            right_body=item.get("right_body", ""),
            notes=item.get("notes", ""),
            layout=item.get("layout", "content"),
            bg_color=theme_colors.get("bg_color", "#FFFFFF"),
            text_color=theme_colors.get("text_color", "#0F172A"),
            accent_color=theme_colors.get("accent_color", "#2563EB"),
            image_path=item.get("image_path", ""),
        )
        for item in raw_slides
    ]
    existed, pre_sha, backup = _prepare_file_write(filepath)
    save_pptx(slides, filepath)
    entry_id = _log_write(
        tool="pptx_write",
        target_path=filepath,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"slides": len(slides)},
    )
    res: Dict[str, Any] = {
        "status": "saved",
        "filepath": filepath,
        "slide_count": len(slides),
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _tool_pdf_read_and_search(args: Dict[str, Any]) -> Dict[str, Any]:
    reader = PdfDocumentReader(args["filepath"])
    try:
        query = args.get("query")
        if query:
            matches = reader.search_text(query)
            return {
                "filepath": args["filepath"],
                "query": query,
                "matches": [{"page": p + 1, "snippet": s} for p, s in matches],
            }
        page = args.get("page")
        if page is not None:
            return {
                "filepath": args["filepath"],
                "page": page,
                "text": reader.get_page_text(int(page) - 1),
            }
        pages = [reader.get_page_text(i) for i in range(reader.page_count)]
        return {"filepath": args["filepath"], "page_count": reader.page_count, "pages": pages}
    finally:
        reader.close()


def _tool_pdf_write(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    title = str(args.get("title") or "")
    paragraphs = args.get("paragraphs") or []
    tables = args.get("tables") or []
    html_content = args.get("html")
    if not html_content and args.get("markdown"):
        md_html = _markdown_to_basic_html(str(args["markdown"]))
        html_content = (f"<h1>{html_lib.escape(title)}</h1>\n" if title else "") + md_html

    if _is_dry_run(args):
        return _dry_run_result(
            "pdf_write",
            filepath,
            {
                "paragraphs": len(paragraphs),
                "tables": len(tables),
                "has_html": bool(html_content),
                "landscape": bool(args.get("landscape", False)),
            },
        )

    existed, pre_sha, backup = _prepare_file_write(filepath)
    page_count = create_pdf_document(
        output_path=filepath,
        title=title,
        paragraphs=args.get("paragraphs"),
        tables=args.get("tables"),
        html_content=html_content,
        landscape=bool(args.get("landscape", False)),
    )
    entry_id = _log_write(
        tool="pdf_write",
        target_path=filepath,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"pages": int(page_count), "paragraphs": len(paragraphs), "tables": len(tables)},
    )
    res: Dict[str, Any] = {
        "status": "saved",
        "filepath": os.path.abspath(filepath),
        "page_count": page_count,
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _tool_pdf_metadata(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    updates = args.get("updates")
    if isinstance(updates, dict) and updates:
        out_path = args.get("output_path") or filepath
        if _is_dry_run(args):
            return _dry_run_result(
                "pdf_metadata",
                out_path,
                {"updated_fields": len(updates)},
            )
        existed, pre_sha, backup = _prepare_file_write(out_path)
        meta = update_pdf_metadata(filepath, out_path, updates)
        entry_id = _log_write(
            tool="pdf_metadata",
            target_path=out_path,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts={"updated_fields": len(updates)},
        )
        result: Dict[str, Any] = {
            "status": "updated",
            "filepath": os.path.abspath(out_path),
            "metadata": meta,
            "journal_entry_id": entry_id,
        }
        if backup:
            result["backup_path"] = backup
        return result

    reader = PdfDocumentReader(filepath)
    try:
        return {"filepath": os.path.abspath(filepath), "metadata": reader.get_metadata()}
    finally:
        reader.close()


def _tool_office_to_pdf(args: Dict[str, Any]) -> Dict[str, Any]:
    output_pdf = args["output_pdf"]
    landscape = bool(args.get("landscape", False))
    input_paths = args.get("input_paths")
    input_path = args.get("input_path")

    if input_paths:
        if _is_dry_run(args):
            return _dry_run_result("office_to_pdf", output_pdf, {"input_count": len(input_paths)})
        existed, pre_sha, backup = _prepare_file_write(output_pdf)
        pages = images_to_pdf(list(input_paths), output_pdf)
        entry_id = _log_write(
            tool="office_to_pdf",
            target_path=output_pdf,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts={"pages": int(pages), "inputs": len(input_paths)},
        )
        res: Dict[str, Any] = {
            "status": "converted",
            "output_pdf": os.path.abspath(output_pdf),
            "page_count": pages,
            "journal_entry_id": entry_id,
        }
        if backup:
            res["backup_path"] = backup
        return res

    if not input_path:
        raise ValueError("Dönüştürmek için 'input_path' veya 'input_paths' gerekli.")
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"Kaynak dosya bulunamadı: {input_path}")

    ext = os.path.splitext(input_path)[1].lower()
    supported = (
        ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff",
        ".docx", ".html", ".htm", ".md", ".txt", ".csv", ".log", ".json",
    )
    if ext not in supported:
        raise ValueError(f"PDF'ye dönüştürme için desteklenmeyen uzantı: {ext}")

    if _is_dry_run(args):
        return _dry_run_result("office_to_pdf", output_pdf, {"input_count": 1, "source_ext": ext})

    title = os.path.splitext(os.path.basename(input_path))[0]
    existed, pre_sha, backup = _prepare_file_write(output_pdf)

    if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"):
        pages = images_to_pdf([input_path], output_pdf)
    elif ext == ".docx":
        body_html = load_docx_to_html(input_path)
        pages = create_pdf_from_html(body_html, output_pdf, title=title, landscape=landscape)
    elif ext in (".html", ".htm"):
        with open(input_path, "r", encoding="utf-8", errors="replace") as f:
            raw_html = f.read()
        pages = create_pdf_from_html(raw_html, output_pdf, title=title, landscape=landscape)
    elif ext == ".md":
        with open(input_path, "r", encoding="utf-8", errors="replace") as f:
            md_text = f.read()
        pages = create_pdf_from_html(_markdown_to_basic_html(md_text), output_pdf, title=title, landscape=landscape)
    else:
        with open(input_path, "r", encoding="utf-8", errors="replace") as f:
            txt = f.read()
        body_html = f"<pre style='white-space: pre-wrap;'>{html_lib.escape(txt)}</pre>"
        pages = create_pdf_from_html(body_html, output_pdf, title=title, landscape=landscape)

    entry_id = _log_write(
        tool="office_to_pdf",
        target_path=output_pdf,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"pages": int(pages)},
    )
    res = {
        "status": "converted",
        "input_path": os.path.abspath(input_path),
        "output_pdf": os.path.abspath(output_pdf),
        "page_count": pages,
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _make_snippet(text: str, needle: str, radius: int = 45) -> str:
    pos = text.lower().find(needle)
    if pos < 0:
        return text[: radius * 2].replace("\n", " ").strip()
    start = max(0, pos - radius)
    end = min(len(text), pos + len(needle) + radius)
    return text[start:end].replace("\n", " ").strip()


def _tool_office_search_folder(args: Dict[str, Any]) -> Dict[str, Any]:
    folder = args["folder_path"]
    query = str(args["query"]).strip()
    if not os.path.isdir(folder):
        raise FileNotFoundError(f"Klasör bulunamadı: {folder}")
    if not query:
        raise ValueError("Arama kelimesi boş olamaz.")

    needle = query.lower()
    default_exts = {".docx", ".xlsx", ".csv", ".pptx", ".pdf", ".md", ".txt"}
    if args.get("extensions"):
        allowed_exts = {e.lower() if e.startswith(".") else f".{e.lower()}" for e in args["extensions"]}
    else:
        allowed_exts = default_exts
    max_results = int(args.get("max_results", 50))
    skip_dirs = {".git", ".venv", "__pycache__", "node_modules", "build", "dist", ".buildozer"}

    matches: List[Dict[str, Any]] = []
    scanned_files = 0

    for root, dirnames, filenames in os.walk(folder):
        dirnames[:] = [d for d in dirnames if d not in skip_dirs]
        for fn in filenames:
            if len(matches) >= max_results:
                break
            ext = os.path.splitext(fn)[1].lower()
            if ext not in allowed_exts:
                continue
            full_path = os.path.join(root, fn)
            scanned_files += 1
            try:
                if ext in (".md", ".txt"):
                    with open(full_path, "r", encoding="utf-8", errors="replace") as f:
                        for idx, line in enumerate(f, start=1):
                            if needle in line.lower():
                                matches.append({"filepath": full_path, "location": f"Satır {idx}", "snippet": _make_snippet(line, needle)})
                                break
                elif ext == ".docx":
                    doc = Document(full_path)
                    found = False
                    for idx, p in enumerate(doc.paragraphs, start=1):
                        if needle in p.text.lower():
                            matches.append({"filepath": full_path, "location": f"Paragraf {idx}", "snippet": _make_snippet(p.text, needle)})
                            found = True
                            break
                    if not found:
                        for t_idx, tbl in enumerate(doc.tables, start=1):
                            tbl_text = " | ".join(c.text.strip() for row in tbl.rows for c in row.cells if c.text.strip())
                            if needle in tbl_text.lower():
                                matches.append({"filepath": full_path, "location": f"Tablo {t_idx}", "snippet": _make_snippet(tbl_text, needle)})
                                break
                elif ext in (".xlsx", ".csv"):
                    sheets = load_csv(full_path) if ext == ".csv" else load_xlsx(full_path)
                    for sh in sheets:
                        hit = None
                        for (r, c), cell in sh.cells.items():
                            if needle in cell.raw.lower():
                                hit = (r, c, cell.raw)
                                break
                        if hit:
                            matches.append({"filepath": full_path, "location": f"{sh.name}!R{hit[0]+1}C{hit[1]+1}", "snippet": _make_snippet(hit[2], needle)})
                            break
                elif ext == ".pptx":
                    slides = load_pptx(full_path)
                    for s_idx, s in enumerate(slides, start=1):
                        combined = "\n".join([s.title, s.body, s.right_body, s.notes])
                        if needle in combined.lower():
                            matches.append({"filepath": full_path, "location": f"Slayt {s_idx}", "snippet": _make_snippet(combined, needle)})
                            break
                elif ext == ".pdf":
                    reader = PdfDocumentReader(full_path)
                    try:
                        pdf_hits = reader.search_text(query)
                        if pdf_hits:
                            p_idx, snip = pdf_hits[0]
                            matches.append({"filepath": full_path, "location": f"Sayfa {p_idx + 1}", "snippet": snip})
                    finally:
                        reader.close()
            except Exception:
                continue

    return {
        "folder_path": os.path.abspath(folder),
        "query": query,
        "scanned_files": scanned_files,
        "match_count": len(matches),
        "matches": matches,
    }


def _tool_markdown_note(args: Dict[str, Any]) -> Dict[str, Any]:
    filepath = args["filepath"]
    action = str(args.get("action", "read")).lower()

    if action == "write":
        content = str(args.get("content", ""))
        if _is_dry_run(args):
            return _dry_run_result("markdown_note", filepath, {"action": "write", "characters": len(content)})
        existed, pre_sha, backup = _prepare_file_write(filepath)
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(content)
        entry_id = _log_write(
            tool="markdown_note",
            target_path=filepath,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts={"characters": len(content)},
        )
        res: Dict[str, Any] = {
            "status": "saved",
            "filepath": os.path.abspath(filepath),
            "characters": len(content),
            "journal_entry_id": entry_id,
        }
        if backup:
            res["backup_path"] = backup
        return res

    if action == "append":
        addition = str(args.get("content", ""))
        if _is_dry_run(args):
            return _dry_run_result("markdown_note", filepath, {"action": "append", "added_characters": len(addition)})
        existed, pre_sha, backup = _prepare_file_write(filepath)
        prefix = ""
        if existed and os.path.getsize(filepath) > 0:
            prefix = "\n"
        with open(filepath, "a", encoding="utf-8") as f:
            f.write(prefix + addition)
        entry_id = _log_write(
            tool="markdown_note",
            target_path=filepath,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts={"added_characters": len(addition)},
        )
        res = {
            "status": "appended",
            "filepath": os.path.abspath(filepath),
            "added_characters": len(addition),
            "journal_entry_id": entry_id,
        }
        if backup:
            res["backup_path"] = backup
        return res

    if not os.path.isfile(filepath):
        raise FileNotFoundError(f"Not dosyası bulunamadı: {filepath}")
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()

    headings = [line.strip() for line in text.splitlines() if line.strip().startswith("#")]
    open_tasks = [line.strip()[6:].strip() for line in text.splitlines() if line.strip().startswith("- [ ] ")]
    done_tasks = [line.strip()[6:].strip() for line in text.splitlines() if line.strip().lower().startswith("- [x] ")]
    return {
        "filepath": os.path.abspath(filepath),
        "content": text,
        "headings": headings,
        "open_tasks": open_tasks,
        "done_tasks": done_tasks,
        "line_count": len(text.splitlines()),
        "word_count": len(text.split()),
        "char_count": len(text),
    }


def _tool_image_office_tool(args: Dict[str, Any]) -> Dict[str, Any]:
    input_path = args["input_path"]
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"Görsel dosyası bulunamadı: {input_path}")

    action = str(args.get("action", "info")).lower()
    with Image.open(input_path) as img:
        orig_w, orig_h = img.size
        orig_fmt = img.format or ""
        orig_mode = img.mode

        if action == "info":
            return {
                "filepath": os.path.abspath(input_path),
                "width": orig_w,
                "height": orig_h,
                "format": orig_fmt,
                "mode": orig_mode,
                "size_bytes": os.path.getsize(input_path),
            }

        output_path = args.get("output_path")
        if not output_path:
            raise ValueError(f"'{action}' işlemi için 'output_path' gerekli.")

        working = img.copy()
        if action == "resize":
            max_w = int(args.get("max_width") or orig_w)
            max_h = int(args.get("max_height") or orig_h)
            working.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)

        fmt = str(args.get("target_format") or os.path.splitext(output_path)[1].lstrip(".") or orig_fmt or "PNG").upper()
        if fmt == "JPG":
            fmt = "JPEG"
        new_w, new_h = working.size

        if _is_dry_run(args):
            return _dry_run_result(
                "image_office_tool",
                output_path,
                {"action": action, "format": fmt, "original_size": [orig_w, orig_h], "new_size": [new_w, new_h]},
            )

        quality = int(args.get("quality", 90))
        save_kwargs: Dict[str, Any] = {}
        if fmt in ("JPEG", "PDF"):
            working = working.convert("RGB")
        if fmt in ("JPEG", "WEBP"):
            save_kwargs["quality"] = quality

        existed, pre_sha, backup = _prepare_file_write(output_path)
        working.save(output_path, format=fmt, **save_kwargs)
        entry_id = _log_write(
            tool="image_office_tool",
            target_path=output_path,
            existed_before=existed,
            backup_path=backup,
            pre_sha256=pre_sha,
            counts={"width": new_w, "height": new_h},
        )
        res: Dict[str, Any] = {
            "status": action,
            "input_path": os.path.abspath(input_path),
            "output_path": os.path.abspath(output_path),
            "format": fmt,
            "original_size": [orig_w, orig_h],
            "new_size": [new_w, new_h],
            "size_bytes": os.path.getsize(output_path),
            "journal_entry_id": entry_id,
        }
        if backup:
            res["backup_path"] = backup
        return res


def _tool_pdf_merge(args: Dict[str, Any]) -> Dict[str, Any]:
    input_paths = list(args["input_paths"])
    output_path = args["output_path"]
    if _is_dry_run(args):
        total = 0
        for p in input_paths:
            r = PdfDocumentReader(p)
            try:
                total += r.page_count
            finally:
                r.close()
        return _dry_run_result("pdf_merge", output_path, {"input_files": len(input_paths), "total_pages": total})

    existed, pre_sha, backup = _prepare_file_write(output_path)
    total_pages = merge_pdfs(input_paths, output_path)
    entry_id = _log_write(
        tool="pdf_merge",
        target_path=output_path,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"input_files": len(input_paths), "pages": int(total_pages)},
    )
    res: Dict[str, Any] = {
        "status": "merged",
        "output_path": output_path,
        "total_pages": total_pages,
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _tool_pdf_split(args: Dict[str, Any]) -> Dict[str, Any]:
    input_path = args["input_path"]
    output_path = args["output_path"]
    start_page = int(args["start_page"])
    end_page = int(args["end_page"])
    if _is_dry_run(args):
        planned = max(0, end_page - start_page + 1)
        return _dry_run_result("pdf_split", output_path, {"start_page": start_page, "end_page": end_page, "pages": planned})

    existed, pre_sha, backup = _prepare_file_write(output_path)
    extracted = split_pdf(input_path, output_path, start_page, end_page)
    entry_id = _log_write(
        tool="pdf_split",
        target_path=output_path,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"pages": int(extracted)},
    )
    res: Dict[str, Any] = {
        "status": "split",
        "output_path": output_path,
        "extracted_pages": extracted,
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _tool_pdf_rotate(args: Dict[str, Any]) -> Dict[str, Any]:
    input_path = args["input_path"]
    output_path = args["output_path"]
    angle = int(args["angle"])
    pages = args.get("pages")
    if _is_dry_run(args):
        r = PdfDocumentReader(input_path)
        try:
            cnt = len(pages) if pages else r.page_count
        finally:
            r.close()
        return _dry_run_result("pdf_rotate", output_path, {"angle": angle, "pages": cnt})

    existed, pre_sha, backup = _prepare_file_write(output_path)
    rotated = rotate_pdf(input_path, output_path, angle, pages)
    entry_id = _log_write(
        tool="pdf_rotate",
        target_path=output_path,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"pages": int(rotated)},
    )
    res: Dict[str, Any] = {
        "status": "rotated",
        "output_path": os.path.abspath(output_path),
        "rotated_pages": rotated,
        "journal_entry_id": entry_id,
    }
    if backup:
        res["backup_path"] = backup
    return res


def _tool_pdf_to_images(args: Dict[str, Any]) -> Dict[str, Any]:
    input_path = args["input_path"]
    output_dir = args["output_dir"]
    pages = args.get("pages")
    scale = float(args.get("scale", 2.0))
    image_format = str(args.get("image_format", "PNG"))

    if _is_dry_run(args):
        r = PdfDocumentReader(input_path)
        try:
            cnt = len(pages) if pages else r.page_count
        finally:
            r.close()
        return _dry_run_result(
            "pdf_to_images",
            output_dir,
            {"pages": cnt, "image_format": image_format},
            is_dir_target=True,
        )

    existed = os.path.isdir(output_dir)
    imgs = pdf_to_images(
        input_path,
        output_dir,
        pages=pages,
        scale=scale,
        image_format=image_format,
    )
    entry_id = _log_write(
        tool="pdf_to_images",
        target_path=output_dir,
        existed_before=existed,
        backup_path=None,
        pre_sha256=None,
        counts={"images": len(imgs)},
    )
    return {
        "status": "rendered",
        "output_dir": os.path.abspath(output_dir),
        "images": imgs,
        "journal_entry_id": entry_id,
    }


def _tool_zip_extract(args: Dict[str, Any]) -> Dict[str, Any]:
    archive_path = args["archive_path"]
    output_dir = args["output_dir"]
    members = args.get("members")
    pattern = args.get("pattern")
    password = args.get("password")
    overwrite = bool(args.get("overwrite", True))

    if _is_dry_run(args):
        listed = list_archive(archive_path)
        entries = listed.get("entries", [])
        matched = 0
        member_set = set(members) if members else None
        for ent in entries:
            name = ent.get("name", "")
            if member_set is not None and name not in member_set:
                continue
            if pattern and not fnmatch.fnmatch(name, pattern):
                continue
            matched += 1
        return _dry_run_result(
            "zip_extract",
            output_dir,
            {"planned_files": matched},
            is_dir_target=True,
        )

    existed = os.path.isdir(output_dir)
    res = extract_archive(
        archive_path,
        output_dir,
        members=members,
        pattern=pattern,
        password=password,
        overwrite=overwrite,
    )
    entry_id = _log_write(
        tool="zip_extract",
        target_path=output_dir,
        existed_before=existed,
        backup_path=None,
        pre_sha256=None,
        counts={"extracted_count": int(res.get("extracted_count", 0))},
    )
    res["journal_entry_id"] = entry_id
    return res


def _tool_zip_create(args: Dict[str, Any]) -> Dict[str, Any]:
    source_paths = list(args["source_paths"])
    output_zip = args["output_zip"]
    exclude_patterns = args.get("exclude_patterns")
    compression = str(args.get("compression", "deflated"))

    if _is_dry_run(args):
        return _dry_run_result(
            "zip_create",
            output_zip,
            {"source_count": len(source_paths), "compression": compression},
        )

    existed, pre_sha, backup = _prepare_file_write(output_zip)
    res = create_zip(
        source_paths,
        output_zip,
        exclude_patterns=exclude_patterns,
        compression=compression,
    )
    entry_id = _log_write(
        tool="zip_create",
        target_path=output_zip,
        existed_before=existed,
        backup_path=backup,
        pre_sha256=pre_sha,
        counts={"file_count": int(res.get("file_count", 0))},
    )
    res["journal_entry_id"] = entry_id
    if backup:
        res["backup_path"] = backup
    return res


def _tool_agent_log_list(args: Dict[str, Any]) -> Dict[str, Any]:
    limit = int(args.get("limit", 20))
    journal = AgentJournal()
    entries = journal.read_entries(limit=limit)
    return {
        "journal_path": journal.journal_path,
        "count": len(entries),
        "entries": [e.to_dict() for e in entries],
    }


def _tool_undo_last(args: Dict[str, Any]) -> Dict[str, Any]:
    entry_id = args.get("entry_id")
    force = bool(args.get("force", False))
    journal = AgentJournal()
    # Güvenlik: geri alınacak hedef dosya da izinli klasörler içinde olmalı
    candidate = None
    if entry_id:
        for ent in journal.read_entries():
            if ent.id == entry_id and ent.kind == "write":
                candidate = ent
                break
    else:
        candidate = journal.latest_undoable()
    if candidate is not None and candidate.target_path:
        check_path_allowed(candidate.target_path)
    return journal.undo_last(entry_id=entry_id, force=force)


TOOL_HANDLERS = {
    "excel_read": _tool_excel_read,
    "excel_write": _tool_excel_write,
    "csv_to_excel": _tool_csv_to_excel,
    "excel_to_csv": _tool_excel_to_csv,
    "word_read": _tool_word_read,
    "word_write": _tool_word_write,
    "word_find_replace": _tool_word_find_replace,
    "pptx_read": _tool_pptx_read,
    "pptx_write": _tool_pptx_write,
    "pdf_read_and_search": _tool_pdf_read_and_search,
    "pdf_write": _tool_pdf_write,
    "pdf_merge": _tool_pdf_merge,
    "pdf_split": _tool_pdf_split,
    "pdf_rotate": _tool_pdf_rotate,
    "pdf_to_images": _tool_pdf_to_images,
    "pdf_metadata": _tool_pdf_metadata,
    "zip_extract": _tool_zip_extract,
    "zip_create": _tool_zip_create,
    "zip_list": lambda a: list_archive(a["archive_path"]),
    "office_to_pdf": _tool_office_to_pdf,
    "office_search_folder": _tool_office_search_folder,
    "markdown_note": _tool_markdown_note,
    "image_office_tool": _tool_image_office_tool,
    "agent_log_list": _tool_agent_log_list,
    "undo_last": _tool_undo_last,
}


def handle_rpc_request(request: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Tek bir MCP JSON-RPC 2.0 isteğini işler ve yanıt sözlüğü döndürür."""
    req_id = request.get("id")
    method = request.get("method", "")
    params = request.get("params") or {}

    if method == "notifications/initialized" or method.startswith("notifications/"):
        return None

    if method == "ping":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}

    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": PROTOCOL_VERSION,
                "capabilities": {"tools": {}},
                "serverInfo": SERVER_INFO,
            },
        }

    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS_SPEC}}

    if method == "tools/call":
        name = params.get("name", "")
        arguments = params.get("arguments") or {}
        handler = TOOL_HANDLERS.get(name)
        if not handler:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Bilinmeyen araç: {name}"},
            }
        try:
            if not isinstance(arguments, dict):
                raise ValueError("Araç argümanları bir nesne olmalı.")
            validate_tool_paths(arguments)
            result = handler(arguments)
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [
                        {"type": "text", "text": json.dumps(result, ensure_ascii=False, indent=2)}
                    ]
                },
            }
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "isError": True,
                    "content": [{"type": "text", "text": f"Hata: {exc}"}],
                },
            }

    if req_id is None:
        return None

    return {
        "jsonrpc": "2.0",
        "id": req_id,
        "error": {"code": -32601, "message": f"Desteklenmeyen yöntem: {method}"},
    }


def serve_stdio() -> None:
    """Antigravity MCP istemcisi için stdin/stdout üzerinden sürekli JSON-RPC dinler."""
    for stream in (sys.stdin, sys.stdout):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

    for raw_line in sys.stdin:
        line = raw_line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
            resp = handle_rpc_request(req)
            if resp is not None:
                sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
                sys.stdout.flush()
        except Exception as exc:
            err = {
                "jsonrpc": "2.0",
                "id": None,
                "error": {"code": -32700, "message": str(exc)},
            }
            sys.stdout.write(json.dumps(err, ensure_ascii=False) + "\n")
            sys.stdout.flush()


if __name__ == "__main__":
    serve_stdio()
