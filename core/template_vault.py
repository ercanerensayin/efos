"""EFOS-Ofis içeriksiz Şablon Kasası (B7).

Hazır belge içeriği barındırmaz: kullanıcının kendi .docx/.xlsx/.pptx
şablonlarını eklediği yerel klasörü yönetir ve şablondan açılan her belgeyi
orijinal şablona dokunmadan yeni bir kopya olarak başlatır.
"""

from __future__ import annotations

import os
import shutil
from dataclasses import dataclass
from datetime import datetime
from typing import List, Optional

from core.text_tr import tr_fold, tr_matches


SUPPORTED_TEMPLATE_EXTS = (".docx", ".xlsx", ".xlsm", ".pptx")


def template_kind(filepath: str) -> str:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        return "doc"
    if ext in (".xlsx", ".xlsm"):
        return "sheet"
    if ext == ".pptx":
        return "slide"
    return ""


@dataclass
class TemplateEntry:
    path: str
    name: str
    stem: str
    kind: str
    ext: str
    size_bytes: int
    modified: str


class TemplateVault:
    """Kullanıcının yerel şablon klasörünü salt-okunur kopya garantisiyle yönetir."""

    def __init__(self, vault_dir: str) -> None:
        self.vault_dir = os.path.abspath(vault_dir)

    def ensure_dir(self) -> str:
        os.makedirs(self.vault_dir, exist_ok=True)
        return self.vault_dir

    def is_inside_vault(self, filepath: Optional[str]) -> bool:
        """Verilen yolun şablon kasasının içinde olup olmadığını güvenli biçimde denetler."""
        if not filepath:
            return False
        try:
            real_vault = os.path.realpath(self.vault_dir)
            real_target = os.path.realpath(os.path.abspath(filepath))
            return os.path.commonpath([real_vault, real_target]) == real_vault
        except ValueError:
            return False

    def list_templates(
        self, kind_filter: Optional[str] = None, query: str = ""
    ) -> List[TemplateEntry]:
        """Şablon klasöründeki desteklenen dosyaları listeler (boşsa hata vermeden [])."""
        if not os.path.isdir(self.vault_dir):
            return []

        entries: List[TemplateEntry] = []
        try:
            names = os.listdir(self.vault_dir)
        except OSError:
            return []

        for fn in names:
            if fn.startswith(".") or fn.startswith("~$"):
                continue
            full = os.path.join(self.vault_dir, fn)
            if not os.path.isfile(full):
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext not in SUPPORTED_TEMPLATE_EXTS:
                continue
            kind = template_kind(full)
            if kind_filter and kind_filter != "all" and kind != kind_filter:
                continue
            if query.strip() and not tr_matches(query, fn):
                continue
            try:
                st = os.stat(full)
                size = st.st_size
                mod = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")
            except OSError:
                size = 0
                mod = ""
            entries.append(
                TemplateEntry(
                    path=os.path.abspath(full),
                    name=fn,
                    stem=os.path.splitext(fn)[0],
                    kind=kind,
                    ext=ext,
                    size_bytes=size,
                    modified=mod,
                )
            )

        entries.sort(key=lambda e: tr_fold(e.name))
        return entries

    def add_template(self, source_filepath: str) -> TemplateEntry:
        """Kullanıcının seçtiği .docx/.xlsx/.pptx dosyasını şablon kasasına kopyalar."""
        if not source_filepath or not os.path.isfile(source_filepath):
            raise FileNotFoundError(f"Şablon kaynağı bulunamadı: {source_filepath}")
        ext = os.path.splitext(source_filepath)[1].lower()
        if ext not in SUPPORTED_TEMPLATE_EXTS:
            raise ValueError(
                f"Desteklenmeyen şablon formatı: {ext} "
                f"(izin verilenler: {', '.join(SUPPORTED_TEMPLATE_EXTS)})"
            )

        self.ensure_dir()
        base_name = os.path.basename(source_filepath)
        stem, ext_orig = os.path.splitext(base_name)
        target = os.path.join(self.vault_dir, base_name)
        counter = 2
        while os.path.exists(target):
            if os.path.normcase(os.path.abspath(target)) == os.path.normcase(os.path.abspath(source_filepath)):
                break
            target = os.path.join(self.vault_dir, f"{stem} ({counter}){ext_orig}")
            counter += 1

        if os.path.normcase(os.path.abspath(target)) != os.path.normcase(os.path.abspath(source_filepath)):
            shutil.copy2(source_filepath, target)

        st = os.stat(target)
        return TemplateEntry(
            path=os.path.abspath(target),
            name=os.path.basename(target),
            stem=os.path.splitext(os.path.basename(target))[0],
            kind=template_kind(target),
            ext=ext,
            size_bytes=st.st_size,
            modified=datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
        )

    def remove_template(self, template_path: str) -> bool:
        """Yalnızca kasa içindeki bir şablon dosyasını kaldırır."""
        if not self.is_inside_vault(template_path):
            raise ValueError("Yalnızca şablon kasası içindeki dosyalar kaldırılabilir.")
        if os.path.isfile(template_path):
            os.remove(template_path)
            return True
        return False
