"""Türkçe büyük/küçük harf katlama ve arama yardımcıları.

Çekirdek (core), arayüz (ui), MCP sunucusu ve Denk modülleri tarafından
ortak kullanılır; UI bağımlılığı yoktur.
"""

from __future__ import annotations


_TR_LOWER_MAP = str.maketrans({
    "İ": "i",
    "I": "ı",
    "Ç": "ç",
    "Ş": "ş",
    "Ğ": "ğ",
    "Ö": "ö",
    "Ü": "ü",
})

_TR_ASCII_MAP = str.maketrans({
    "ç": "c",
    "ğ": "g",
    "ı": "i",
    "ö": "o",
    "ş": "s",
    "ü": "u",
})


def tr_fold(text: str) -> str:
    """Türkçe büyük/küçük harf katlaması (İ→i, I→ı, Ç→ç, Ş→ş, Ğ→ğ, Ö→ö, Ü→ü)."""
    if not text:
        return ""
    return text.translate(_TR_LOWER_MAP).casefold()


def tr_ascii_fold(text: str) -> str:
    """Türkçe karakterleri aksansız ASCII karşılıklarına katlar (yedek eşleme için)."""
    return tr_fold(text).translate(_TR_ASCII_MAP)


def tr_matches(query: str, text: str) -> bool:
    """Türkçe duyarlı alt-dize eşleşmesi (I/ı ve İ/i doğru ayrılır, ASCII yazım da eşleşir)."""
    q = query.strip()
    if not q:
        return True
    q_tr = tr_fold(q)
    t_tr = tr_fold(text)
    if q_tr in t_tr:
        return True
    # Yalnızca kullanıcı ASCII yazdıysa (ör. "birlestir" → "birleştir") yedek eşleme yap
    q_asc = tr_ascii_fold(q)
    if q_asc == q_tr:
        return q_asc in tr_ascii_fold(text)
    return False
