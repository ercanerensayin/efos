"""Ortak Türkçe sayı ve tutar çözücü + görünüm biçimlendirici (B5 / B11 Denk uyumlu).

Çözümleme kuralları ``Denk.Motor.Cozumleme.TutarCozucu`` ve ``Metin.GorunmezTemizle``
ile birebir uyumludur; masaüstü durum çubuğu (Toplam/Ort./Sayım), sayı biçimi galerisi,
formül motoru ve ileride ``core/denk/`` aynı modülü paylaşır. UI bağımlılığı yoktur.
"""

from __future__ import annotations

import datetime as _dt
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from enum import Enum
from typing import Any, Iterable, Optional, Tuple, Union


class SayiBicimi(Enum):
    """Tutar/sayı ayırıcı yorumlama kipi (Denk.Motor.Cozumleme.SayiBicimi ile eşdeğer)."""

    OTOMATIK = "otomatik"
    TURKCE = "turkce"      # 1.250,50 — nokta binlik, virgül ondalık
    INGILIZCE = "ingilizce"  # 1,250.50 — virgül binlik, nokta ondalık


# Görünmez boşluklar → normal boşluk; sıfır genişlikliler → silinir (Denk Metin.GorunmezTemizle)
_INVISIBLE_TRANS = str.maketrans({
    "\u00a0": " ",
    "\u2007": " ",
    "\u202f": " ",
    "\u2009": " ",
    "\u200a": " ",
    "\t": " ",
    "\r": " ",
    "\n": " ",
    "\u200b": "",
    "\u200c": "",
    "\u200d": "",
    "\u2060": "",
    "\ufeff": "",
})

_DENK_CURRENCIES = ("TRY", "TL", "₺", "YTL")
_EXTRA_CURRENCIES = ("USD", "EUR", "GBP", "$", "€", "£")

DISPLAY_FORMATS: Tuple[Tuple[str, str], ...] = (
    ("", "Genel"),
    ("tl", "TL (1.250,50 ₺)"),
    ("number", "Sayı (1.250,50)"),
    ("percent", "Yüzde (%12,50)"),
    ("date", "Tarih (GG.AA.YYYY)"),
    ("iban", "IBAN (4'lü grup)"),
    ("tckn", "TCKN (Maskeli)"),
)


def strip_invisible(text: Optional[str]) -> str:
    """Görünmez boşlukları normal boşluğa çevirir, sıfır genişlikli karakterleri siler."""
    if not text:
        return ""
    return text.translate(_INVISIBLE_TRANS)


def _all_ascii_digits(s: str) -> bool:
    return bool(s) and all("0" <= c <= "9" for c in s)


def _strip_currency(text: str, currencies: Tuple[str, ...]) -> str:
    t = text
    changed = True
    while changed:
        changed = False
        upper = t.upper()
        for cur in currencies:
            cu = cur.upper()
            n = len(cur)
            if upper.endswith(cu):
                t = t[:-n].strip()
                upper = t.upper()
                changed = True
            if upper.startswith(cu):
                t = t[n:].strip()
                upper = t.upper()
                changed = True
    return t


def _find_decimal_separator(t: str, bicim: SayiBicimi) -> Optional[str]:
    """Metindeki ondalık ayırıcıyı bulur; yoksa None (Denk TutarCozucu.OndalikAyiriciBul)."""
    dots = t.count(".")
    commas = t.count(",")
    if dots == 0 and commas == 0:
        return None

    if dots > 0 and commas > 0:
        # İkisi de varsa sondaki ondalık ayırıcıdır.
        return "." if t.rfind(".") > t.rfind(",") else ","

    sep = "." if dots > 0 else ","
    count = max(dots, commas)
    if count > 1:
        return None  # 1.250.000 veya 1,250,000: hepsi binlik

    after = len(t) - t.rfind(sep) - 1
    if bicim is SayiBicimi.TURKCE:
        return "," if sep == "," else (None if after == 3 else ".")
    if bicim is SayiBicimi.INGILIZCE:
        return "." if sep == "." else (None if after == 3 else ",")
    # OTOMATIK: tek ayırıcı ve ardından tam 3 rakam → Türkçe varsayımla '.' binlik, ',' ondalık
    if after == 3:
        return None if sep == "." else ","
    return sep


def parse_tr_decimal(
    text: Optional[str],
    bicim: SayiBicimi = SayiBicimi.OTOMATIK,
    *,
    extra_currencies: bool = False,
) -> Optional[Decimal]:
    """Türk ve İngiliz biçimli tutar/sayı metinlerini Decimal'e çözer.

    Desteklenen örnekler: ``1.250,50``, ``-1.250,50``, ``(1.250,50)``, ``1250.50``,
    ``2,5``, ``TL 1.000``, ``₺1.250,50``, ``1250,50-``, ``1 250,50``, ``00123``.
    """
    if text is None:
        return None
    if isinstance(text, bool):
        return None
    if isinstance(text, Decimal):
        return text if text.is_finite() else None
    if isinstance(text, int):
        return Decimal(text)
    if isinstance(text, float):
        try:
            d = Decimal(repr(text))
            return d if d.is_finite() else None
        except InvalidOperation:
            return None

    raw = strip_invisible(str(text)).strip()
    if not raw:
        return None

    negatif = False
    t = raw
    if t.startswith("(") and t.endswith(")"):
        negatif = True
        t = t[1:-1].strip()

    currencies = _DENK_CURRENCIES + (_EXTRA_CURRENCIES if extra_currencies else ())
    t = _strip_currency(t, currencies)

    if t.startswith("-") or t.startswith("\u2212"):
        negatif = not negatif
        t = t[1:].strip()
    elif t.startswith("+"):
        t = t[1:].strip()

    if t.endswith("-"):
        negatif = not negatif
        t = t[:-1].strip()

    # İşaret sonrası olası para birimini de temizle (örn. "- TL 1.000" veya "-₺1.000")
    t = _strip_currency(t, currencies)

    # Yalnızca rakam, nokta, virgül, boşluk ve kesme işareti kalabilir
    chars = []
    has_digit = False
    for c in t:
        if "0" <= c <= "9":
            chars.append(c)
            has_digit = True
        elif c in (".", ","):
            chars.append(c)
        elif c in (" ", "'"):
            continue
        else:
            return None

    t = "".join(chars)
    if not t or not has_digit:
        return None

    dec_sep = _find_decimal_separator(t, bicim)
    if dec_sep is not None:
        idx = t.rfind(dec_sep)
        int_part = t[:idx]
        frac_part = t[idx + 1:]
        if "." in frac_part or "," in frac_part:
            return None
    else:
        int_part = t
        frac_part = ""

    # Binlik gruplama doğrulaması: 1.250.000 geçerli, 1,2,3 geçersiz
    if "." in int_part and "," in int_part:
        return None
    thousands_sep = "." if "." in int_part else ("," if "," in int_part else None)
    if thousands_sep is not None:
        groups = int_part.split(thousands_sep)
        if not (1 <= len(groups[0]) <= 3):
            return None
        for grp in groups[1:]:
            if len(grp) != 3:
                return None

    int_part = int_part.replace(".", "").replace(",", "")
    if not int_part:
        int_part = "0"
    if not _all_ascii_digits(int_part):
        return None
    if frac_part and not _all_ascii_digits(frac_part):
        return None

    canonical = f"{int_part}.{frac_part}" if frac_part else int_part
    try:
        val = Decimal(canonical)
    except InvalidOperation:
        return None
    if not val.is_finite():
        return None
    return -val if negatif and val != 0 else (Decimal("0") if val == 0 else val)


def to_kurus(value: Decimal) -> int:
    """Decimal tutarı 64-bit tamsayı kuruşa çevirir (yarımı sıfırdan uzağa yuvarlar)."""
    return int((value * Decimal(100)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def parse_tr_kurus(
    text: Optional[str],
    bicim: SayiBicimi = SayiBicimi.OTOMATIK,
) -> Optional[int]:
    """Metni kuruş tamsayısına çözer (Denk.Motor.Cozumleme.TutarCozucu.TryKurus)."""
    val = parse_tr_decimal(text, bicim)
    return to_kurus(val) if val is not None else None


def guess_column_format(values: Iterable[str]) -> Tuple[SayiBicimi, bool]:
    """Bir sütundaki metinlere bakarak (SayiBicimi, belirsiz_mi) tahmini döndürür."""
    tr = 0
    en = 0
    belirsiz = 0
    for ham in values:
        if not ham or not str(ham).strip():
            continue
        t = str(ham).strip()
        dots = t.count(".")
        commas = t.count(",")
        if dots > 0 and commas > 0:
            if t.rfind(",") > t.rfind("."):
                tr += 1
            else:
                en += 1
            continue
        if dots == 0 and commas == 0:
            continue
        sep = "." if dots > 0 else ","
        count = max(dots, commas)
        pos = t.rfind(sep) + 1
        after = 0
        while pos + after < len(t) and t[pos + after].isdigit():
            after += 1
        if count > 1:
            if sep == ".":
                tr += 1
            else:
                en += 1
        elif after == 3:
            belirsiz += 1
        else:
            if sep == ",":
                tr += 1
            else:
                en += 1

    if tr == 0 and en == 0:
        return (SayiBicimi.TURKCE, belirsiz > 0)
    if tr >= en:
        return (SayiBicimi.TURKCE, en > 0)
    return (SayiBicimi.INGILIZCE, tr > 0)


def format_tr_number(
    value: Union[Decimal, float, int],
    *,
    decimals: Optional[int] = None,
    grouped: bool = True,
) -> str:
    """Sayıyı Türkçe biçimde yazar: binlik nokta, ondalık virgül (1.250,50)."""
    if isinstance(value, Decimal):
        d = value
    elif isinstance(value, int) and not isinstance(value, bool):
        d = Decimal(value)
    else:
        d = Decimal(repr(float(value)))

    if d == 0:
        d = Decimal("0")

    neg = d < 0
    ad = -d if neg else d

    if decimals is not None:
        q = Decimal(1).scaleb(-decimals)
        ad = ad.quantize(q, rounding=ROUND_HALF_UP)
        raw_str = f"{ad:.{decimals}f}"
    else:
        # En çok 10 ondalık hane, sondaki gereksiz sıfırlar atılır (Denk SayiMetni ile uyumlu)
        ad = ad.quantize(Decimal("0.0000000001"), rounding=ROUND_HALF_UP)
        raw_str = format(ad, "f")
        if "." in raw_str:
            raw_str = raw_str.rstrip("0").rstrip(".")

    if "." in raw_str:
        int_part, frac_part = raw_str.split(".", 1)
    else:
        int_part, frac_part = raw_str, ""

    if grouped and len(int_part) > 3:
        parts = []
        while len(int_part) > 3:
            parts.append(int_part[-3:])
            int_part = int_part[:-3]
        parts.append(int_part)
        int_part = ".".join(reversed(parts))

    sign = "-" if neg else ""
    return f"{sign}{int_part},{frac_part}" if frac_part else f"{sign}{int_part}"


def format_tr_kurus(kurus: int) -> str:
    """Kuruş tamsayısını Türkçe para metnine çevirir: 125050 → '1.250,50', -5 → '-0,05'."""
    return format_tr_number(Decimal(kurus) / Decimal(100), decimals=2, grouped=True)


def _to_decimal_for_display(raw: str, evaluated: Any) -> Optional[Decimal]:
    if isinstance(evaluated, bool) or evaluated is None:
        pass
    elif isinstance(evaluated, (Decimal, int, float)):
        return parse_tr_decimal(evaluated)
    txt = raw[1:] if raw.startswith("'") else raw
    txt = txt.strip()
    if txt.endswith("%"):
        inner = parse_tr_decimal(txt[:-1], extra_currencies=True)
        return inner / Decimal(100) if inner is not None else None
    if txt.startswith("%"):
        inner = parse_tr_decimal(txt[1:], extra_currencies=True)
        return inner / Decimal(100) if inner is not None else None
    return parse_tr_decimal(txt, extra_currencies=True)


def format_cell_display(raw: str, evaluated: Any, fmt_key: str) -> str:
    """Hücrenin ham değerini bozmadan yalnızca görünümünü biçimlendirir (B5).

    Desteklenen biçimler: ``""``/``"general"``, ``"tl"``, ``"number"``,
    ``"percent"``, ``"date"``, ``"iban"``, ``"tckn"``.
    """
    key = (fmt_key or "").strip().lower()
    base_text = raw[1:] if raw.startswith("'") else raw
    if not key or key == "general":
        return base_text

    if isinstance(evaluated, str) and evaluated.startswith("#"):
        return evaluated

    if key == "tl":
        d = _to_decimal_for_display(raw, evaluated)
        if d is None:
            return base_text
        return f"{format_tr_number(d, decimals=2, grouped=True)} ₺"

    if key == "number":
        d = _to_decimal_for_display(raw, evaluated)
        if d is None:
            return base_text
        return format_tr_number(d, decimals=2, grouped=True)

    if key == "percent":
        d = _to_decimal_for_display(raw, evaluated)
        if d is None:
            return base_text
        pct = d * Decimal(100)
        return f"%{format_tr_number(pct, decimals=2, grouped=False)}"

    if key == "date":
        if isinstance(evaluated, _dt.datetime):
            return evaluated.strftime("%d.%m.%Y")
        if isinstance(evaluated, _dt.date):
            return evaluated.strftime("%d.%m.%Y")
        d = _to_decimal_for_display(raw, evaluated)
        if d is not None and Decimal(1) <= d <= Decimal(2958465):
            dt = _dt.date(1899, 12, 30) + _dt.timedelta(days=int(d))
            return dt.strftime("%d.%m.%Y")
        return base_text

    if key == "iban":
        cleaned = "".join(base_text.split()).upper()
        if not cleaned:
            return ""
        return " ".join(cleaned[i:i + 4] for i in range(0, len(cleaned), 4))

    if key == "tckn":
        digits = "".join(ch for ch in base_text if not ch.isspace())
        if len(digits) == 11 and _all_ascii_digits(digits):
            return f"{digits[:3]}*****{digits[-3:]}"
        return base_text

    return base_text
