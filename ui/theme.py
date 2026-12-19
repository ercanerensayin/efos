"""EFOS-Ofis v2.4 renk, tipografi ve yoğunluk token sistemi (B8-Çekirdek).

Koyu tema varsayılanı: Koyu Antrasit (#1E1F22 çerçeve, #18191C çalışma yüzeyi) —
uzun tablo okumada halation'ı önler. Her belge türünün kendine özgü aksan rengi
vardır (Word Mavi, Tablo Zümrüt Yeşili, Sunu Terrakota, PDF Bordo, Denk İndigo).
"""

from __future__ import annotations

from typing import Dict

# Belge türü aksan renkleri: (açık tema, koyu antrasit tema)
DOC_ACCENTS: Dict[str, Dict[str, str]] = {
    "home": {"light": "#2B6CB0", "dark": "#5B9BD5", "label": "Ev"},
    "doc": {"light": "#2B6CB0", "dark": "#5B9BD5", "label": "DOC"},
    "sheet": {"light": "#1E7E4E", "dark": "#3FB978", "label": "XLS"},
    "slide": {"light": "#C85A24", "dark": "#E8824C", "label": "PPT"},
    "pdf": {"light": "#B83232", "dark": "#E06666", "label": "PDF"},
    "notes": {"light": "#475569", "dark": "#94A3B8", "label": "NOT"},
    "denk": {"light": "#5B4BC4", "dark": "#8B7CE8", "label": "DENK"},
}


def doc_accent(scope: str, dark: bool) -> str:
    """Belge türü (doc/sheet/slide/pdf/notes/denk/home) için aksan rengini döndürür."""
    entry = DOC_ACCENTS.get(scope, DOC_ACCENTS["home"])
    return entry["dark"] if dark else entry["light"]


def scope_for_extension(filepath: str) -> str:
    ext = (filepath.rsplit(".", 1)[-1].lower() if "." in filepath else "")
    if ext == "docx":
        return "doc"
    if ext in ("xlsx", "xlsm", "csv"):
        return "sheet"
    if ext == "pptx":
        return "slide"
    if ext == "pdf":
        return "pdf"
    if ext in ("md", "txt"):
        return "notes"
    return "home"


_LIGHT: Dict[str, str] = dict(
    window="#F4F5F7",        # bg.chrome
    surface="#FAFBFD",       # bg.panel
    elevated="#FFFFFF",      # bg.elevated
    input="#FFFFFF",         # bg.canvas
    canvas="#E9EDF3",        # belge masası
    paper="#FFFFFF",
    paper_text="#1C1E21",
    paper_border="#D6DBE3",
    text="#1C1E21",          # text.primary
    muted="#5F6672",         # text.secondary
    border="#E1E4E8",        # border.subtle
    border_strong="#CBD2DA",
    hover="#EBEEF3",
    pressed="#DFE4EC",
    accent="#2B6CB0",
    accent_hover="#225792",
    selection="#DBEAFE",
    grid="#E5E9F0",
    header="#F4F5F7",
    header_active="#E1EEFA",
    alt_row="#FAFBFD",
    scroll="#C7CFD9",
    tooltip="#1C1E21",
    status_ok="#1E7E4E",
    status_warn="#B86B14",
    status_err="#C03232",
)

# Koyu Antrasit varsayılan koyu tema (B8-Çekirdek token'ları)
_DARK: Dict[str, str] = dict(
    window="#1E1F22",        # bg.chrome
    surface="#24262B",       # bg.panel
    elevated="#2C2F36",      # bg.elevated
    input="#18191C",         # bg.canvas
    canvas="#141518",        # belge masası
    paper="#1F2126",
    paper_text="#E6E8EC",
    paper_border="#343840",
    text="#E6E8EC",          # text.primary
    muted="#9AA0A6",         # text.secondary
    border="#343840",        # border.subtle
    border_strong="#454A54",
    hover="#2C2F36",
    pressed="#353942",
    accent="#5B9BD5",
    accent_hover="#4689C6",
    selection="#243B55",
    grid="#2D3139",
    header="#1E1F22",
    header_active="#243B55",
    alt_row="#1D1F23",
    scroll="#454A54",
    tooltip="#2C2F36",
    status_ok="#3FB978",
    status_warn="#E5A03D",
    status_err="#E06666",
)

_DENSITY: Dict[str, Dict[str, str]] = {
    "comfortable": dict(
        font_pt="10pt",
        tab_pad="8px 16px",
        btn_pad="6px 12px",
        tool_pad="5px 8px",
        toolbar_pad="5px 8px",
        input_pad="5px 8px",
        list_pad="7px 10px",
    ),
    "compact": dict(
        font_pt="9.5pt",
        tab_pad="5px 12px",
        btn_pad="4px 9px",
        tool_pad="3px 6px",
        toolbar_pad="3px 6px",
        input_pad="3px 6px",
        list_pad="4px 8px",
    ),
}

_BASE = """
QMainWindow, QDialog {{ background-color: {window}; }}
QWidget {{
    color: {text};
    font-family: "Segoe UI Variable Text", "Segoe UI", "Inter", "Calibri", sans-serif;
    font-size: {font_pt};
}}
QMenuBar {{
    background-color: {window};
    border-bottom: 1px solid {border};
    padding: 2px 6px;
}}
QMenuBar::item {{ padding: 5px 10px; border-radius: 5px; background: transparent; }}
QMenuBar::item:selected {{ background-color: {hover}; }}
QMenu {{
    background-color: {elevated};
    border: 1px solid {border};
    border-radius: 8px;
    padding: 5px;
}}
QMenu::item {{ padding: 7px 26px 7px 12px; border-radius: 5px; }}
QMenu::item:selected {{ background-color: {accent}; color: #ffffff; }}
QMenu::separator {{ height: 1px; background: {border}; margin: 4px 8px; }}

QToolBar {{
    background-color: {window};
    border: none;
    border-bottom: 1px solid {border};
    spacing: 2px;
    padding: {toolbar_pad};
}}
QToolBar::separator {{ width: 1px; background: {border}; margin: 4px 7px; }}
QToolButton {{
    background: transparent;
    color: {text};
    border: 1px solid transparent;
    border-radius: 6px;
    padding: {tool_pad};
}}
QToolButton:hover {{ background-color: {hover}; border-color: {border}; }}
QToolButton:pressed {{ background-color: {pressed}; }}
QToolButton:checked {{ background-color: {accent}; border-color: {accent}; color: #ffffff; }}
QToolButton#primaryBtn {{
    background-color: {accent};
    border: 1px solid {accent};
    color: #ffffff;
    font-weight: 600;
    padding: 5px 12px;
}}
QToolButton#primaryBtn:hover {{ background-color: {accent_hover}; }}
QToolButton#primaryBtn:disabled {{
    background-color: {hover};
    border-color: {border};
    color: {muted};
}}
QCheckBox {{ spacing: 6px; color: {text}; }}
QCheckBox::indicator {{
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1px solid {border_strong};
    background-color: {input};
}}
QCheckBox::indicator:checked {{
    background-color: {accent};
    border-color: {accent};
}}

QPushButton {{
    background-color: {elevated};
    color: {text};
    border: 1px solid {border_strong};
    border-radius: 6px;
    padding: {btn_pad};
}}
QPushButton:hover {{ background-color: {hover}; }}
QPushButton:checked {{ background-color: {accent}; border-color: {accent}; color: #ffffff; }}
QPushButton#primaryBtn {{
    background-color: {accent};
    color: #ffffff;
    border: 1px solid {accent};
    font-weight: 600;
}}
QPushButton#primaryBtn:hover {{ background-color: {accent_hover}; }}
QPushButton#ghostBtn {{
    background: transparent;
    border: 1px solid transparent;
    color: {muted};
    padding: 4px 8px;
}}
QPushButton#ghostBtn:hover {{ background-color: {hover}; color: {text}; border-color: {border}; }}

QTabWidget::pane {{
    border: 1px solid {border};
    background-color: {surface};
    border-radius: 8px;
    top: -1px;
}}
QTabBar::tab {{
    background-color: transparent;
    color: {muted};
    padding: {tab_pad};
    margin-right: 2px;
    border: 1px solid transparent;
    border-top: 2px solid transparent;
    border-top-left-radius: 7px;
    border-top-right-radius: 7px;
}}
QTabBar::tab:hover {{ color: {text}; background-color: {hover}; }}
QTabBar::tab:selected {{
    background-color: {elevated};
    color: {text};
    font-weight: 600;
    border: 1px solid {border};
    border-top: 2px solid {active_accent};
    border-bottom: 1px solid {elevated};
}}
QTabBar::tab:bottom {{
    border-top-left-radius: 0; border-top-right-radius: 0;
    border-bottom-left-radius: 7px; border-bottom-right-radius: 7px;
}}
QTabBar::tab:bottom:selected {{ border-bottom: 2px solid {active_accent}; border-top: 1px solid {border}; }}

QFrame#docAccentBar {{ background-color: {active_accent}; border: none; }}

QLineEdit, QComboBox, QSpinBox, QFontComboBox {{
    background-color: {input};
    color: {text};
    border: 1px solid {border_strong};
    border-radius: 6px;
    padding: {input_pad};
    selection-background-color: {accent};
}}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{ border: 1px solid {accent}; }}
QComboBox::drop-down {{ border: none; width: 18px; }}
QComboBox QAbstractItemView {{
    background-color: {elevated}; border: 1px solid {border}; selection-background-color: {accent};
}}

QTextEdit, QPlainTextEdit {{
    background-color: {input};
    color: {text};
    border: 1px solid {border};
    border-radius: 6px;
    padding: 6px 8px;
    selection-background-color: {accent};
}}

/* Belge: gri/antrasit masa üzerinde A4 kâğıt */
QWidget#docCanvas {{ background-color: {canvas}; }}
QTextEdit#paper {{
    background-color: {paper};
    color: {paper_text};
    border: 1px solid {paper_border};
    border-radius: 2px;
    padding: 0px;
}}

QTableWidget, QTableView {{
    background-color: {input};
    alternate-background-color: {alt_row};
    color: {text};
    gridline-color: {grid};
    selection-background-color: {selection};
    selection-color: {text};
    border: 1px solid {border};
    border-radius: 4px;
}}
QTableView::item:focus {{ border: 2px solid {active_accent}; }}
QHeaderView::section {{
    background-color: {header};
    color: {muted};
    padding: 4px 6px;
    border: none;
    border-right: 1px solid {grid};
    border-bottom: 1px solid {grid};
    font-weight: 600;
}}
QHeaderView::section:checked {{ background-color: {header_active}; color: {active_accent}; }}
QTableCornerButton::section {{ background-color: {header}; border: none; border-bottom: 1px solid {grid}; }}

QListWidget {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 6px;
    padding: 4px;
}}
QListWidget::item {{ padding: {list_pad}; border-radius: 5px; }}
QListWidget::item:selected {{ background-color: {selection}; color: {text}; }}
QListWidget#slideList {{ background-color: {canvas}; }}
QListWidget#slideList::item {{ color: {muted}; border-radius: 6px; padding: 4px; }}
QListWidget#slideList::item:selected {{ background-color: {selection}; color: {text}; border: 2px solid {active_accent}; }}

/* Komut Paleti (B1) */
QDialog#commandPalette {{
    background-color: {elevated};
    border: 1px solid {border_strong};
    border-radius: 10px;
}}
QLineEdit#paletteSearch {{
    background-color: {input};
    font-size: 11pt;
    padding: 9px 12px;
    border: 1px solid {border_strong};
    border-radius: 8px;
}}
QLineEdit#paletteSearch:focus {{ border: 1.5px solid {accent}; }}
QListWidget#paletteList {{
    background-color: {elevated};
    border: none;
    padding: 2px;
}}
QListWidget#paletteList::item {{
    padding: 0px;
    border-radius: 6px;
}}
QListWidget#paletteList::item:selected {{
    background-color: {selection};
    color: {text};
}}

/* Ev Ekranı ve Şablon Kasası (B2 + B7) */
QWidget#homeRoot {{ background-color: {window}; }}
QFrame#homeCard {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 10px;
}}
QFrame#homeRow {{
    background-color: {elevated};
    border: 1px solid {border};
    border-radius: 8px;
}}
QFrame#homeRow:hover {{ border-color: {accent}; }}
QLabel#homeTitle {{ font-size: 15pt; font-weight: 700; color: {text}; }}
QLabel#sectionTitle {{ font-size: 11pt; font-weight: 600; color: {text}; }}
QLabel#shortcutBadge {{
    font-family: "Cascadia Mono", "Consolas", monospace;
    font-size: 8.5pt;
    color: {muted};
    background-color: {window};
    border: 1px solid {border};
    border-radius: 4px;
    padding: 2px 6px;
}}
QLabel#statusOk {{ color: {status_ok}; font-weight: 600; font-size: 9pt; padding: 0 6px; }}
QLabel#statusWarn {{ color: {status_warn}; font-weight: 600; font-size: 9pt; padding: 0 6px; }}
QLabel#statusErr {{ color: {status_err}; font-weight: 600; font-size: 9pt; padding: 0 6px; }}
QPushButton#statusLink {{
    background: transparent;
    border: none;
    color: {accent};
    font-size: 9pt;
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 4px;
}}
QPushButton#statusLink:hover {{ background-color: {hover}; text-decoration: underline; }}
QPushButton#statusMutedLink {{
    background: transparent;
    border: none;
    color: {muted};
    font-size: 9pt;
    padding: 1px 6px;
    border-radius: 4px;
}}
QPushButton#statusMutedLink:hover {{ background-color: {hover}; color: {text}; }}
QLabel#formulaHint {{ color: {muted}; font-size: 8.5pt; padding: 0 4px; }}
QLabel#formulaErrorHint {{ color: {status_err}; font-size: 8.5pt; font-weight: 600; padding: 0 4px; }}

QLabel#panelHeader {{ font-weight: 600; color: {text}; padding: 4px 2px; }}
QLabel#mutedLabel {{ color: {muted}; font-size: 9pt; }}
QLabel#chartCard {{ background-color: {paper}; border: 1px solid {border}; border-radius: 8px; padding: 6px; }}

QScrollBar:vertical {{ background: transparent; width: 11px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: {scroll}; border-radius: 4px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: {muted}; }}
QScrollBar:horizontal {{ background: transparent; height: 11px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: {scroll}; border-radius: 4px; min-width: 28px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

QScrollArea {{ background: transparent; border: none; }}
QWidget#chartInner {{ background: transparent; }}
QSplitter::handle {{ background-color: transparent; }}
QSplitter::handle:hover {{ background-color: {border}; }}
QStatusBar {{ background-color: {window}; border-top: 1px solid {border}; color: {muted}; }}
QStatusBar::item {{ border: none; }}
QToolTip {{ background-color: {tooltip}; color: #ffffff; border: 1px solid {border}; padding: 5px 8px; border-radius: 5px; }}
"""


def build_stylesheet(dark: bool, active_scope: str = "home", density: str = "comfortable") -> str:
    """Tema (açık / koyu antrasit), aktif belge aksanı ve yoğunluk için QSS üretir."""
    tokens = dict(_DARK if dark else _LIGHT)
    tokens["active_accent"] = doc_accent(active_scope, dark)
    tokens.update(_DENSITY.get(density, _DENSITY["comfortable"]))
    return _BASE.format(**tokens)


def theme_palette(dark: bool):
    """Stil sayfasının ulaşmadığı yerel bileşenler (kaydırma alanı, açılır liste) için palet."""
    from PyQt6.QtGui import QColor, QPalette

    c = _DARK if dark else _LIGHT
    pal = QPalette()
    roles = {
        QPalette.ColorRole.Window: c["window"],
        QPalette.ColorRole.WindowText: c["text"],
        QPalette.ColorRole.Base: c["input"],
        QPalette.ColorRole.AlternateBase: c["alt_row"],
        QPalette.ColorRole.Text: c["text"],
        QPalette.ColorRole.Button: c["elevated"],
        QPalette.ColorRole.ButtonText: c["text"],
        QPalette.ColorRole.Highlight: c["accent"],
        QPalette.ColorRole.HighlightedText: "#ffffff",
        QPalette.ColorRole.ToolTipBase: c["tooltip"],
        QPalette.ColorRole.ToolTipText: "#ffffff",
        QPalette.ColorRole.PlaceholderText: c["muted"],
    }
    for role, col in roles.items():
        pal.setColor(role, QColor(col))
    return pal


LIGHT_THEME = build_stylesheet(dark=False, active_scope="doc", density="comfortable")
DARK_THEME = build_stylesheet(dark=True, active_scope="doc", density="comfortable")
PALETTES = {"light": _LIGHT, "dark": _DARK}

__all__ = [
    "DOC_ACCENTS",
    "LIGHT_THEME",
    "DARK_THEME",
    "PALETTES",
    "build_stylesheet",
    "doc_accent",
    "scope_for_extension",
    "theme_palette",
]
