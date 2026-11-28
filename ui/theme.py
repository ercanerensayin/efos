"""EFOS-Ofis açık ve koyu tema (Windows 11 / Fluent esintili, sade ve düz).

Renk sistemi: nötr arduvaz gri yüzeyler + tek vurgu rengi (mavi). Araç
çubuğu düğmeleri çerçevesizdir (yalnızca üzerine gelince belirir); birincil
eylem (Kaydet, PDF Aktar, Sunumu Başlat) dolgu renkli düğmedir.
"""

_BASE = """
QMainWindow, QDialog {{ background-color: {window}; }}
QWidget {{
    color: {text};
    font-family: "Segoe UI Variable Text", "Segoe UI", "Calibri", sans-serif;
    font-size: 10pt;
}}
QMenuBar {{
    background-color: {surface};
    border-bottom: 1px solid {border};
    padding: 2px 6px;
}}
QMenuBar::item {{ padding: 5px 10px; border-radius: 5px; background: transparent; }}
QMenuBar::item:selected {{ background-color: {hover}; }}
QMenu {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 8px;
    padding: 5px;
}}
QMenu::item {{ padding: 7px 26px 7px 12px; border-radius: 5px; }}
QMenu::item:selected {{ background-color: {accent}; color: #ffffff; }}
QMenu::separator {{ height: 1px; background: {border}; margin: 4px 8px; }}

QToolBar {{
    background-color: {surface};
    border: none;
    border-bottom: 1px solid {border};
    spacing: 2px;
    padding: 5px 8px;
}}
QToolBar::separator {{ width: 1px; background: {border}; margin: 4px 7px; }}
QToolButton {{
    background: transparent;
    color: {text};
    border: 1px solid transparent;
    border-radius: 6px;
    padding: 5px 7px;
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

QPushButton {{
    background-color: {surface};
    color: {text};
    border: 1px solid {border_strong};
    border-radius: 6px;
    padding: 6px 12px;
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

QTabWidget::pane {{
    border: 1px solid {border};
    background-color: {surface};
    border-radius: 8px;
    top: -1px;
}}
QTabBar::tab {{
    background-color: transparent;
    color: {muted};
    padding: 8px 16px;
    margin-right: 2px;
    border: 1px solid transparent;
    border-top-left-radius: 7px;
    border-top-right-radius: 7px;
}}
QTabBar::tab:hover {{ color: {text}; background-color: {hover}; }}
QTabBar::tab:selected {{
    background-color: {surface};
    color: {text};
    font-weight: 600;
    border: 1px solid {border};
    border-bottom: 2px solid {accent};
}}
QTabBar::tab:bottom {{
    border-top-left-radius: 0; border-top-right-radius: 0;
    border-bottom-left-radius: 7px; border-bottom-right-radius: 7px;
}}
QTabBar::tab:bottom:selected {{ border-bottom: 1px solid {border}; border-top: 2px solid {accent}; }}

QLineEdit, QComboBox, QSpinBox, QFontComboBox {{
    background-color: {input};
    color: {text};
    border: 1px solid {border_strong};
    border-radius: 6px;
    padding: 4px 8px;
    selection-background-color: {accent};
}}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{ border: 1px solid {accent}; }}
QComboBox::drop-down {{ border: none; width: 18px; }}
QComboBox QAbstractItemView {{
    background-color: {surface}; border: 1px solid {border}; selection-background-color: {accent};
}}

QTextEdit, QPlainTextEdit {{
    background-color: {input};
    color: {text};
    border: 1px solid {border};
    border-radius: 6px;
    padding: 6px 8px;
    selection-background-color: {accent};
}}

/* Belge: gri masa üzerinde A4 kâğıt */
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
QTableView::item:focus {{ border: 2px solid {accent}; }}
QHeaderView::section {{
    background-color: {header};
    color: {muted};
    padding: 4px 6px;
    border: none;
    border-right: 1px solid {grid};
    border-bottom: 1px solid {grid};
    font-weight: 600;
}}
QHeaderView::section:checked {{ background-color: {header_active}; color: {accent}; }}
QTableCornerButton::section {{ background-color: {header}; border: none; border-bottom: 1px solid {grid}; }}

QListWidget {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 6px;
    padding: 4px;
}}
QListWidget#slideList {{ background-color: {canvas}; }}
QListWidget#slideList::item {{ color: {muted}; border-radius: 6px; padding: 4px; }}
QListWidget#slideList::item:selected {{ background-color: {selection}; color: {text}; border: 2px solid {accent}; }}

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
QStatusBar {{ background-color: {surface}; border-top: 1px solid {border}; color: {muted}; }}
QToolTip {{ background-color: {tooltip}; color: #ffffff; border: none; padding: 5px 8px; border-radius: 5px; }}
"""

_LIGHT = dict(
    window="#f3f5f9", surface="#ffffff", input="#ffffff", canvas="#e9edf3", paper="#ffffff",
    paper_text="#111827", paper_border="#d6dbe3", text="#1e293b", muted="#64748b", border="#e2e8f0",
    border_strong="#cbd5e1", hover="#eef2f7", pressed="#e2e8f0", accent="#2563eb", accent_hover="#1d4ed8",
    selection="#dbeafe", grid="#e5e9f0", header="#f8fafc", header_active="#e0e7ff", alt_row="#f8fafc",
    scroll="#cbd5e1", tooltip="#1e293b",
)
_DARK = dict(
    window="#0f172a", surface="#162033", input="#1b2638", canvas="#0b1220", paper="#1f2937",
    paper_text="#f1f5f9", paper_border="#334155", text="#e2e8f0", muted="#94a3b8", border="#263247",
    border_strong="#334155", hover="#223049", pressed="#2b3a55", accent="#3b82f6", accent_hover="#2563eb",
    selection="#1e3a8a", grid="#283548", header="#131d2e", header_active="#1e3a8a", alt_row="#182335",
    scroll="#334155", tooltip="#334155",
)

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
        QPalette.ColorRole.Button: c["surface"],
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


LIGHT_THEME = _BASE.format(**_LIGHT)
DARK_THEME = _BASE.format(**_DARK)
PALETTES = {"light": _LIGHT, "dark": _DARK}

__all__ = ["LIGHT_THEME", "DARK_THEME", "PALETTES", "theme_palette"]
