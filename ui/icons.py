"""Tema renginde çizilen Lucide simgeleri.

``set_icon(button, "bold")`` düğmeye simge koyar ve kaydeder; tema değişince
``refresh(dark)`` tüm kayıtlı düğmelerin simgelerini yeni renkle yeniden çizer.
"""

from __future__ import annotations

import weakref
from typing import Dict, Tuple

from PyQt6.QtCore import QByteArray, QRectF, QSize, Qt
from PyQt6.QtGui import QIcon, QImage, QPainter, QPixmap

from ui.icon_data import ICONS

LIGHT_COLOR = "#334155"
DARK_COLOR = "#cbd5e1"
ACCENT_ON = "#ffffff"

_state = {"dark": False}
_cache: Dict[Tuple[str, str], QIcon] = {}
_pixmap_cache: Dict[Tuple[str, str, int], QPixmap] = {}
_registry: "weakref.WeakKeyDictionary" = weakref.WeakKeyDictionary()


def _svg(name: str, color: str) -> bytes:
    inner = ICONS.get(name, "")
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" '
        f'color="{color}" stroke="{color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{inner}</svg>'
    ).encode("utf-8")


def _render(name: str, color: str, px: int) -> QPixmap:
    from PyQt6.QtSvg import QSvgRenderer

    img = QImage(px, px, QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(_svg(name, color)))
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    renderer.render(p, QRectF(0, 0, px, px))
    p.end()
    return QPixmap.fromImage(img)


def pixmap(name: str, px: int = 16, color: str = "") -> QPixmap:
    """Tek bir boyut için önbellekli QPixmap döndürür (komut paleti gibi hızlı listeler için)."""
    color = color or (DARK_COLOR if _state["dark"] else LIGHT_COLOR)
    key = (name, color, px)
    pm = _pixmap_cache.get(key)
    if pm is None:
        pm = _render(name, color, px) if name in ICONS else QPixmap()
        _pixmap_cache[key] = pm
    return pm


def icon(name: str, color: str = "") -> QIcon:
    color = color or (DARK_COLOR if _state["dark"] else LIGHT_COLOR)
    key = (name, color)
    ic = _cache.get(key)
    if ic is None:
        ic = QIcon()
        if name in ICONS:
            for px in (16, 20, 24, 32, 40, 48):
                ic.addPixmap(_render(name, color, px), QIcon.Mode.Normal, QIcon.State.Off)
            # Seçili (vurgulu) düğmelerde beyaz
            for px in (16, 20, 24, 32, 40, 48):
                ic.addPixmap(_render(name, ACCENT_ON, px), QIcon.Mode.Normal, QIcon.State.On)
        _cache[key] = ic
    return ic


def set_icon(widget, name: str, size: int = 18, color: str = "") -> None:
    """QPushButton / QToolButton / QAction'a tema renkli simge verir."""
    widget.setIcon(icon(name, color))
    if hasattr(widget, "setIconSize"):
        widget.setIconSize(QSize(size, size))
    _registry[widget] = (name, color)


def refresh(dark: bool) -> None:
    _state["dark"] = dark
    for widget, (name, color) in list(_registry.items()):
        try:
            widget.setIcon(icon(name, color))
        except RuntimeError:  # silinmiş Qt nesnesi
            pass


def is_dark() -> bool:
    return _state["dark"]



def tool_button(text: str, icon_name: str, tooltip: str = "", on_click=None, checkable: bool = False,
                show_text: bool = False, primary: bool = False):
    """Araç çubuğu için simgeli, çerçevesiz düğme."""
    from PyQt6.QtWidgets import QToolButton

    b = QToolButton()
    b.setText(text)
    b.setToolTip(tooltip or text)
    b.setCheckable(checkable)
    b.setAutoRaise(True)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    b.setToolButtonStyle(
        Qt.ToolButtonStyle.ToolButtonTextBesideIcon if show_text else Qt.ToolButtonStyle.ToolButtonIconOnly
    )
    if primary:
        b.setObjectName("primaryBtn")
        set_icon(b, icon_name, color=ACCENT_ON)
    else:
        set_icon(b, icon_name)
    if on_click is not None:
        b.clicked.connect(on_click)
    return b


__all__ = ["icon", "pixmap", "set_icon", "refresh", "is_dark", "tool_button"]
