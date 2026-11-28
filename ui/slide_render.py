"""Slayt çizici: önizleme, küçük resimler ve tam ekran sunum aynı kodu kullanır.

Dosyadan açılan slaytlar, dosyadaki şekillerin gerçek konumlarında çizilir
(metin kutuları, resimler, grafikler, tablolar, şekil grupları, ana slayt
grafikleri). Başlık ve içerik alanları düzenlendiyse yeni metin özgün kutunun
içine, özgün yazı boyutu ve rengiyle çizilir. Yeni eklenen slaytlar sade
düzen şablonuyla çizilir.
"""

from __future__ import annotations

import os
from typing import Dict, List, Optional, Tuple

from PyQt6.QtCore import QRectF, Qt
from PyQt6.QtGui import QBrush, QColor, QFont, QFontMetricsF, QImage, QPainter, QPen, QPixmap

from core.pptx_engine import ParaView, ShapeView, SlideData

_PIXMAPS: Dict[str, QPixmap] = {}
_CHART_CACHE: Dict[Tuple[int, int, int], QImage] = {}


def _pixmap(path: str) -> Optional[QPixmap]:
    if not path:
        return None
    pm = _PIXMAPS.get(path)
    if pm is None:
        pm = QPixmap(path) if os.path.isfile(path) else QPixmap()
        if len(_PIXMAPS) > 300:
            _PIXMAPS.clear()
        _PIXMAPS[path] = pm
    return pm if not pm.isNull() else None


def fit_rect(outer: QRectF, aspect: float) -> QRectF:
    """outer içine aspect (en/boy) oranında ortalanmış dikdörtgen."""
    w, h = outer.width(), outer.height()
    tw, th = w, w / aspect
    if th > h:
        th, tw = h, h * aspect
    return QRectF(outer.left() + (w - tw) / 2, outer.top() + (h - th) / 2, tw, th)


def paint_slide(p: QPainter, outer: QRectF, sd: SlideData, number: int, frame: bool = True) -> QRectF:
    """Slaytı outer içine oranını koruyarak çizer; çizilen alanı döndürür."""
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
    aspect = sd.aspect if sd.shapes else 16 / 9
    rect = fit_rect(outer, aspect)
    p.fillRect(rect, QColor(sd.bg_color or "#FFFFFF"))
    if sd.shapes:
        _paint_from_shapes(p, rect, sd)
    else:
        _paint_layout(p, rect, sd, number)
    if frame:
        p.setPen(QPen(QColor("#CBD5E1"), 1))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(rect)
    return rect


# ---------------------------------------------------------------------------
# Dosyadaki görünüm
# ---------------------------------------------------------------------------


def _role_paragraphs(view: ShapeView, sd: SlideData) -> List[ParaView]:
    """Düzenlenen başlık/içerik metnini özgün kutunun biçimiyle paragraflara böler."""
    if view.role == "title":
        text = sd.title
    elif view.role == "body0":
        text = sd.body
    elif view.role == "body1":
        text = sd.right_body
    else:
        return view.paragraphs
    styles = view.paragraphs or [ParaView(text="")]
    out = []
    for i, line in enumerate(text.split("\n")):
        st = styles[min(i, len(styles) - 1)]
        out.append(ParaView(text=line, size_pt=st.size_pt, bold=st.bold, italic=st.italic, color=st.color,
                            align=st.align, level=st.level, bullet=st.bullet))
    return out


def _paint_from_shapes(p: QPainter, rect: QRectF, sd: SlideData) -> None:
    px_per_pt = rect.height() / max(sd.slide_h_pt, 1.0)
    default_fg = QColor(sd.text_color or "#0F172A")
    for v in sd.shapes:
        r = QRectF(rect.left() + v.x * rect.width(), rect.top() + v.y * rect.height(),
                   v.w * rect.width(), v.h * rect.height())
        if r.width() < 0.5 or r.height() < 0.5:
            if v.kind != "text":
                continue
        p.save()
        if v.rotation:
            c = r.center()
            p.translate(c)
            p.rotate(v.rotation)
            p.translate(-c)
        try:
            if v.kind == "picture":
                pm = _pixmap(v.image_path)
                if pm is not None:
                    p.drawPixmap(r, pm, QRectF(pm.rect()))
            elif v.kind == "chart":
                _paint_chart(p, r, v)
            elif v.kind == "table":
                _paint_table(p, r, v, px_per_pt, default_fg, QColor(sd.accent_color or "#2563EB"))
            else:
                _paint_shape_bg(p, r, v)
                paras = _role_paragraphs(v, sd)
                if paras:
                    _paint_text(p, r, paras, v.anchor, px_per_pt, default_fg)
        finally:
            p.restore()
    if sd.image_path and sd.is_changed():
        pm = _pixmap(sd.image_path)
        if pm is not None:
            box = QRectF(rect.left() + rect.width() * 0.55, rect.top() + rect.height() * 0.25,
                         rect.width() * 0.4, rect.height() * 0.6)
            box = fit_rect(box, pm.width() / max(pm.height(), 1))
            p.drawPixmap(box, pm, QRectF(pm.rect()))


def _paint_shape_bg(p: QPainter, r: QRectF, v: ShapeView) -> None:
    if not v.fill and not v.line:
        return
    p.setBrush(QBrush(QColor(v.fill)) if v.fill else Qt.BrushStyle.NoBrush)
    p.setPen(QPen(QColor(v.line), 1.2) if v.line else Qt.PenStyle.NoPen)
    geom = v.geom or "rect"
    if geom == "ellipse":
        p.drawEllipse(r)
    elif geom in ("roundRect", "round2SameRect", "snipRoundRect"):
        rad = min(r.width(), r.height()) * 0.16
        p.drawRoundedRect(r, rad, rad)
    elif geom in ("line", "straightConnector1"):
        p.setPen(QPen(QColor(v.line or "#64748b"), 1.5))
        p.drawLine(r.topLeft(), r.bottomRight())
    else:
        p.drawRect(r)


def _qt_align(a: str) -> Qt.AlignmentFlag:
    return {
        "ctr": Qt.AlignmentFlag.AlignHCenter,
        "r": Qt.AlignmentFlag.AlignRight,
        "just": Qt.AlignmentFlag.AlignJustify,
        "dist": Qt.AlignmentFlag.AlignJustify,
    }.get(a, Qt.AlignmentFlag.AlignLeft)


def _paint_text(p: QPainter, r: QRectF, paras: List[ParaView], anchor: str, px_per_pt: float,
                default_fg: QColor) -> None:
    inset_x = 7.2 * px_per_pt  # PowerPoint varsayılan iç boşluğu 0,1"
    inset_y = 3.6 * px_per_pt
    box = r.adjusted(inset_x, inset_y, -inset_x, -inset_y)
    if box.width() <= 1:
        box = QRectF(r)
    blocks = []
    total = 0.0
    for pv in paras:
        f = QFont("Calibri")
        f.setPixelSize(max(1, int(round(pv.size_pt * px_per_pt))))
        f.setBold(pv.bold)
        f.setItalic(pv.italic)
        fm = QFontMetricsF(f)
        indent = (pv.level * 0.5 + (0.3 if pv.bullet else 0.0)) * 72 * px_per_pt
        text = pv.text
        width = max(box.width() - indent, 1.0)
        flags = int(_qt_align(pv.align)) | int(Qt.TextFlag.TextWordWrap)
        if text:
            br = fm.boundingRect(QRectF(0, 0, width, 1e6), flags, text)
            hh = max(br.height(), fm.height())
        else:
            hh = fm.height()
        hh *= 1.0
        space = fm.height() * 0.15
        blocks.append((pv, f, fm, indent, width, flags, hh, space))
        total += hh + space
    if anchor == "ctr":
        y = box.top() + (box.height() - total) / 2
    elif anchor == "b":
        y = box.bottom() - total
    else:
        y = box.top()
    for pv, f, fm, indent, width, flags, hh, space in blocks:
        p.setFont(f)
        p.setPen(QColor(pv.color) if pv.color else default_fg)
        if pv.bullet and pv.text:
            bx = box.left() + max(0.0, indent - 0.3 * 72 * px_per_pt)
            p.drawText(QRectF(bx, y, fm.height(), fm.height()), int(Qt.AlignmentFlag.AlignLeft), "•")
        p.drawText(QRectF(box.left() + indent, y, width, hh + 2), flags, pv.text)
        y += hh + space


def _paint_chart(p: QPainter, r: QRectF, v: ShapeView) -> None:
    if v.chart is None:
        return
    from core.chart_engine import render_chart

    dpr = 2
    w, h = max(int(r.width() * dpr), 40), max(int(r.height() * dpr), 30)
    key = (id(v.chart), w, h)
    img = _CHART_CACHE.get(key)
    if img is None:
        img = render_chart(v.chart, w, h, scale=dpr * 0.55 if min(w, h) < 500 else 1.0)
        if len(_CHART_CACHE) > 120:
            _CHART_CACHE.clear()
        _CHART_CACHE[key] = img
    p.drawImage(r, img, QRectF(img.rect()))


def _paint_table(p: QPainter, r: QRectF, v: ShapeView, px_per_pt: float, fg: QColor, accent: QColor) -> None:
    rows = v.table
    if not rows:
        return
    ncols = max(len(x) for x in rows) or 1
    rh = r.height() / len(rows)
    cw = r.width() / ncols
    f = QFont("Calibri")
    f.setPixelSize(max(6, int(min(14 * px_per_pt, rh * 0.45))))
    p.setFont(f)
    for i, row in enumerate(rows):
        for j in range(ncols):
            cell = QRectF(r.left() + j * cw, r.top() + i * rh, cw, rh)
            if i == 0:
                p.fillRect(cell, accent)
            elif i % 2 == 0:
                p.fillRect(cell, QColor(accent.red(), accent.green(), accent.blue(), 28))
            p.setPen(QPen(QColor("#CBD5E1"), 1))
            p.drawRect(cell)
            p.setPen(QColor("#FFFFFF") if i == 0 else fg)
            f.setBold(i == 0)
            p.setFont(f)
            txt = row[j] if j < len(row) else ""
            p.drawText(cell.adjusted(4, 2, -4, -2), int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft
                       | Qt.TextFlag.TextWordWrap), txt)


# ---------------------------------------------------------------------------
# Yeni slaytlar için sade düzen
# ---------------------------------------------------------------------------


def _paint_layout(p: QPainter, rect: QRectF, sd: SlideData, number: int) -> None:
    ox, oy, target_w, target_h = rect.left(), rect.top(), rect.width(), rect.height()
    fg = QColor(sd.text_color or "#0F172A")
    accent = QColor(sd.accent_color or "#2563EB")
    scale = target_w / 960.0
    bar_h = max(3.0, 12.0 * scale)
    p.fillRect(QRectF(ox, oy, target_w, bar_h), accent)
    pad_x = 56.0 * scale
    pad_y = 40.0 * scale

    def font(px: float, bold: bool = False) -> QFont:
        f = QFont("Calibri")
        f.setPixelSize(max(4, int(px)))
        f.setBold(bold)
        return f

    if sd.layout == "title":
        p.setFont(font(46 * scale, True))
        p.setPen(fg)
        p.drawText(QRectF(ox + pad_x, oy + target_h * 0.28, target_w - 2 * pad_x, target_h * 0.26),
                   int(Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap), sd.title)
        p.setFont(font(24 * scale))
        p.setPen(accent)
        p.drawText(QRectF(ox + pad_x * 1.5, oy + target_h * 0.56, target_w - 3 * pad_x, target_h * 0.22),
                   int(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap), sd.body)
    else:
        p.setFont(font(32 * scale, True))
        p.setPen(accent)
        p.drawText(QRectF(ox + pad_x, oy + pad_y, target_w - 2 * pad_x, 64 * scale),
                   int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextWordWrap), sd.title)
        body_top = oy + pad_y + 74 * scale
        body_h = target_h - (pad_y + 115 * scale)
        p.setFont(font(20 * scale))
        p.setPen(fg)
        flags = int(Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap)
        pm = _pixmap(sd.image_path)
        if sd.layout == "two_col":
            col_w = (target_w - 2 * pad_x - 28 * scale) / 2
            p.drawText(QRectF(ox + pad_x, body_top, col_w, body_h), flags, sd.body)
            p.drawText(QRectF(ox + pad_x + col_w + 28 * scale, body_top, col_w, body_h), flags, sd.right_body)
        elif pm is not None:
            left_w = (target_w - 2 * pad_x) * 0.54
            p.drawText(QRectF(ox + pad_x, body_top, left_w, body_h), flags, sd.body)
            box = QRectF(ox + pad_x + left_w + 24 * scale, body_top, (target_w - 2 * pad_x) * 0.43, body_h)
            p.drawPixmap(fit_rect(box, pm.width() / max(pm.height(), 1)), pm, QRectF(pm.rect()))
        else:
            p.drawText(QRectF(ox + pad_x, body_top, target_w - 2 * pad_x, body_h), flags, sd.body)
    p.setFont(font(14 * scale))
    p.setPen(accent)
    p.drawText(QRectF(ox + target_w - 64 * scale, oy + target_h - 32 * scale, 48 * scale, 22 * scale),
               int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter), str(number))


def slide_thumbnail(sd: SlideData, number: int, width: int = 176) -> QPixmap:
    """Slayt listesi için küçük resim."""
    aspect = sd.aspect if sd.shapes else 16 / 9
    height = int(width / aspect)
    img = QImage(width * 2, height * 2, QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(QColor(0, 0, 0, 0))
    p = QPainter(img)
    paint_slide(p, QRectF(0, 0, width * 2, height * 2), sd, number, frame=True)
    p.end()
    pm = QPixmap.fromImage(img)
    pm.setDevicePixelRatio(2.0)
    return pm


__all__ = ["paint_slide", "slide_thumbnail", "fit_rect"]
