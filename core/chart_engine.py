"""EFOS-Ofis grafik motoru: Office grafik parçalarını (chartN.xml) okur ve çizer.

Word, Excel ve PowerPoint grafikleri aynı DrawingML biçimini (``c:chartSpace``)
kullanır. Bu modül grafiği platformdan bağımsız bir veri modeline çevirir
(``ChartModel``) ve Qt ile resim olarak çizer (``render_chart``). Grafikler
salt okunurdur: dosyadaki grafik parçasına hiç dokunulmaz, yalnızca gösterilir.

Desteklenen türler: sütun/çubuk (kümelenmiş, yığılmış, %100 yığılmış), çizgi,
alan, pasta ve halka (3B türler düz çizilir). Desteklenmeyen türlerde (dağılım,
radar, baloncuk, yeni Office 2016 grafikleri) grafiğin adı ve türü yazan bir yer
tutucu çizilir; dosyada hazır önizleme resmi varsa arayüz onu kullanır.

Grafik verisi normalde grafiğin içindeki önbellekte (``c:numCache``/``c:strCache``)
durur. Önbellek boşsa (bazı araçlar yazmaz) ``resolver`` ile ``c:f`` içindeki
hücre aralığından (``Sayfa1!$B$2:$B$6``) okunur.
"""

from __future__ import annotations

import colorsys
import datetime as _dt
import math
import re
import zipfile
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CHART_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
CHARTEX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"

_C = "{%s}" % C_NS
_A = "{%s}" % A_NS

# Office 2013+ varsayılan tema vurgu renkleri (tema okunamazsa)
DEFAULT_ACCENTS = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]

# ref -> hücre değerleri (satır satır düzleştirilmiş)
Resolver = Callable[[str], Optional[List[object]]]

_SUPPORTED = {
    "barChart": "bar",
    "bar3DChart": "bar",
    "lineChart": "line",
    "line3DChart": "line",
    "stockChart": "line",
    "areaChart": "area",
    "area3DChart": "area",
    "pieChart": "pie",
    "pie3DChart": "pie",
    "ofPieChart": "pie",
    "doughnutChart": "doughnut",
}
_UNSUPPORTED_NAMES = {
    "scatterChart": "dağılım",
    "bubbleChart": "baloncuk",
    "radarChart": "radar",
    "surfaceChart": "yüzey",
    "surface3DChart": "yüzey",
}


@dataclass
class ChartSeries:
    name: str
    values: List[Optional[float]]
    color: Optional[str] = None  # "RRGGBB"
    point_colors: Dict[int, str] = field(default_factory=dict)
    show_value: bool = False  # veri etiketi: değer
    show_percent: bool = False  # veri etiketi: yüzde (pasta/halka)
    marker: bool = True  # çizgi grafiğinde nokta işareti


@dataclass
class ChartGroup:
    """plotArea içindeki tek bir grafik türü (kombo grafiklerde birden çok olur)."""

    kind: str  # "bar", "line", "area", "pie", "doughnut"
    series: List[ChartSeries] = field(default_factory=list)
    horizontal: bool = False  # çubuk (yatay) mı, sütun (dikey) mu
    grouping: str = "clustered"  # clustered | stacked | percentStacked | standard
    gap_width: int = 150
    overlap: int = 0
    hole_size: int = 50
    vary_colors: bool = False
    markers: bool = True


@dataclass
class ChartModel:
    kind: str  # ilk grubun türü ya da "unsupported"
    title: str = ""
    categories: List[str] = field(default_factory=list)
    groups: List[ChartGroup] = field(default_factory=list)
    legend_pos: Optional[str] = "r"  # r, l, t, b, tr ya da None (lejant yok)
    unsupported_name: str = ""
    value_format: str = ""  # ilk serinin sayı biçimi (formatCode)
    accents: List[str] = field(default_factory=lambda: list(DEFAULT_ACCENTS))

    @property
    def series(self) -> List[ChartSeries]:
        return [s for g in self.groups for s in g.series]

    @property
    def supported(self) -> bool:
        return self.kind != "unsupported"

    def type_label(self) -> str:
        if not self.supported:
            return self.unsupported_name or "bilinmeyen tür"
        g = self.groups[0]
        names = {
            "bar": "çubuk" if g.horizontal else "sütun",
            "line": "çizgi",
            "area": "alan",
            "pie": "pasta",
            "doughnut": "halka",
        }
        label = names.get(g.kind, g.kind)
        if g.grouping == "stacked" and g.kind in ("bar", "area"):
            label = "yığılmış " + label
        elif g.grouping == "percentStacked" and g.kind in ("bar", "area"):
            label = "%100 yığılmış " + label
        if len(self.groups) > 1:
            label += " + " + " + ".join(names.get(x.kind, x.kind) for x in self.groups[1:])
        return label


# ---------------------------------------------------------------------------
# Renkler
# ---------------------------------------------------------------------------


def theme_accents_from_xml(theme_xml: bytes) -> List[str]:
    """Tema XML'inden accent1..accent6 renklerini okur."""
    try:
        root = ET.fromstring(theme_xml)
    except ET.ParseError:
        return list(DEFAULT_ACCENTS)
    scheme = root.find(".//" + _A + "clrScheme")
    if scheme is None:
        return list(DEFAULT_ACCENTS)
    out: List[str] = []
    for i in range(1, 7):
        el = scheme.find(_A + f"accent{i}")
        val = None
        if el is not None:
            srgb = el.find(_A + "srgbClr")
            sys_clr = el.find(_A + "sysClr")
            if srgb is not None:
                val = srgb.get("val")
            elif sys_clr is not None:
                val = sys_clr.get("lastClr")
        out.append((val or DEFAULT_ACCENTS[i - 1]).upper())
    return out


def theme_accents_from_zip(zf: zipfile.ZipFile, prefix: str = "") -> List[str]:
    """Paketteki ilk tema parçasının vurgu renklerini döndürür."""
    names = zf.namelist()
    for cand in (f"{prefix}theme/theme1.xml",):
        if cand in names:
            return theme_accents_from_xml(zf.read(cand))
    for n in sorted(names):
        if re.match(r"^(xl|ppt|word)/theme/theme\d+\.xml$", n):
            return theme_accents_from_xml(zf.read(n))
    return list(DEFAULT_ACCENTS)


def _apply_lum(hex_color: str, el: ET.Element) -> str:
    """a:lumMod / a:lumOff / a:shade / a:tint değiştiricilerini uygular."""
    try:
        r, g, b = (int(hex_color[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
    except ValueError:
        return hex_color
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    for mod in el:
        tag = mod.tag.split("}")[-1]
        try:
            v = int(mod.get("val", "100000")) / 100000.0
        except ValueError:
            continue
        if tag == "lumMod":
            l *= v
        elif tag == "lumOff":
            l += v
        elif tag == "shade":
            l *= v
        elif tag == "tint":
            l = l + (1 - l) * (1 - v)
    l = max(0.0, min(1.0, l))
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))


def _color_from(el: Optional[ET.Element], accents: Sequence[str]) -> Optional[str]:
    """Bir a:solidFill (ya da renk öğesini içeren) düğümden RRGGBB döndürür."""
    if el is None:
        return None
    for child in el.iter():
        tag = child.tag.split("}")[-1]
        if tag == "srgbClr" and child.get("val"):
            return _apply_lum(child.get("val").upper(), child)
        if tag == "schemeClr" and child.get("val"):
            name = child.get("val")
            base = None
            if name.startswith("accent") and name[6:].isdigit():
                idx = int(name[6:]) - 1
                if 0 <= idx < len(accents):
                    base = accents[idx]
            elif name in ("tx1", "dk1"):
                base = "000000"
            elif name in ("bg1", "lt1"):
                base = "FFFFFF"
            elif name in ("tx2", "dk2"):
                base = "44546A"
            elif name in ("bg2", "lt2"):
                base = "E7E6E6"
            if base:
                return _apply_lum(base, child)
        if tag == "sysClr" and child.get("lastClr"):
            return child.get("lastClr").upper()
        if tag == "prstClr" and child.get("val"):
            return {"black": "000000", "white": "FFFFFF", "red": "FF0000", "blue": "0000FF",
                    "green": "008000", "yellow": "FFFF00"}.get(child.get("val"))
    return None


def _fill_color(sppr: Optional[ET.Element], accents: Sequence[str], prefer_line: bool = False) -> Optional[str]:
    if sppr is None:
        return None
    order = [_A + "ln", None] if prefer_line else [None, _A + "ln"]
    for where in order:
        base = sppr.find(where) if where else sppr
        if base is None:
            continue
        if base.find(_A + "noFill") is not None and where is None and not prefer_line:
            continue
        fill = base.find(_A + "solidFill")
        if fill is not None:
            col = _color_from(fill, accents)
            if col:
                return col
        grad = base.find(_A + "gradFill")
        if grad is not None:
            col = _color_from(grad, accents)
            if col:
                return col
    return None


def series_default_color(index: int, accents: Sequence[str]) -> str:
    """Office'in seri rengi sırası: accent1..6, sonra daha koyu/açık tonları."""
    accents = list(accents) or DEFAULT_ACCENTS
    base = accents[index % len(accents)]
    cycle = index // len(accents)
    if cycle == 0:
        return base
    # 2. tur: %60 koyu, 3. tur: %80 + %20 açık (Office'in sırası)
    fake = ET.Element("x")
    mod = ET.SubElement(fake, _A + "lumMod")
    mod.set("val", "60000" if cycle % 2 else "80000")
    if cycle % 2 == 0:
        ET.SubElement(fake, _A + "lumOff").set("val", "20000")
    return _apply_lum(base, fake)


# ---------------------------------------------------------------------------
# Ayrıştırma
# ---------------------------------------------------------------------------


def _val(el: Optional[ET.Element], child: str, default: Optional[str] = None) -> Optional[str]:
    if el is None:
        return default
    c = el.find(_C + child)
    if c is None:
        return default
    return c.get("val", default)


def _cache_points(cache: Optional[ET.Element]) -> Tuple[List[Optional[str]], str]:
    if cache is None:
        return [], ""
    count_el = cache.find(_C + "ptCount")
    try:
        count = int(count_el.get("val")) if count_el is not None else 0
    except (TypeError, ValueError):
        count = 0
    pts: Dict[int, str] = {}
    for pt in cache.findall(_C + "pt"):
        try:
            idx = int(pt.get("idx", "0"))
        except ValueError:
            continue
        v = pt.find(_C + "v")
        pts[idx] = v.text if v is not None and v.text is not None else ""
    n = max(count, (max(pts) + 1) if pts else 0)
    fmt_el = cache.find(_C + "formatCode")
    fmt = fmt_el.text if fmt_el is not None and fmt_el.text else ""
    return [pts.get(i) for i in range(n)], fmt


def _to_float(v: object) -> Optional[float]:
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        try:
            from core.formula_engine import to_number

            return to_number(str(v))
        except Exception:
            return None


def _looks_like_date_format(fmt: str) -> bool:
    f = re.sub(r'"[^"]*"|\[[^\]]*\]', "", fmt.lower())
    return bool(f) and ("d" in f or "y" in f) and "general" not in f


def _serial_to_text(v: float) -> str:
    try:
        d = _dt.date(1899, 12, 30) + _dt.timedelta(days=int(v))
        return d.strftime("%d.%m.%Y")
    except (OverflowError, ValueError):
        return str(v)


def _fmt_category(raw: Optional[str], fmt: str) -> str:
    if raw is None:
        return ""
    if fmt and _looks_like_date_format(fmt):
        f = _to_float(raw)
        if f is not None:
            return _serial_to_text(f)
    f = _to_float(raw)
    if f is not None and re.fullmatch(r"-?\d+(\.\d+)?(E[+-]?\d+)?", raw.strip(), re.I):
        # "Genel" biçim binlik ayırıcı kullanmaz (2024 yılı "2.024" olmamalı)
        return format_number(f, grouping="#,#" in (fmt or ""))
    return raw


def _ref_points(ref_el: Optional[ET.Element], resolver: Optional[Resolver]) -> Tuple[List[Optional[str]], str]:
    """strRef/numRef/multiLvlStrRef/strLit/numLit düğümünden değer listesi."""
    if ref_el is None:
        return [], ""
    if resolver is not None and getattr(resolver, "prefer", False):
        # Canlı tablo (Excel düzenleyicisi): önbellek yerine güncel hücre değerleri
        f_el = ref_el.find(_C + "f")
        if f_el is not None and f_el.text:
            try:
                vals = resolver(f_el.text.strip())
            except Exception:
                vals = None
            if vals is not None:
                cache = ref_el.find(_C + "numCache")
                if cache is None:
                    cache = ref_el.find(_C + "strCache")
                _pts, fmt = _cache_points(cache)
                return [None if v is None or v == "" else _plain(v) for v in vals], fmt
    tag = ref_el.tag.split("}")[-1]
    if tag in ("strLit", "numLit"):
        return _cache_points(ref_el)
    cache = None
    for cname in ("numCache", "strCache"):
        cache = ref_el.find(_C + cname)
        if cache is not None:
            break
    if tag == "multiLvlStrRef":
        mcache = ref_el.find(_C + "multiLvlStrCache")
        if mcache is not None:
            lvl = mcache.find(_C + "lvl")
            if lvl is not None:
                pts, _ = _cache_points(lvl)
                count_el = mcache.find(_C + "ptCount")
                try:
                    n = int(count_el.get("val")) if count_el is not None else len(pts)
                except (TypeError, ValueError):
                    n = len(pts)
                pts = pts + [None] * max(0, n - len(pts))
                if any(p for p in pts):
                    return pts, ""
    pts, fmt = _cache_points(cache)
    if (not pts or all(p in (None, "") for p in pts)) and resolver is not None:
        f_el = ref_el.find(_C + "f")
        if f_el is not None and f_el.text:
            try:
                vals = resolver(f_el.text.strip())
            except Exception:
                vals = None
            if vals:
                return [None if v is None else _plain(v) for v in vals], fmt
    return pts, fmt


def _plain(v: object) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (_dt.datetime, _dt.date)):
        return v.strftime("%d.%m.%Y")
    return str(v)


def _series_name(ser: ET.Element, idx: int, resolver: Optional[Resolver]) -> str:
    tx = ser.find(_C + "tx")
    if tx is not None:
        v = tx.find(_C + "v")
        if v is not None and v.text:
            return v.text
        pts, _ = _ref_points(tx.find(_C + "strRef"), resolver)
        name = " ".join(p for p in pts if p)
        if name:
            return name
    return f"Seri {idx + 1}"


def _dlbl_flags(dl: Optional[ET.Element], default: Tuple[bool, bool]) -> Tuple[bool, bool]:
    """c:dLbls içindeki showVal / showPercent ayarları (yoksa üst düzeydeki)."""
    if dl is None:
        return default
    if _val(dl, "delete", "0") in ("1", "true"):
        return (False, False)
    sv = _val(dl, "showVal")
    sp = _val(dl, "showPercent")
    return (
        default[0] if sv is None else sv in ("1", "true"),
        default[1] if sp is None else sp in ("1", "true"),
    )


def _rich_text(el: Optional[ET.Element]) -> str:
    if el is None:
        return ""
    paras = []
    for p in el.iter(_A + "p"):
        paras.append("".join(t.text or "" for t in p.iter(_A + "t")))
    text = " ".join(x for x in paras if x).strip()
    if text:
        return text
    return "".join(t.text or "" for t in el.iter(_A + "t")).strip()


def parse_chart_xml(
    xml_bytes: bytes,
    accents: Optional[Sequence[str]] = None,
    resolver: Optional[Resolver] = None,
) -> ChartModel:
    """chartN.xml içeriğini ChartModel'e çevirir. Hata vermez; çözülemeyen grafik
    ``kind="unsupported"`` olarak döner."""
    accents = list(accents or DEFAULT_ACCENTS)
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return ChartModel(kind="unsupported", unsupported_name="okunamayan grafik")
    if root.tag.startswith("{%s}" % CHARTEX_NS):
        title = "".join(t.text or "" for t in root.iter(_A + "t")).strip()
        kind = ""
        for el in root.iter("{%s}series" % CHARTEX_NS):
            kind = el.get("layoutId", "")
            break
        names = {"waterfall": "şelale", "treemap": "ağaç haritası", "sunburst": "güneş patlaması",
                 "funnel": "huni", "boxWhisker": "kutu", "clusteredColumn": "histogram",
                 "paretoLine": "pareto", "regionMap": "harita"}
        return ChartModel(kind="unsupported", title=title, unsupported_name=names.get(kind, "Office 2016 grafiği"))

    chart = root.find(_C + "chart")
    if chart is None:
        return ChartModel(kind="unsupported", unsupported_name="boş grafik")
    plot = chart.find(_C + "plotArea")
    model = ChartModel(kind="unsupported", accents=accents)

    # Başlık
    title_el = chart.find(_C + "title")
    auto_deleted = _val(chart, "autoTitleDeleted", "0") in ("1", "true")
    if title_el is not None:
        model.title = _rich_text(title_el.find(_C + "tx"))
        if not model.title:
            str_ref = title_el.find(".//" + _C + "strRef")
            if str_ref is not None:
                pts, _ = _ref_points(str_ref, resolver)
                model.title = " ".join(p for p in pts if p)

    # Lejant
    legend = chart.find(_C + "legend")
    model.legend_pos = _val(legend, "legendPos", "r") if legend is not None else None

    if plot is None:
        return model

    cat_fmt = ""
    unsupported_seen = ""
    for grp_el in plot:
        tag = grp_el.tag.split("}")[-1]
        if tag in _UNSUPPORTED_NAMES:
            unsupported_seen = unsupported_seen or _UNSUPPORTED_NAMES[tag]
            continue
        if tag not in _SUPPORTED:
            continue
        kind = _SUPPORTED[tag]
        group = ChartGroup(kind=kind)
        group.horizontal = _val(grp_el, "barDir", "col") == "bar"
        group.grouping = _val(grp_el, "grouping", "clustered" if kind == "bar" else "standard") or "standard"
        try:
            group.gap_width = int(_val(grp_el, "gapWidth", "150") or 150)
            group.overlap = int(_val(grp_el, "overlap", "0") or 0)
            group.hole_size = int(_val(grp_el, "holeSize", "50") or 50)
        except ValueError:
            pass
        group.vary_colors = _val(grp_el, "varyColors", "0") in ("1", "true")
        marker_el = grp_el.find(_C + "marker")
        group.markers = not (marker_el is not None and marker_el.get("val") in ("0", "false"))

        sers = grp_el.findall(_C + "ser")
        g_lbl = _dlbl_flags(grp_el.find(_C + "dLbls"), (False, False))

        def _order(s: ET.Element) -> int:
            try:
                return int(_val(s, "order", "0") or 0)
            except ValueError:
                return 0

        for ser in sorted(sers, key=_order):
            try:
                idx = int(_val(ser, "idx", str(len(model.series))) or 0)
            except ValueError:
                idx = len(model.series)
            name = _series_name(ser, idx, resolver)
            val_el = ser.find(_C + "val")
            vpts: List[Optional[str]] = []
            vfmt = ""
            if val_el is not None and len(val_el):
                vpts, vfmt = _ref_points(val_el[0], resolver)
            values = [_to_float(v) for v in vpts]
            if not model.value_format and vfmt:
                model.value_format = vfmt
            cat_el = ser.find(_C + "cat")
            if cat_el is not None and len(cat_el) and not model.categories:
                cpts, cat_fmt = _ref_points(cat_el[0], resolver)
                model.categories = [_fmt_category(c, cat_fmt) for c in cpts]
            sppr = ser.find(_C + "spPr")
            color = _fill_color(sppr, accents, prefer_line=kind == "line")
            if kind == "line" and color is None:
                mk = ser.find(_C + "marker")
                if mk is not None:
                    color = _fill_color(mk.find(_C + "spPr"), accents)
            if color is None:
                color = series_default_color(idx, accents)
            s = ChartSeries(name=name, values=values, color=color)
            s.show_value, s.show_percent = _dlbl_flags(ser.find(_C + "dLbls"), g_lbl)
            mk = ser.find(_C + "marker")
            if mk is not None and _val(mk, "symbol") == "none":
                s.marker = False
            for dpt in ser.findall(_C + "dPt"):
                try:
                    pidx = int(_val(dpt, "idx", "0") or 0)
                except ValueError:
                    continue
                pc = _fill_color(dpt.find(_C + "spPr"), accents)
                if pc:
                    s.point_colors[pidx] = pc
            group.series.append(s)
        if group.series:
            model.groups.append(group)

    if model.groups:
        model.kind = model.groups[0].kind
        # Pasta/halka başka türlerle birleştirilemez: yalnızca ilki çizilir
        if model.kind in ("pie", "doughnut"):
            model.groups = model.groups[:1]
        else:
            model.groups = [g for g in model.groups if g.kind not in ("pie", "doughnut")]
        n = max((len(s.values) for s in model.series), default=0)
        if len(model.categories) < n:
            model.categories += [str(i + 1) for i in range(len(model.categories), n)]
        # Tek serili grafikte başlık yoksa Office seri adını başlık yapar
        atd = chart.find(_C + "autoTitleDeleted")
        if (not model.title and len(model.series) == 1 and not auto_deleted
                and (title_el is not None or atd is not None)):
            model.title = model.series[0].name
    else:
        model.kind = "unsupported"
        model.unsupported_name = unsupported_seen or "bilinmeyen tür"
    return model


# ---------------------------------------------------------------------------
# Hücre aralığı çözümleyicileri (önbellek boşsa)
# ---------------------------------------------------------------------------

_REF_RE = re.compile(r"^(?:\(?)(?:'((?:[^']|'')+)'|([^!']+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?\)?$")


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def parse_ref(ref: str) -> Optional[Tuple[str, int, int, int, int]]:
    """'Sayfa 1'!$B$2:$B$6 -> (sayfa, satır1, sütun1, satır2, sütun2) (1 tabanlı)."""
    m = _REF_RE.match(ref.strip())
    if not m:
        return None
    sheet = (m.group(1) or m.group(2) or "").replace("''", "'")
    c1, r1 = _col_index(m.group(3)), int(m.group(4))
    c2 = _col_index(m.group(5)) if m.group(5) else c1
    r2 = int(m.group(6)) if m.group(6) else r1
    return sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def cell_resolver(get_value: Callable[[str, int, int], object], prefer: bool = False) -> Resolver:
    """get_value(sayfa, satır, sütun) (1 tabanlı) fonksiyonundan çözümleyici kurar.

    prefer=True: grafik önbelleği dolu olsa bile hücre değerleri kullanılır
    (düzenlenen tablodaki değişiklikler grafiğe anında yansısın diye)."""

    def _resolve(ref: str) -> Optional[List[object]]:
        parsed = parse_ref(ref)
        if parsed is None:
            return None
        sheet, r1, c1, r2, c2 = parsed
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 20000:
            return None
        out: List[object] = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                out.append(get_value(sheet, r, c))
        return out

    _resolve.prefer = prefer  # type: ignore[attr-defined]
    return _resolve


def workbook_resolver(xlsx_source) -> Optional[Resolver]:
    """Bir .xlsx (yol ya da bayt) dosyasının hesaplanmış değerlerinden çözümleyici."""
    try:
        import io

        import openpyxl

        src = io.BytesIO(xlsx_source) if isinstance(xlsx_source, (bytes, bytearray)) else xlsx_source
        wb = openpyxl.load_workbook(src, data_only=True, read_only=False)
    except Exception:
        return None

    def _get(sheet: str, r: int, c: int) -> object:
        ws = wb[sheet] if sheet in wb.sheetnames else None
        if ws is None:
            low = {n.lower(): n for n in wb.sheetnames}
            if sheet.lower() in low:
                ws = wb[low[sheet.lower()]]
        if ws is None:
            return None
        return ws.cell(row=r, column=c).value

    return cell_resolver(_get)


# ---------------------------------------------------------------------------
# Paketlerden grafik bulma
# ---------------------------------------------------------------------------


def _rels_path(part_path: str) -> str:
    d, _, base = part_path.rpartition("/")
    return f"{d}/_rels/{base}.rels" if d else f"_rels/{base}.rels"


def _resolve_target(part_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    parts = part_path.split("/")[:-1]
    for seg in target.split("/"):
        if seg == "..":
            if parts:
                parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def read_rels(zf: zipfile.ZipFile, part_path: str) -> Dict[str, Tuple[str, str]]:
    """Bir parçanın ilişkileri: rId -> (tür, hedef yol)."""
    rp = _rels_path(part_path)
    try:
        root = ET.fromstring(zf.read(rp))
    except (KeyError, ET.ParseError):
        return {}
    out: Dict[str, Tuple[str, str]] = {}
    for rel in root:
        rid = rel.get("Id")
        if not rid or rel.get("TargetMode") == "External":
            continue
        out[rid] = (rel.get("Type", ""), _resolve_target(part_path, rel.get("Target", "")))
    return out


def load_chart_from_package(
    zf: zipfile.ZipFile,
    chart_path: str,
    accents: Optional[Sequence[str]] = None,
    resolver: Optional[Resolver] = None,
) -> ChartModel:
    """Paketteki bir grafik parçasını okur; önbellek boşsa gömülü çalışma kitabını dener."""
    try:
        xml = zf.read(chart_path)
    except KeyError:
        return ChartModel(kind="unsupported", unsupported_name="eksik grafik parçası")
    if accents is None:
        accents = theme_accents_from_zip(zf)
    lazy: Dict[str, Optional[Resolver]] = {}

    def _fallback(ref: str):
        if resolver is not None:
            res = resolver(ref)
            if res:
                return res
        if "r" not in lazy:
            lazy["r"] = None
            for _rid, (rtype, target) in read_rels(zf, chart_path).items():
                if rtype.endswith("/package") and target.lower().endswith((".xlsx", ".xlsm")):
                    try:
                        lazy["r"] = workbook_resolver(zf.read(target))
                    except KeyError:
                        pass
                    break
        r = lazy["r"]
        return r(ref) if r else None

    _fallback.prefer = bool(getattr(resolver, "prefer", False))  # type: ignore[attr-defined]
    return parse_chart_xml(xml, accents=accents, resolver=_fallback)


# ---------------------------------------------------------------------------
# Sayı biçimi
# ---------------------------------------------------------------------------


def format_number(v: float, decimals: Optional[int] = None, percent: bool = False, grouping: bool = True) -> str:
    """Türkçe sayı yazımı: 1.234,5 ve %40 (grouping=False: binlik ayırıcı yok)."""
    if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))):
        return ""
    if percent:
        x = v * 100
        d = 0 if abs(x - round(x)) < 1e-9 else 1
        return "%" + format_number(round(x, d), d)
    if decimals is None:
        if abs(v - round(v)) < 1e-9:
            decimals = 0
        elif abs(v) >= 100:
            decimals = 1
        else:
            decimals = 2
    s = f"{abs(v):,.{decimals}f}" if grouping else f"{abs(v):.{decimals}f}"
    s = s.replace(",", "\x00").replace(".", ",").replace("\x00", ".")
    if decimals and "," in s:
        s = s.rstrip("0").rstrip(",")
    return ("-" if v < 0 and s.strip("0,.") else "") + s


def nice_ticks(lo: float, hi: float, target: int = 5) -> List[float]:
    if lo == hi:
        hi = lo + (abs(lo) or 1)
    span = hi - lo
    raw = span / max(target, 1)
    mag = 10 ** math.floor(math.log10(raw))
    step = mag
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            step = m * mag
            break
    start = math.floor(lo / step) * step
    end = math.ceil(hi / step) * step
    ticks = []
    x = start
    while x <= end + step * 1e-9 and len(ticks) < 50:
        ticks.append(round(x, 10))
        x += step
    return ticks


# ---------------------------------------------------------------------------
# Çizim (Qt)
# ---------------------------------------------------------------------------


def render_chart(model: ChartModel, width: int, height: int, dark: bool = False, scale: float = 1.0):
    """Grafiği QImage olarak çizer (QGuiApplication gerekir)."""
    from PyQt6.QtCore import QRectF, Qt
    from PyQt6.QtGui import QColor, QFont, QFontMetricsF, QImage, QPainter

    width = max(int(width), 40)
    height = max(int(height), 30)
    img = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
    bg = QColor("#1f2430" if dark else "#ffffff")
    fg = QColor("#e5e7eb" if dark else "#334155")
    grid = QColor("#3b4252" if dark else "#e2e8f0")
    img.fill(bg)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)

    base_px = max(8.0, min(width, height) / 30.0) * scale
    font = QFont("Segoe UI")
    font.setPixelSize(int(base_px))
    title_font = QFont(font)
    title_font.setPixelSize(int(base_px * 1.35))
    title_font.setBold(True)
    p.setFont(font)
    fm = QFontMetricsF(font)

    rect = QRectF(0, 0, width, height).adjusted(8, 8, -8, -8)

    try:
        if model.title:
            p.setFont(title_font)
            p.setPen(fg)
            tfm = QFontMetricsF(title_font)
            th = tfm.height() * 1.3
            p.drawText(QRectF(rect.left(), rect.top(), rect.width(), th), Qt.AlignmentFlag.AlignCenter,
                       tfm.elidedText(model.title, Qt.TextElideMode.ElideRight, rect.width()))
            rect.setTop(rect.top() + th)
            p.setFont(font)

        if not model.supported:
            _draw_placeholder(p, rect, model, fg, grid, font)
            return img

        # Lejant girdileri
        if model.kind in ("pie", "doughnut"):
            s0 = model.groups[0].series[0]
            entries = [(model.categories[i] if i < len(model.categories) else str(i + 1),
                        _point_color(model, s0, i)) for i in range(len(s0.values))]
        else:
            entries = [(s.name, s.color or "4472C4") for s in model.series]
        rect = _draw_legend(p, rect, model.legend_pos, entries, fm, fg)

        if model.kind in ("pie", "doughnut"):
            _draw_pie(p, rect, model, fg, bg, font)
        else:
            _draw_axes_chart(p, rect, model, fg, grid, font)
    finally:
        p.end()
    return img


def _qcolor(hex_color: str):
    from PyQt6.QtGui import QColor

    return QColor("#" + (hex_color or "4472C4"))


def _point_color(model: ChartModel, s: ChartSeries, i: int) -> str:
    if i in s.point_colors:
        return s.point_colors[i]
    g = model.groups[0]
    if g.kind in ("pie", "doughnut") or g.vary_colors:
        # Pasta dilimleri tema vurgu renklerini sırayla kullanır
        return series_default_color(i, model.accents)
    return s.color or "4472C4"


def _draw_placeholder(p, rect, model: ChartModel, fg, grid, font) -> None:
    from PyQt6.QtCore import QRectF, Qt
    from PyQt6.QtGui import QPen

    pen = QPen(grid)
    pen.setWidthF(1.5)
    pen.setStyle(Qt.PenStyle.DashLine)
    p.setPen(pen)
    r = QRectF(rect).adjusted(4, 4, -4, -4)
    p.drawRoundedRect(r, 8, 8)
    p.setPen(fg)
    p.drawText(r, Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap,
               f"Grafik ({model.unsupported_name or 'bilinmeyen tür'})\nBu grafik türü henüz çizilemiyor;\ndosyada korunuyor.")


def _draw_legend(p, rect, pos, entries, fm, fg):
    from PyQt6.QtCore import QRectF, Qt

    if not pos or not entries:
        return rect
    sw = fm.height() * 0.7
    pad = fm.height() * 0.4
    if pos in ("r", "l", "tr"):
        # +6: Windows yazı tipi yuvarlamasında metnin "İstan…" diye kısalmaması için pay
        max_w = min(rect.width() * 0.38, max(fm.horizontalAdvance(t) for t, _ in entries) + sw + pad * 3 + 6)
        lh = fm.height() * 1.25
        total_h = lh * len(entries)
        x = rect.right() - max_w if pos != "l" else rect.left()
        y = rect.top() + max(0.0, (rect.height() - total_h) / 2) if pos != "tr" else rect.top()
        for text, col in entries:
            if y + lh > rect.bottom() + 1:
                break
            p.fillRect(QRectF(x + pad, y + (lh - sw) / 2, sw, sw), _qcolor(col))
            p.setPen(fg)
            p.drawText(QRectF(x + pad * 2 + sw, y, max_w - sw - pad * 3, lh),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                       fm.elidedText(text, Qt.TextElideMode.ElideRight, max_w - sw - pad * 3))
            y += lh
        if pos == "l":
            return QRectF(rect.left() + max_w, rect.top(), rect.width() - max_w, rect.height())
        return QRectF(rect.left(), rect.top(), rect.width() - max_w, rect.height())
    # üst / alt: satırlara sar
    lh = fm.height() * 1.3
    items = []
    for text, col in entries:
        tw = min(fm.horizontalAdvance(text) + 6, rect.width() * 0.6)
        items.append((text, col, sw + pad + tw + pad * 2))
    lines: List[List[Tuple[str, str, float]]] = [[]]
    cur = 0.0
    for it in items:
        if lines[-1] and cur + it[2] > rect.width():
            lines.append([])
            cur = 0.0
        lines[-1].append(it)
        cur += it[2]
    lines = lines[:3]
    total_h = lh * len(lines)
    y = rect.bottom() - total_h if pos == "b" else rect.top()
    for line in lines:
        lw = sum(i[2] for i in line)
        x = rect.left() + (rect.width() - lw) / 2
        for text, col, w in line:
            p.fillRect(QRectF(x, y + (lh - sw) / 2, sw, sw), _qcolor(col))
            p.setPen(fg)
            p.drawText(QRectF(x + sw + pad, y, w - sw - pad, lh), Qt.AlignmentFlag.AlignVCenter,
                       fm.elidedText(text, Qt.TextElideMode.ElideRight, w - sw - pad * 2))
            x += w
        y += lh
    if pos == "b":
        return QRectF(rect.left(), rect.top(), rect.width(), rect.height() - total_h - 4)
    return QRectF(rect.left(), rect.top() + total_h + 4, rect.width(), rect.height() - total_h - 4)


def _draw_pie(p, rect, model: ChartModel, fg, bg, font) -> None:
    from PyQt6.QtCore import QPointF, QRectF, Qt
    from PyQt6.QtGui import QBrush, QColor, QFontMetricsF, QPainterPath, QPen

    g = model.groups[0]
    s = g.series[0]
    vals = [max(0.0, v or 0.0) for v in s.values]
    total = sum(vals)
    side = min(rect.width(), rect.height()) * 0.92
    if side <= 4:
        return
    circle = QRectF(rect.center().x() - side / 2, rect.center().y() - side / 2, side, side)
    if total <= 0:
        p.setPen(QPen(fg))
        p.drawEllipse(circle)
        return
    start = 90.0  # Office ilk dilimi saat 12'den başlatır, saat yönünde ilerler
    hole = (g.hole_size / 100.0) if g.kind == "doughnut" else 0.0
    edge = QPen(bg)
    edge.setWidthF(1.5)
    fm = QFontMetricsF(font)
    for i, v in enumerate(vals):
        if v <= 0:
            continue
        span = 360.0 * v / total
        path = QPainterPath()
        path.moveTo(circle.center())
        path.arcTo(circle, start, -span)
        path.closeSubpath()
        if hole:
            inner = QPainterPath()
            r2 = side * hole / 2
            inner.addEllipse(circle.center(), r2, r2)
            path = path.subtracted(inner)
        p.setPen(edge)
        p.setBrush(QBrush(_qcolor(_point_color(model, s, i))))
        p.drawPath(path)
        # veri etiketi (dosyada açıksa)
        frac = v / total
        if (s.show_percent or s.show_value) and frac >= 0.04:
            mid = math.radians(start - span / 2)
            rr = side / 2 * ((1 + hole) / 2 if hole else 0.62)
            pt = QPointF(circle.center().x() + rr * math.cos(mid), circle.center().y() - rr * math.sin(mid))
            parts = []
            if s.show_value:
                parts.append(format_number(v))
            if s.show_percent:
                parts.append(format_number(frac, percent=True))
            label = "; ".join(parts)
            col = _qcolor(_point_color(model, s, i))
            lum = 0.299 * col.red() + 0.587 * col.green() + 0.114 * col.blue()
            p.setPen(QColor("#ffffff") if lum < 160 else QColor("#1f2937"))
            tw = fm.horizontalAdvance(label) + 4
            p.drawText(QRectF(pt.x() - tw / 2, pt.y() - fm.height() / 2, tw, fm.height()),
                       Qt.AlignmentFlag.AlignCenter, label)
        start -= span


def _draw_axes_chart(p, rect, model: ChartModel, fg, grid, font) -> None:
    from PyQt6.QtCore import QPointF, QRectF, Qt
    from PyQt6.QtGui import QColor, QFontMetricsF, QPen

    fm = QFontMetricsF(font)
    ncat = max(1, len(model.categories), max((len(s.values) for s in model.series), default=0))
    horizontal = any(g.kind == "bar" and g.horizontal for g in model.groups)
    percent_axis = all(g.grouping == "percentStacked" for g in model.groups)
    value_is_percent = "%" in (model.value_format or "")

    # Değer aralığı
    lo, hi = 0.0, 0.0
    for g in model.groups:
        if g.grouping in ("stacked", "percentStacked") and g.kind in ("bar", "area", "line"):
            for i in range(ncat):
                pos = sum(max(0.0, s.values[i] or 0.0) for s in g.series if i < len(s.values))
                neg = sum(min(0.0, s.values[i] or 0.0) for s in g.series if i < len(s.values))
                if g.grouping == "percentStacked":
                    tot = pos - neg
                    pos, neg = (pos / tot if tot else 0.0), (neg / tot if tot else 0.0)
                hi = max(hi, pos)
                lo = min(lo, neg)
        else:
            for s in g.series:
                for v in s.values:
                    if v is not None:
                        hi = max(hi, v)
                        lo = min(lo, v)
    if percent_axis:
        hi = min(hi, 1.0) if hi > 0 else hi
        lo = max(lo, -1.0)
    ticks = nice_ticks(lo, hi)
    vmin, vmax = ticks[0], ticks[-1]
    if vmax == vmin:
        vmax = vmin + 1

    grouping_sep = "#,#" in (model.value_format or "") or max(abs(vmin), abs(vmax)) >= 100000

    def vlabel(v: float) -> str:
        if percent_axis or value_is_percent:
            return format_number(v, percent=True)
        return format_number(v, grouping=grouping_sep)

    label_w = max(fm.horizontalAdvance(vlabel(t)) for t in ticks) + 6
    cat_labels = [model.categories[i] if i < len(model.categories) else str(i + 1) for i in range(ncat)]

    if horizontal:
        cat_w = min(rect.width() * 0.3, max((fm.horizontalAdvance(c) for c in cat_labels), default=10) + 8)
        last_w = fm.horizontalAdvance(vlabel(ticks[-1])) / 2 + 4
        plot = QRectF(rect.left() + cat_w, rect.top() + 4, rect.width() - cat_w - last_w, rect.height() - fm.height() - 8)
    else:
        slot = (rect.width() - label_w) / ncat
        rotate = max((fm.horizontalAdvance(c) for c in cat_labels), default=0) > slot * 0.95
        cat_h = fm.height() + 6
        if rotate:
            cat_h = min(rect.height() * 0.35, max(fm.horizontalAdvance(c) for c in cat_labels) * 0.72 + 8)
        plot = QRectF(rect.left() + label_w, rect.top() + 4, rect.width() - label_w - 6, rect.height() - cat_h - 6)
    if plot.width() < 10 or plot.height() < 10:
        return

    def vpos(v: float) -> float:
        f = (v - vmin) / (vmax - vmin)
        if horizontal:
            return plot.left() + f * plot.width()
        return plot.bottom() - f * plot.height()

    # Izgara ve değer ekseni
    gpen = QPen(grid)
    gpen.setWidthF(1.0)
    for t in ticks:
        x = vpos(t)
        p.setPen(gpen)
        if horizontal:
            p.drawLine(QPointF(x, plot.top()), QPointF(x, plot.bottom()))
            p.setPen(fg)
            tw = fm.horizontalAdvance(vlabel(t))
            p.drawText(QRectF(x - tw / 2 - 2, plot.bottom() + 2, tw + 4, fm.height()), Qt.AlignmentFlag.AlignCenter, vlabel(t))
        else:
            p.drawLine(QPointF(plot.left(), x), QPointF(plot.right(), x))
            p.setPen(fg)
            p.drawText(QRectF(rect.left(), x - fm.height() / 2, label_w - 6, fm.height()),
                       Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, vlabel(t))
    axis_pen = QPen(QColor(fg))
    axis_pen.setWidthF(1.0)
    p.setPen(axis_pen)
    zero = vpos(0.0) if vmin <= 0 <= vmax else vpos(vmin)
    if horizontal:
        p.drawLine(QPointF(zero, plot.top()), QPointF(zero, plot.bottom()))
    else:
        p.drawLine(QPointF(plot.left(), zero), QPointF(plot.right(), zero))

    # Kategori etiketleri
    band = (plot.height() if horizontal else plot.width()) / ncat
    p.setPen(fg)
    step = 1
    if not horizontal:
        need = max((fm.horizontalAdvance(c) for c in cat_labels), default=0) + 4
        if rotate:
            need = fm.height() * 1.1
        step = max(1, math.ceil(need / max(band, 1)))
    else:
        step = max(1, math.ceil(fm.height() / max(band, 1)))
    for i, lab in enumerate(cat_labels):
        if i % step:
            continue
        if horizontal:
            # Office yatay çubuklarda ilk kategoriyi en altta gösterir
            cy = plot.bottom() - band * (i + 0.5)
            p.drawText(QRectF(rect.left(), cy - fm.height() / 2, plot.left() - rect.left() - 6, fm.height()),
                       Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                       fm.elidedText(lab, Qt.TextElideMode.ElideRight, plot.left() - rect.left() - 6))
        else:
            cx = plot.left() + band * (i + 0.5)
            if rotate:
                p.save()
                p.translate(cx, plot.bottom() + 4)
                p.rotate(-45)
                txt = fm.elidedText(lab, Qt.TextElideMode.ElideRight, (rect.bottom() - plot.bottom()) * 1.3)
                p.drawText(QRectF(-fm.horizontalAdvance(txt) - 2, -fm.height() / 2, fm.horizontalAdvance(txt) + 2, fm.height()),
                           Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, txt)
                p.restore()
            else:
                p.drawText(QRectF(cx - band * step / 2, plot.bottom() + 3, band * step, fm.height()),
                           Qt.AlignmentFlag.AlignCenter, fm.elidedText(lab, Qt.TextElideMode.ElideRight, band * step))

    labels: List[Tuple[float, float, str, bool]] = []
    p.save()
    p.setClipRect(plot.adjusted(-2, -2, 2, 2))
    for g in [x for x in model.groups if x.kind == "area"] + [x for x in model.groups if x.kind == "bar"] + [
        x for x in model.groups if x.kind == "line"
    ]:
        if g.kind == "bar":
            labels += _draw_bars(p, plot, g, ncat, band, vpos, horizontal)
        elif g.kind == "area":
            _draw_area(p, plot, g, ncat, band, vpos)
        else:
            labels += _draw_lines(p, plot, g, ncat, band, vpos, horizontal)
    p.restore()
    # Veri etiketleri (dosyada açık olan seriler için), çizimlerin üstüne
    p.setPen(fg)
    for x, y, text, inside in labels:
        tw = fm.horizontalAdvance(text) + 4
        if horizontal and not inside:
            r = QRectF(x + 3, y - fm.height() / 2, tw, fm.height())
        elif inside:
            r = QRectF(x - tw / 2, y - fm.height() / 2, tw, fm.height())
        else:
            r = QRectF(x - tw / 2, y - fm.height() - 2, tw, fm.height())
        p.drawText(r, Qt.AlignmentFlag.AlignCenter, text)


def _stack_values(g: ChartGroup, ncat: int) -> List[List[Tuple[float, float]]]:
    """Her seri için (başlangıç, bitiş) çiftleri; yığılmışsa üst üste."""
    out: List[List[Tuple[float, float]]] = []
    pos_base = [0.0] * ncat
    neg_base = [0.0] * ncat
    totals = [0.0] * ncat
    if g.grouping == "percentStacked":
        for i in range(ncat):
            totals[i] = sum(abs(s.values[i] or 0.0) for s in g.series if i < len(s.values)) or 1.0
    for s in g.series:
        row = []
        for i in range(ncat):
            v = (s.values[i] if i < len(s.values) else None) or 0.0
            if g.grouping == "percentStacked":
                v = v / totals[i]
            if g.grouping in ("stacked", "percentStacked"):
                if v >= 0:
                    row.append((pos_base[i], pos_base[i] + v))
                    pos_base[i] += v
                else:
                    row.append((neg_base[i], neg_base[i] + v))
                    neg_base[i] += v
            else:
                row.append((0.0, v))
        out.append(row)
    return out


def _draw_bars(p, plot, g: ChartGroup, ncat, band, vpos, horizontal) -> List[Tuple[float, float, str, bool]]:
    from PyQt6.QtCore import QRectF, Qt
    from PyQt6.QtGui import QBrush

    labels: List[Tuple[float, float, str, bool]] = []
    stacks = _stack_values(g, ncat)
    stacked = g.grouping in ("stacked", "percentStacked")
    nser = 1 if stacked else max(1, len(g.series))
    gap = max(0, min(500, g.gap_width)) / 100.0
    overlap = max(-100, min(100, g.overlap)) / 100.0 if not stacked else 1.0
    # Office: grup genişliği = band / (1 + gap) ; çubuklar arası overlap
    group_w = band / (1 + gap)
    bar_w = group_w / (nser - (nser - 1) * overlap) if nser > 1 else group_w
    p.setPen(Qt.PenStyle.NoPen)
    for si, s in enumerate(g.series):
        p.setBrush(QBrush(_qcolor(s.color or "4472C4")))
        for i in range(ncat):
            v = s.values[i] if i < len(s.values) else None
            if v is None:
                continue
            a, b = stacks[si][i]
            slot = 0 if stacked else si
            offset = (band - group_w) / 2 + slot * bar_w * (1 - overlap)
            if horizontal:
                y = plot.bottom() - band * (i + 1) + offset
                x1, x2 = sorted((vpos(a), vpos(b)))
                rect = QRectF(x1, y, max(x2 - x1, 0.5), bar_w)
            else:
                x = plot.left() + band * i + offset
                y1, y2 = sorted((vpos(a), vpos(b)))
                rect = QRectF(x, y1, bar_w, max(y2 - y1, 0.5))
            if i in s.point_colors:
                p.setBrush(QBrush(_qcolor(s.point_colors[i])))
                p.drawRect(rect)
                p.setBrush(QBrush(_qcolor(s.color or "4472C4")))
            else:
                p.drawRect(rect)
            if s.show_value:
                txt = format_number(v)
                if stacked:
                    labels.append((rect.center().x(), rect.center().y(), txt, True))
                elif horizontal:
                    labels.append((rect.right() if v >= 0 else rect.left(), rect.center().y(), txt, False))
                else:
                    labels.append((rect.center().x(), rect.top() if v >= 0 else rect.bottom() + 14, txt, False))
    return labels


def _draw_area(p, plot, g: ChartGroup, ncat, band, vpos) -> None:
    from PyQt6.QtCore import QPointF
    from PyQt6.QtGui import QBrush, QColor, QPen, QPolygonF

    stacks = _stack_values(g, ncat)
    # Office alan grafiğinde noktalar kategori sınırlarına değil ortalarına denk gelir
    xs = [plot.left() + band * (i + 0.5) for i in range(ncat)]
    # Office ilk seriyi en arkaya, sonrakileri öne çizer
    for si in range(len(g.series)):
        s = g.series[si]
        top = [QPointF(xs[i], vpos(stacks[si][i][1])) for i in range(ncat)]
        bottom = [QPointF(xs[i], vpos(stacks[si][i][0])) for i in reversed(range(ncat))]
        col = QColor(_qcolor(s.color or "4472C4"))
        if g.grouping == "standard" and len(g.series) > 1:
            col.setAlpha(200)
        p.setPen(QPen(col.darker(115), 1.2))
        p.setBrush(QBrush(col))
        p.drawPolygon(QPolygonF(top + bottom))


def _draw_lines(p, plot, g: ChartGroup, ncat, band, vpos, horizontal) -> List[Tuple[float, float, str, bool]]:
    from PyQt6.QtCore import QPointF, Qt
    from PyQt6.QtGui import QBrush, QPainterPath, QPen

    labels: List[Tuple[float, float, str, bool]] = []
    stacks = _stack_values(g, ncat)
    width = max(1.5, min(plot.width(), plot.height()) / 140.0)
    for si, s in enumerate(g.series):
        col = _qcolor(s.color or "4472C4")
        pen = QPen(col, width)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        path = QPainterPath()
        started = False
        pts = []
        for i in range(ncat):
            v = s.values[i] if i < len(s.values) else None
            if v is None:
                started = False
                continue
            y = vpos(stacks[si][i][1])
            x = plot.left() + band * (i + 0.5)
            pt = QPointF(x, y)
            pts.append(pt)
            if s.show_value:
                labels.append((x, y - 3, format_number(v), False))
            if not started:
                path.moveTo(pt)
                started = True
            else:
                path.lineTo(pt)
        p.drawPath(path)
        if g.markers and s.marker and ncat <= 40:
            p.setBrush(QBrush(col))
            r = width * 1.6
            for pt in pts:
                p.drawEllipse(pt, r, r)
    return labels


def render_chart_png(model: ChartModel, width: int, height: int, dark: bool = False) -> bytes:
    """Grafiği PNG baytı olarak döndürür."""
    from PyQt6.QtCore import QBuffer, QIODevice

    img = render_chart(model, width, height, dark=dark)
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


__all__ = [
    "ChartModel",
    "ChartGroup",
    "ChartSeries",
    "parse_chart_xml",
    "load_chart_from_package",
    "render_chart",
    "render_chart_png",
    "theme_accents_from_zip",
    "workbook_resolver",
    "cell_resolver",
    "parse_ref",
    "read_rels",
    "format_number",
    "CHART_REL",
]
