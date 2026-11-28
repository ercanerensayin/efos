"""Özgün .xlsx paketini yamalayarak kaydetme (grafik, resim, pivot korunur).

openpyxl bir çalışma kitabını yeniden yazarken grafikleri, resimleri, pivot
tabloları ve tanımadığı diğer parçaları siler. Bu modül paketi hiç yeniden
kurmaz: yalnızca değişen hücrelerin bulunduğu ``sheetN.xml`` dosyalarını, gerekirse
``styles.xml`` ve ``workbook.xml`` dosyalarını değiştirir; diğer bütün parçalar
bayt bayt kopyalanır.

Yamalama, sayfa yapısı aynı kaldığında yapılır (sayfa eklenmemiş, silinmemiş,
sırası değişmemiş; yeniden adlandırma serbest). Yapı değiştiyse ``can_patch``
False döner ve çağıran eski (openpyxl) yola geçer.
"""

from __future__ import annotations

import datetime as _dt
import os
import re
import zipfile
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree

from core.formula_engine import is_text_number

S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_S = "{%s}" % S_NS

# Excel'in yazım düzenine uygun alt öğe sıraları (sıra bozulursa Excel dosyayı onarır)
_FONT_ORDER = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
               "sz", "color", "name", "family", "charset", "scheme"]
_ROW_CELL_RE = re.compile(r"^([A-Z]{1,3})(\d+)$")


def _col_letter(c: int) -> str:
    s = ""
    c += 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _split_ref(ref: str) -> Tuple[int, int]:
    m = _ROW_CELL_RE.match(ref)
    if not m:
        raise ValueError(ref)
    return int(m.group(2)) - 1, _col_index(m.group(1))


def _resolve(base_dir: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    parts = base_dir.split("/") if base_dir else []
    for seg in target.split("/"):
        if seg == "..":
            if parts:
                parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def _parse(data: bytes):
    parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False, huge_tree=True)
    return etree.fromstring(data, parser)


def _serialize(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


class _Workbook:
    def __init__(self, zf: zipfile.ZipFile) -> None:
        self.zf = zf
        self.root = _parse(zf.read("xl/workbook.xml"))
        rels = _parse(zf.read("xl/_rels/workbook.xml.rels"))
        self.rels = {r.get("Id"): (r.get("Type", ""), _resolve("xl", r.get("Target", ""))) for r in rels}
        self.rels_root = rels
        self.sheets: List[Tuple[str, str, object]] = []  # (ad, yol, öğe)
        sheets_el = self.root.find(_S + "sheets")
        for sh in (sheets_el if sheets_el is not None else []):
            rid = sh.get("{%s}id" % R_NS)
            typ, path = self.rels.get(rid, ("", ""))
            if typ.endswith("/worksheet"):
                self.sheets.append((sh.get("name", ""), path, sh))
        pr = self.root.find(_S + "workbookPr")
        self.date1904 = pr is not None and pr.get("date1904") in ("1", "true")


def can_patch(sheets: Sequence, source_path: Optional[str]) -> bool:
    """Düzenleyicideki sayfa listesi özgün dosyaya yamalanabilir mi?"""
    if not source_path or not os.path.isfile(source_path):
        return False
    if not source_path.lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        with zipfile.ZipFile(source_path) as zf:
            wb = _Workbook(zf)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, OSError):
        return False
    names = [n for n, _, _ in wb.sheets]
    sources = [getattr(s, "source_title", "") for s in sheets]
    if sources != names:
        return False  # sayfa eklendi / silindi / sırası değişti
    new_names = [(s.name or "")[:31] for s in sheets]
    if len(set(n.lower() for n in new_names)) != len(new_names) or any(not n for n in new_names):
        return False
    return True


class _Styles:
    """styles.xml üzerinde yeni hücre biçimi (xf) türetir."""

    def __init__(self, data: Optional[bytes]) -> None:
        self.changed = False
        if data is None:
            data = (
                b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                b'<styleSheet xmlns="' + S_NS.encode() + b'"><fonts count="1"><font><sz val="11"/>'
                b'<name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/>'
                b'</fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border>'
                b'<left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1">'
                b'<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1">'
                b'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>'
            )
            self.changed = True
        self.root = _parse(data)
        self.cache: Dict[Tuple, int] = {}

    def _section(self, name: str, before: Sequence[str] = ()):
        el = self.root.find(_S + name)
        if el is None:
            el = etree.Element(_S + name)
            # styleSheet sırası: numFmts, fonts, fills, borders, cellStyleXfs, cellXfs, ...
            order = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
                     "tableStyles", "colors", "extLst"]
            idx = order.index(name)
            pos = 0
            for i, child in enumerate(self.root):
                tag = etree.QName(child).localname
                if tag in order and order.index(tag) < idx:
                    pos = i + 1
            self.root.insert(pos, el)
        return el

    def _xfs(self):
        return self._section("cellXfs")

    def xf(self, s: int):
        xfs = list(self._xfs().findall(_S + "xf"))
        if 0 <= s < len(xfs):
            return xfs[s]
        return xfs[0] if xfs else None

    def num_fmt_of(self, s: int) -> Tuple[int, str]:
        xf = self.xf(s)
        nid = int(xf.get("numFmtId", "0")) if xf is not None else 0
        code = ""
        nf = self.root.find(_S + "numFmts")
        if nf is not None:
            for f in nf.findall(_S + "numFmt"):
                if f.get("numFmtId") == str(nid):
                    code = f.get("formatCode", "")
        builtin = {0: "General", 9: "0%", 10: "0.00%", 14: "dd.mm.yyyy", 22: "dd.mm.yyyy hh:mm", 49: "@"}
        return nid, code or builtin.get(nid, "")

    def _fmt_id(self, code: str) -> int:
        builtin = {"General": 0, "0%": 9, "0.00%": 10, "@": 49}
        if code in builtin:
            return builtin[code]
        nf = self._section("numFmts")
        ids = [int(f.get("numFmtId", "0")) for f in nf.findall(_S + "numFmt")]
        for f in nf.findall(_S + "numFmt"):
            if f.get("formatCode") == code:
                return int(f.get("numFmtId"))
        new_id = max([163] + ids) + 1
        el = etree.SubElement(nf, _S + "numFmt")
        el.set("numFmtId", str(new_id))
        el.set("formatCode", code)
        nf.set("count", str(len(nf.findall(_S + "numFmt"))))
        return new_id

    def derive(self, base: int, changes: Dict[str, object]) -> int:
        """base xf'ten, changes içindeki özellikleri değiştirilmiş yeni xf indeksi."""
        if not changes:
            return base
        key = (base, tuple(sorted(changes.items())))
        if key in self.cache:
            return self.cache[key]
        import copy

        src = self.xf(base)
        xf = copy.deepcopy(src) if src is not None else etree.Element(_S + "xf")
        for a, d in (("numFmtId", "0"), ("fontId", "0"), ("fillId", "0"), ("borderId", "0"), ("xfId", "0")):
            if xf.get(a) is None:
                xf.set(a, d)

        if any(k in changes for k in ("bold", "italic", "fg")):
            fonts = self._section("fonts")
            flist = fonts.findall(_S + "font")
            fid = int(xf.get("fontId", "0"))
            font = copy.deepcopy(flist[fid]) if 0 <= fid < len(flist) else etree.Element(_S + "font")
            if "bold" in changes:
                self._toggle(font, "b", bool(changes["bold"]))
            if "italic" in changes:
                self._toggle(font, "i", bool(changes["italic"]))
            if "fg" in changes:
                for c in font.findall(_S + "color"):
                    font.remove(c)
                if changes["fg"]:
                    col = etree.Element(_S + "color")
                    col.set("rgb", "FF" + str(changes["fg"]).lstrip("#").upper())
                    self._insert_ordered(font, col, _FONT_ORDER)
            fonts.append(font)
            fonts.set("count", str(len(fonts.findall(_S + "font"))))
            xf.set("fontId", str(len(fonts.findall(_S + "font")) - 1))
            xf.set("applyFont", "1")

        if "bg" in changes:
            if changes["bg"]:
                fills = self._section("fills")
                fill = etree.SubElement(fills, _S + "fill")
                pf = etree.SubElement(fill, _S + "patternFill")
                pf.set("patternType", "solid")
                fg = etree.SubElement(pf, _S + "fgColor")
                fg.set("rgb", "FF" + str(changes["bg"]).lstrip("#").upper())
                bg = etree.SubElement(pf, _S + "bgColor")
                bg.set("indexed", "64")
                fills.set("count", str(len(fills.findall(_S + "fill"))))
                xf.set("fillId", str(len(fills.findall(_S + "fill")) - 1))
            else:
                xf.set("fillId", "0")
            xf.set("applyFill", "1")

        if "align" in changes:
            al = xf.find(_S + "alignment")
            if changes["align"]:
                if al is None:
                    al = etree.Element(_S + "alignment")
                    xf.insert(0, al)
                al.set("horizontal", str(changes["align"]))
            elif al is not None and "horizontal" in al.attrib:
                del al.attrib["horizontal"]
                if not al.attrib:
                    xf.remove(al)
            xf.set("applyAlignment", "1")

        if "numfmt" in changes:
            xf.set("numFmtId", str(self._fmt_id(str(changes["numfmt"]))))
            xf.set("applyNumberFormat", "1")

        xfs = self._xfs()
        xfs.append(xf)
        n = len(xfs.findall(_S + "xf"))
        xfs.set("count", str(n))
        self.cache[key] = n - 1
        self.changed = True
        return n - 1

    @staticmethod
    def _toggle(font, tag: str, on: bool) -> None:
        for el in font.findall(_S + tag):
            font.remove(el)
        if on:
            _Styles._insert_ordered(font, etree.Element(_S + tag), _FONT_ORDER)

    @staticmethod
    def _insert_ordered(parent, el, order: Sequence[str]) -> None:
        name = etree.QName(el).localname
        idx = order.index(name) if name in order else len(order)
        pos = len(parent)
        for i, child in enumerate(parent):
            cn = etree.QName(child).localname
            if cn in order and order.index(cn) > idx:
                pos = i
                break
        parent.insert(pos, el)


class _Sheet:
    def __init__(self, data: bytes) -> None:
        self.root = _parse(data)
        sd = self.root.find(_S + "sheetData")
        if sd is None:
            sd = etree.SubElement(self.root, _S + "sheetData")
        self.sheet_data = sd
        self.rows: Dict[int, object] = {}
        for row in sd.findall(_S + "row"):
            try:
                self.rows[int(row.get("r")) - 1] = row
            except (TypeError, ValueError):
                pass
        self.merged: List[Tuple[int, int, int, int]] = []
        mc = self.root.find(_S + "mergeCells")
        if mc is not None:
            for m in mc.findall(_S + "mergeCell"):
                ref = m.get("ref", "")
                if ":" in ref:
                    a, b = ref.split(":")
                    try:
                        r1, c1 = _split_ref(a)
                        r2, c2 = _split_ref(b)
                    except ValueError:
                        continue
                    self.merged.append((r1, c1, r2, c2))
        self.max_r = -1
        self.max_c = -1

    def merged_hidden(self, r: int, c: int) -> bool:
        for r1, c1, r2, c2 in self.merged:
            if r1 <= r <= r2 and c1 <= c <= c2 and (r, c) != (r1, c1):
                return True
        return False

    def cell(self, r: int, c: int, create: bool):
        row = self.rows.get(r)
        if row is None:
            if not create:
                return None
            row = etree.Element(_S + "row")
            row.set("r", str(r + 1))
            after = None
            for rr in sorted(self.rows):
                if rr > r:
                    after = self.rows[rr]
                    break
            if after is not None:
                after.addprevious(row)
            else:
                self.sheet_data.append(row)
            self.rows[r] = row
        ref = f"{_col_letter(c)}{r + 1}"
        before = None
        for cel in row.findall(_S + "c"):
            cr = cel.get("r")
            if cr == ref:
                return cel
            if cr:
                try:
                    _, cc = _split_ref(cr)
                except ValueError:
                    continue
                if cc > c and before is None:
                    before = cel
        if not create:
            return None
        cel = etree.Element(_S + "c")
        cel.set("r", ref)
        if before is not None:
            before.addprevious(cel)
        else:
            row.append(cel)
        if "spans" in row.attrib:
            del row.attrib["spans"]
        self.max_r = max(self.max_r, r)
        self.max_c = max(self.max_c, c)
        return cel

    def shared_formula_cells(self, si: str) -> List[object]:
        out = []
        for f in self.sheet_data.iter(_S + "f"):
            if f.get("t") == "shared" and f.get("si") == si:
                out.append(f.getparent())
        return out

    def update_dimension(self) -> None:
        if self.max_r < 0:
            return
        dim = self.root.find(_S + "dimension")
        if dim is None:
            return
        ref = dim.get("ref", "A1")
        try:
            parts = ref.split(":")
            r1, c1 = _split_ref(parts[0])
            r2, c2 = _split_ref(parts[-1])
        except ValueError:
            return
        r2 = max(r2, self.max_r)
        c2 = max(c2, self.max_c)
        dim.set("ref", f"{_col_letter(c1)}{r1 + 1}:{_col_letter(c2)}{r2 + 1}")


def _excel_serial(value, date1904: bool) -> float:
    epoch = _dt.datetime(1904, 1, 1) if date1904 else _dt.datetime(1899, 12, 30)
    if isinstance(value, _dt.datetime):
        delta = value - epoch
    elif isinstance(value, _dt.date):
        delta = _dt.datetime(value.year, value.month, value.day) - epoch
    else:  # time
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400.0
    return delta.days + delta.seconds / 86400.0


def _num_text(v: float) -> str:
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int) or (isinstance(v, float) and v.is_integer() and abs(v) < 1e15):
        return str(int(v))
    return repr(float(v))


def _expand_shared_master(sheet: _Sheet, cel) -> None:
    """Paylaşılan formülün ana hücresi değişecekse bağımlı hücreleri açık formüle çevirir."""
    f = cel.find(_S + "f")
    if f is None or f.get("t") != "shared" or not f.get("ref"):
        return
    si = f.get("si")
    master_formula = "=" + (f.text or "")
    origin = cel.get("r")
    try:
        from openpyxl.formula.translate import Translator

        tr = Translator(master_formula, origin=origin)
    except Exception:
        tr = None
    for dep in sheet.shared_formula_cells(si):
        if dep is cel:
            continue
        df = dep.find(_S + "f")
        if df is None:
            continue
        text = None
        if tr is not None:
            try:
                text = tr.translate_formula(dep.get("r"))[1:]
            except Exception:
                text = None
        for k in ("t", "si", "ref"):
            if k in df.attrib:
                del df.attrib[k]
        if text is not None:
            df.text = text
        else:
            # Çevrilemezse son hesaplanan değeri sabit bırak
            dep.remove(df)


def _clear_value(cel) -> None:
    for tag in ("f", "v", "is"):
        for el in cel.findall(_S + tag):
            cel.remove(el)
    if "t" in cel.attrib:
        del cel.attrib["t"]


def _write_cell(sheet: _Sheet, styles: _Styles, cel, cd, value_changed: bool, style_changed: bool,
                date1904: bool, flags: Dict[str, bool]) -> None:
    from core.xlsx_engine import _is_percent_text, raw_to_value

    base_s = int(cel.get("s", "0") or 0)
    changes: Dict[str, object] = {}
    if style_changed:
        prev = cd.orig_style or (False, False, "", "", "")
        cur = cd.style_key()
        for i, key in enumerate(("bold", "italic", "align", "bg", "fg")):
            if cur[i] != prev[i]:
                changes[key] = cur[i]

    if value_changed:
        _expand_shared_master(sheet, cel)
        _clear_value(cel)
        raw = cd.raw
        value = raw_to_value(raw)
        _nid, fmt = styles.num_fmt_of(base_s)
        if value is None:
            pass
        elif isinstance(value, str) and value.startswith("=") and not raw.startswith("'"):
            f = etree.SubElement(cel, _S + "f")
            f.text = value[1:]
            flags["formula"] = True
        elif isinstance(value, bool):
            cel.set("t", "b")
            etree.SubElement(cel, _S + "v").text = "1" if value else "0"
        elif isinstance(value, (int, float)):
            etree.SubElement(cel, _S + "v").text = _num_text(value)
            if _is_percent_text(raw) and "%" not in fmt:
                changes["numfmt"] = "0%" if (value * 100) == int(value * 100) else "0.00%"
            elif fmt == "@":
                changes["numfmt"] = "General"
        elif isinstance(value, (_dt.date, _dt.datetime, _dt.time)):
            etree.SubElement(cel, _S + "v").text = _num_text(round(_excel_serial(value, date1904), 10))
            if fmt in ("General", "@", ""):
                changes["numfmt"] = "dd.mm.yyyy hh:mm" if isinstance(value, _dt.datetime) else "dd.mm.yyyy"
        else:
            text = str(value)
            cel.set("t", "inlineStr")
            is_el = etree.SubElement(cel, _S + "is")
            t = etree.SubElement(is_el, _S + "t")
            t.text = text
            if text != text.strip() or "\n" in text:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            if fmt in ("General", "") and (is_text_number(text) or raw.startswith("'")):
                changes["numfmt"] = "@"
        flags["values"] = True

    new_s = styles.derive(base_s, changes)
    if new_s != base_s:
        cel.set("s", str(new_s))


_SHEET_NAME_NEEDS_QUOTE = re.compile(r"[^A-Za-z0-9_À-￿.]")


def _quote_sheet(name: str) -> str:
    if _SHEET_NAME_NEEDS_QUOTE.search(name) or name[:1].isdigit():
        return "'" + name.replace("'", "''") + "'"
    return name


def _rename_refs(text: str, renames: Dict[str, str]) -> str:
    for old, new in renames.items():
        q_old = "'" + old.replace("'", "''") + "'!"
        text = text.replace(q_old, _quote_sheet(new) + "!")
        text = re.sub(r"(?<![A-Za-z0-9_'.])" + re.escape(old) + "!", lambda _m: _quote_sheet(new) + "!", text)
    return text


def patch_save(sheets: Sequence, source_path: str, target_path: str) -> None:
    """Değişen hücreleri özgün paket üzerine yazar ve ``target_path``'e kaydeder."""
    with zipfile.ZipFile(source_path) as zf:
        wb = _Workbook(zf)
        infos = zf.infolist()
        replaced: Dict[str, bytes] = {}
        styles = _Styles(zf.read("xl/styles.xml") if "xl/styles.xml" in zf.namelist() else None)
        flags = {"formula": False, "values": False}

        renames: Dict[str, str] = {}
        for (old_name, path, el), sheet in zip(wb.sheets, sheets):
            new_name = (sheet.name or old_name)[:31]
            if new_name != old_name:
                renames[old_name] = new_name
                el.set("name", new_name)

            changed = []
            for (r, c), cd in sheet.cells.items():
                value_changed = cd.orig_raw is None and bool(cd.raw) or (cd.orig_raw is not None and cd.raw != cd.orig_raw)
                style_changed = (cd.orig_style is None and any(cd.style_key())) or (
                    cd.orig_style is not None and cd.style_key() != cd.orig_style)
                if value_changed or style_changed:
                    changed.append((r, c, cd, value_changed, style_changed))
            # Düzenleyiciden tamamen silinen (sözlükten çıkan) hücre yok: silme raw="" ile gelir
            if not changed:
                continue
            sh = _Sheet(zf.read(path))
            for r, c, cd, vchg, schg in sorted(changed, key=lambda x: (x[0], x[1])):
                if sh.merged_hidden(r, c):
                    continue
                cel = sh.cell(r, c, create=bool(cd.raw) or schg)
                if cel is None:
                    continue
                _write_cell(sh, styles, cel, cd, vchg, schg, wb.date1904, flags)
            sh.update_dimension()
            replaced[path] = _serialize(sh.root)

        # Yeniden adlandırılan sayfalara verilen başvuruları güncelle
        if renames:
            dn = wb.root.find(_S + "definedNames")
            if dn is not None:
                for d in dn.findall(_S + "definedName"):
                    if d.text:
                        d.text = _rename_refs(d.text, renames)
            for _n, path, _e in wb.sheets:
                data = replaced.get(path) or zf.read(path)
                root = _parse(data)
                touched = False
                for f in root.iter(_S + "f"):
                    if f.text and "!" in f.text:
                        new = _rename_refs(f.text, renames)
                        if new != f.text:
                            f.text = new
                            touched = True
                if touched:
                    replaced[path] = _serialize(root)
            for info in infos:
                n = info.filename
                if n.startswith("xl/charts/") and n.endswith(".xml") and "/_rels/" not in n:
                    try:
                        croot = _parse(zf.read(n))
                    except etree.XMLSyntaxError:
                        continue
                    touched = False
                    for f in croot.iter("{http://schemas.openxmlformats.org/drawingml/2006/chart}f"):
                        if f.text:
                            new = _rename_refs(f.text, renames)
                            if new != f.text:
                                f.text = new
                                touched = True
                    if touched:
                        replaced[n] = _serialize(croot)

        drop: set = set()
        if flags["formula"] or flags["values"]:
            # Hesap zinciri artık geçersiz: Excel açılışta yeniden hesaplasın
            calc = wb.root.find(_S + "calcPr")
            if calc is None:
                calc = etree.Element(_S + "calcPr")
                calc.set("calcId", "191029")
                # calcPr, definedNames'ten sonra gelir
                anchor = None
                for tag in ("definedNames", "sheets"):
                    anchor = wb.root.find(_S + tag)
                    if anchor is not None:
                        break
                if anchor is not None:
                    anchor.addnext(calc)
                else:
                    wb.root.append(calc)
            calc.set("fullCalcOnLoad", "1")
            if "xl/calcChain.xml" in zf.namelist():
                drop.add("xl/calcChain.xml")
                for rel in list(wb.rels_root):
                    if rel.get("Type", "").endswith("/calcChain"):
                        wb.rels_root.remove(rel)
                replaced["xl/_rels/workbook.xml.rels"] = _serialize(wb.rels_root)
                ct = _parse(zf.read("[Content_Types].xml"))
                for ov in list(ct):
                    if ov.get("PartName") == "/xl/calcChain.xml":
                        ct.remove(ov)
                replaced["[Content_Types].xml"] = _serialize(ct)
        if renames or flags["formula"] or flags["values"]:
            replaced["xl/workbook.xml"] = _serialize(wb.root)
        if styles.changed:
            replaced["xl/styles.xml"] = _serialize(styles.root)

        tmp = target_path + ".efos-tmp"
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
                for info in infos:
                    if info.filename in drop:
                        continue
                    if info.filename in replaced:
                        zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                        zi.compress_type = zipfile.ZIP_DEFLATED
                        zi.external_attr = info.external_attr
                        out.writestr(zi, replaced[info.filename])
                    else:
                        out.writestr(info, zf.read(info.filename))
                if "xl/styles.xml" in replaced and "xl/styles.xml" not in zf.namelist():
                    out.writestr("xl/styles.xml", replaced["xl/styles.xml"])
        except BaseException:
            if os.path.exists(tmp):
                os.remove(tmp)
            raise
    # Kaynak ZIP kapatıldıktan sonra değiştir: Windows açık dosyanın üzerine yazmaya izin vermez
    # (kullanıcı dosyayı kendi üzerine kaydettiğinde kaynak ve hedef aynı dosyadır).
    try:
        os.replace(tmp, target_path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


__all__ = ["can_patch", "patch_save"]
