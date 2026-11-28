"""v2.3: grafik görüntüleme ve kayıtta grafik/nesne koruma testleri."""

import io
import os
import re
import shutil
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
if sys.platform.startswith("linux") and not os.environ.get("DISPLAY"):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtWidgets import QApplication  # noqa: E402

_APP = QApplication.instance() or QApplication(["efos-test"])

from core.chart_engine import (  # noqa: E402
    cell_resolver,
    format_number,
    load_chart_from_package,
    parse_chart_xml,
    parse_ref,
    render_chart,
    workbook_resolver,
)


def _make_pptx_with_charts(path):
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    cd = CategoryChartData()
    cd.categories = ["2022", "2023", "2024"]
    cd.add_series("Gelir", (12.5, 15.2, 18.9))
    cd.add_series("Gider", (9.1, 10.4, 12.2))
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Finansal özet"
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(7), Inches(5), cd).chart
    ch.plots[0].has_data_labels = True
    tb = s.shapes.add_textbox(Inches(8.5), Inches(2), Inches(4), Inches(2))
    tb.text_frame.text = "Gelir %51 arttı."
    pd = CategoryChartData()
    pd.categories = ["A", "B", "C"]
    pd.add_series("Pay", (0.5, 0.3, 0.2))
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = "Pay"
    s2.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(1), Inches(1.5), Inches(5), Inches(5), pd)
    s2.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, Inches(7), Inches(1.5), Inches(5), Inches(5), cd)
    xy = XyChartData()
    ser = xy.add_series("Nokta")
    for x in range(1, 4):
        ser.add_data_point(x, x * x)
    s2.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(1), Inches(6), Inches(3), Inches(1), xy)
    prs.save(path)


def _make_xlsx_with_charts(path):
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, Reference

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Satışlar"
    for row in [("Ay", "İstanbul", "Ankara"), ("Ocak", 120, 80), ("Şubat", 135, 95), ("Mart", 150, 90)]:
        ws.append(row)
    ws["E2"] = "=B2*2"
    data = Reference(ws, min_col=2, min_row=1, max_col=3, max_row=4)
    cats = Reference(ws, min_col=1, min_row=2, max_row=4)
    bar = BarChart()
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    ws.add_chart(bar, "G2")
    line = LineChart()
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats)
    ws.add_chart(line, "G20")
    wb.create_sheet("Diğer")["A1"] = 5
    wb.save(path)


class TestChartEngine(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_pptx_chart_types_and_labels(self):
        path = os.path.join(self.tmp, "g.pptx")
        _make_pptx_with_charts(path)
        with zipfile.ZipFile(path) as zf:
            charts = sorted(n for n in zf.namelist() if re.match(r"ppt/charts/chart\d+\.xml$", n))
            models = [load_chart_from_package(zf, n) for n in charts]
        kinds = [m.kind for m in models]
        self.assertEqual(kinds, ["bar", "doughnut", "bar", "unsupported"])
        col = models[0]
        self.assertEqual(col.categories, ["2022", "2023", "2024"])  # "2.022" değil
        self.assertEqual([s.name for s in col.series], ["Gelir", "Gider"])
        self.assertEqual(col.series[0].values, [12.5, 15.2, 18.9])
        self.assertTrue(col.series[0].show_value)
        self.assertEqual(models[1].title, "Pay")  # tek seri: Office seri adını başlık yapar
        self.assertEqual(models[2].groups[0].grouping, "percentStacked")
        self.assertTrue(models[2].groups[0].horizontal)
        self.assertEqual(models[3].unsupported_name, "dağılım")
        for m in models:
            img = render_chart(m, 400, 260)
            self.assertFalse(img.isNull())
            colors = {img.pixel(x, y) for x in range(0, 400, 7) for y in range(0, 260, 7)}
            self.assertGreater(len(colors), 3, "grafik boş çizildi")

    def test_empty_cache_uses_cell_ranges(self):
        path = os.path.join(self.tmp, "g.xlsx")
        _make_xlsx_with_charts(path)  # openpyxl grafik önbelleği yazmaz
        res = workbook_resolver(path)
        with zipfile.ZipFile(path) as zf:
            m = load_chart_from_package(zf, "xl/charts/chart1.xml", resolver=res)
        self.assertEqual(m.categories, ["Ocak", "Şubat", "Mart"])
        self.assertEqual(m.series[0].name, "İstanbul")
        self.assertEqual(m.series[1].values, [80.0, 95.0, 90.0])

    def test_live_resolver_overrides_cache(self):
        xml = (
            b'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            b"<c:chart><c:plotArea><c:lineChart><c:ser><c:idx val=\"0\"/><c:val><c:numRef><c:f>'Veri 1'!$B$1:$B$2</c:f>"
            b'<c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>'
            b"</c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"
        )
        self.assertEqual(parse_chart_xml(xml).series[0].values, [1.0, 2.0])
        live = cell_resolver(lambda sh, r, c: {("Veri 1", 1, 2): 7, ("Veri 1", 2, 2): 9}.get((sh, r, c)), prefer=True)
        self.assertEqual(parse_chart_xml(xml, resolver=live).series[0].values, [7.0, 9.0])
        self.assertEqual(parse_ref("'Veri 1'!$B$1:$C$3"), ("Veri 1", 1, 2, 3, 3))

    def test_turkish_number_format(self):
        self.assertEqual(format_number(1234.5), "1.234,5")
        self.assertEqual(format_number(2024, grouping=False), "2024")
        self.assertEqual(format_number(0.425, percent=True), "%42,5")


class TestXlsxPatchSave(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.src = os.path.join(self.tmp, "kaynak.xlsx")
        _make_xlsx_with_charts(self.src)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_charts_survive_and_cells_update(self):
        import openpyxl

        from core.xlsx_engine import CellData, load_xlsx, lossy_parts, save_xlsx

        sheets = load_xlsx(self.src)
        self.assertEqual(lossy_parts(sheets, self.src), [])
        sh = sheets[0]
        sh.cells[(1, 1)].raw = "999"
        sh.cells[(2, 1)].bold = True
        sh.cells[(2, 1)].bg_color = "#FFFF00"
        sh.cells[(4, 0)] = CellData(raw="Nisan")
        sh.cells[(4, 1)] = CellData(raw="=TOPLA(B2:B4)")
        sh.cells[(4, 2)] = CellData(raw="00123")
        sh.cells[(5, 1)] = CellData(raw="15.03.2026")
        sh.cells[(5, 2)] = CellData(raw="%12,5")
        sh.name = "Satış 2026"
        out = os.path.join(self.tmp, "cikti.xlsx")
        save_xlsx(sheets, out, source_path=self.src)

        with zipfile.ZipFile(out) as zf:
            names = zf.namelist()
            self.assertEqual(sum(1 for n in names if re.match(r"xl/charts/chart\d+\.xml$", n)), 2)
            self.assertIn("'Satış 2026'!", zf.read("xl/charts/chart1.xml").decode("utf-8"))
            self.assertIn('fullCalcOnLoad="1"', zf.read("xl/workbook.xml").decode("utf-8"))
        wb = openpyxl.load_workbook(out)
        ws = wb["Satış 2026"]
        self.assertEqual(ws["B2"].value, 999)
        self.assertTrue(ws["B3"].font.b)
        self.assertEqual(ws["B3"].fill.fgColor.rgb, "FFFFFF00")
        self.assertEqual(ws["B3"].value, 135)
        self.assertEqual(ws["A5"].value, "Nisan")
        self.assertEqual(ws["B5"].value, "=SUM(B2:B4)")
        self.assertEqual(ws["C5"].value, "00123")
        self.assertEqual(ws["C5"].number_format, "@")
        self.assertEqual(ws["B6"].value.year, 2026)
        self.assertAlmostEqual(ws["C6"].value, 0.125)
        self.assertIn("%", ws["C6"].number_format)
        self.assertEqual(ws["E2"].value, "=B2*2")  # dokunulmayan formül
        self.assertEqual(wb["Diğer"]["A1"].value, 5)

    def test_shared_formula_master_is_expanded(self):
        from core.xlsx_engine import load_xlsx, save_xlsx

        # Paylaşılan formül: E2 ana hücre, E3:E4 bağımlı
        tmp = os.path.join(self.tmp, "paylasilan.xlsx")
        with zipfile.ZipFile(self.src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "xl/worksheets/sheet1.xml":
                    txt = data.decode("utf-8")
                    txt = re.sub(r'<c r="E2"[^>]*>.*?</c>', '<c r="E2"><f t="shared" ref="E2:E4" si="0">B2*2</f></c>', txt)
                    # bağımlıları satırlara ekle
                    txt = re.sub(r'(<row r="3"[^>]*>.*?)(</row>)', r'\1<c r="E3"><f t="shared" si="0"/></c>\2', txt, flags=re.S)
                    txt = re.sub(r'(<row r="4"[^>]*>.*?)(</row>)', r'\1<c r="E4"><f t="shared" si="0"/></c>\2', txt, flags=re.S)
                    data = txt.encode("utf-8")
                zout.writestr(info, data)
        sheets = load_xlsx(tmp)
        sheets[0].cells[(1, 4)].raw = "1"  # ana hücreyi sabit değerle değiştir
        out = os.path.join(self.tmp, "paylasilan_cikti.xlsx")
        save_xlsx(sheets, out, source_path=tmp)
        import openpyxl

        ws = openpyxl.load_workbook(out).worksheets[0]
        self.assertEqual(ws["E2"].value, 1)
        self.assertEqual(ws["E3"].value, "=B3*2")
        self.assertEqual(ws["E4"].value, "=B4*2")

    def test_save_over_source_in_place(self):
        # Kullanıcının en sık yaptığı: açtığı dosyayı kendi üzerine kaydetmek
        # (Windows'ta kaynak ZIP açık kalırsa yer değiştirme "Erişim engellendi" verir).
        import openpyxl

        from core.xlsx_engine import load_xlsx, save_xlsx

        sheets = load_xlsx(self.src)
        sheets[0].cells[(1, 1)].raw = "321"
        save_xlsx(sheets, self.src, source_path=self.src)
        self.assertEqual(openpyxl.load_workbook(self.src).worksheets[0]["B2"].value, 321)
        with zipfile.ZipFile(self.src) as zf:
            self.assertIn("xl/charts/chart1.xml", zf.namelist())
        self.assertFalse(os.path.exists(self.src + ".efos-tmp"))

    def test_structure_change_falls_back(self):
        from core.xlsx_engine import SheetData, load_xlsx, lossy_parts

        sheets = load_xlsx(self.src)
        sheets.append(SheetData(name="Yeni"))
        self.assertIn("grafik", lossy_parts(sheets, self.src))


class TestDocxObjects(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _make_docx(self, path):
        from docx import Document
        from docx.opc.packuri import PackURI
        from docx.opc.part import Part
        from docx.oxml import parse_xml
        from docx.shared import Inches
        from PIL import Image

        pptx_path = os.path.join(self.tmp, "g.pptx")
        _make_pptx_with_charts(pptx_path)
        with zipfile.ZipFile(pptx_path) as z:
            chart_xml = z.read("ppt/charts/chart1.xml")
        doc = Document()
        doc.add_paragraph("Giriş paragrafı.")
        part = Part(PackURI("/word/charts/chart1.xml"),
                    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", chart_xml, doc.part.package)
        rid = doc.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart")
        doc.add_paragraph()._p.append(parse_xml(
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:drawing>'
            '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="4000000" cy="2400000"/><wp:docPr id="10" name="Grafik"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}"/>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"))
        tb = (
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
            'xmlns:v="urn:schemas-microsoft-com:vml"><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
            '<wp:inline><wp:extent cx="1800000" cy="720000"/><wp:docPr id="11" name="Kutu"/><a:graphic>'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>'
            '<wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>KUTU METNİ</w:t></w:r></w:p></w:txbxContent>'
            '</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>'
            '<mc:Fallback><w:pict><v:shape style="width:141pt;height:56pt"><v:textbox><w:txbxContent><w:p><w:r>'
            '<w:t>KUTU METNİ</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>'
            '</mc:AlternateContent></w:r>'
        )
        doc.add_paragraph("Özet. ")._p.append(parse_xml(tb))
        b = io.BytesIO()
        Image.new("RGB", (40, 20), (200, 0, 0)).save(b, "PNG")
        b.seek(0)
        doc.add_paragraph().add_run().add_picture(b, width=Inches(1))
        doc.save(path)

    def test_chart_textbox_picture_preserved(self):
        from core.docx_engine import load_docx_to_html, new_object_token, save_html_to_docx, unsupported_parts

        src = os.path.join(self.tmp, "nesneli.docx")
        self._make_docx(src)
        self.assertEqual(unsupported_parts(src), [])
        tok = new_object_token()
        img_dir = os.path.join(self.tmp, "img")
        html = load_docx_to_html(src, image_dir=img_dir, object_token=tok)
        self.assertNotIn("KUTU METNİ", html)  # metin kutusu yazısı paragrafa karışmaz
        self.assertEqual(len(re.findall(rf"efos-{tok}-nesne-\d+", html)), 3)
        out = os.path.join(self.tmp, "cikti.docx")
        html2 = html.replace("Giriş paragrafı.", "Giriş paragrafı düzenlendi.")
        save_html_to_docx(html2, out, source_path=src, object_token=tok)
        with zipfile.ZipFile(out) as zf:
            xml = zf.read("word/document.xml").decode("utf-8")
            names = zf.namelist()
        self.assertIn("düzenlendi", xml)
        self.assertEqual(xml.count("<c:chart "), 1)
        self.assertEqual(xml.count("KUTU METNİ"), 2)  # Choice + Fallback, çoğalmadan
        self.assertEqual(xml.count("<pic:pic"), 1)
        self.assertIn("word/charts/chart1.xml", names)
        ids = re.findall(r'docPr id="(\d+)"', xml)
        self.assertEqual(len(ids), len(set(ids)))

    def test_foreign_token_is_plain_image(self):
        from core.docx_engine import load_docx_to_html, save_html_to_docx

        src = os.path.join(self.tmp, "nesneli.docx")
        self._make_docx(src)
        html = load_docx_to_html(src, image_dir=os.path.join(self.tmp, "i"), object_token="aaaaaaaa")
        out = os.path.join(self.tmp, "c.docx")
        save_html_to_docx(html, out, source_path=src, object_token="bbbbbbbb")
        with zipfile.ZipFile(out) as zf:
            xml = zf.read("word/document.xml").decode("utf-8")
        self.assertNotIn("<c:chart ", xml)  # başka oturumun nesnesi: düz resim
        self.assertGreaterEqual(xml.count("<pic:pic"), 3)


class TestSlideShapes(unittest.TestCase):
    def test_shapes_and_roles(self):
        from core.pptx_engine import load_pptx

        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "g.pptx")
            _make_pptx_with_charts(path)
            slides = load_pptx(path, with_shapes=True, image_dir=os.path.join(tmp, "img"))
            kinds = [v.kind for v in slides[0].shapes]
            self.assertIn("chart", kinds)
            self.assertIn("text", kinds)
            roles = {v.role for v in slides[0].shapes}
            self.assertIn("title", roles)
            chart = next(v for v in slides[0].shapes if v.kind == "chart")
            self.assertEqual(chart.chart.kind, "bar")
            self.assertAlmostEqual(chart.x, 1 / 13.333, places=2)
            self.assertAlmostEqual(slides[0].aspect, 13.333 / 7.5, places=2)
            # Çizim hata vermeden çalışmalı
            from PyQt6.QtCore import QRectF
            from PyQt6.QtGui import QImage, QPainter

            from ui.slide_render import paint_slide, slide_thumbnail

            img = QImage(640, 360, QImage.Format.Format_ARGB32)
            p = QPainter(img)
            paint_slide(p, QRectF(0, 0, 640, 360), slides[1], 2)
            p.end()
            self.assertFalse(slide_thumbnail(slides[0], 1).isNull())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
