"""CI ekran denetimi için grafikli örnek Word / Excel / PowerPoint dosyaları üretir."""

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "tests"))

from test_charts_and_preservation import TestDocxObjects, _make_pptx_with_charts, _make_xlsx_with_charts  # noqa: E402


def main(out: str) -> None:
    os.makedirs(out, exist_ok=True)
    _make_pptx_with_charts(os.path.join(out, "ornek_sunu.pptx"))
    _make_xlsx_with_charts(os.path.join(out, "ornek_tablo.xlsx"))
    t = TestDocxObjects()
    t.tmp = out
    t._make_docx(os.path.join(out, "ornek_belge.docx"))
    print("örnekler:", sorted(os.listdir(out)))


if __name__ == "__main__":
    main(sys.argv[1])
