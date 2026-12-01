import importlib.util
from pathlib import Path
import tempfile
import unittest

import fitz


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "hkush_build_supporting_pdf.py"
SPEC = importlib.util.spec_from_file_location("hkush_build_supporting_pdf", SCRIPT)
builder = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(builder)


def red_pixels(page):
    samples = page.get_pixmap(colorspace=fitz.csRGB, alpha=False).samples
    return sum(r > 180 and g < 80 and b < 80
               for r, g, b in zip(samples[0::3], samples[1::3], samples[2::3]))


class StampImportTest(unittest.TestCase):
    def test_invoice_and_evidence_preserve_stamp_without_changing_source(self):
        with tempfile.TemporaryDirectory(prefix="hkush-stamp-test-") as directory:
            source = Path(directory) / "stamped.pdf"
            with fitz.open() as pdf:
                page = pdf.new_page(width=300, height=200)
                page.insert_text((20, 30), "Invoice content")
                stamp = page.add_stamp_annot(fitz.Rect(70, 70, 230, 130))
                stamp.set_colors(stroke=(1, 0, 0))
                stamp.update()
                pdf.save(source)
            original = source.read_bytes()
            with fitz.open(source) as pdf:
                self.assertGreater(red_pixels(pdf[0]), 50)

            writer = builder.Writer(fitz.Font("helv").buffer)
            for kind in ("invoice", "evidence"):
                with self.subTest(kind=kind):
                    spec = {"kind": kind, "head": "1 Test", "amount": "123.00",
                            "sub": "Stamp import", "foot_left": "stamped.pdf",
                            "foot_right": "Page 1", "file": source.name, "page": 0,
                            "slots": [("Order", source.name)]}
                    sources = {}
                    try:
                        with fitz.open() as output:
                            builder.draw_page(output, writer, spec,
                                              lambda rel: str(Path(directory) / rel), sources)
                            merged = output.tobytes()
                        self.assertEqual(source.read_bytes(), original)
                        with fitz.open(stream=merged, filetype="pdf") as pdf:
                            self.assertGreater(red_pixels(pdf[0]), 50)
                    finally:
                        for pdf in sources.values():
                            pdf.close()


if __name__ == "__main__":
    unittest.main()
