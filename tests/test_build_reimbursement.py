import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

import fitz
from openpyxl import load_workbook
from PIL import Image, ImageDraw


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_reimbursement.py"
SPEC = importlib.util.spec_from_file_location("build_reimbursement", SCRIPT)
builder = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(builder)


class ManifestTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(prefix="reimbursement-manifest-")
        self.addCleanup(self.directory.cleanup)
        self.path = Path(self.directory.name) / "manifest.json"

    def write_manifest(self, data):
        self.path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        return builder.load(self.path)

    def test_relative_base_dir_is_relative_to_manifest(self):
        manifest = self.write_manifest({"base_dir": "claim", "title": "示例"})
        self.assertEqual(manifest["base_dir"], str(self.path.parent / "claim"))
        self.assertEqual(manifest["title"], "示例")

    def test_base_dir_defaults_to_manifest_directory(self):
        manifest = self.write_manifest({})
        self.assertEqual(manifest["base_dir"], str(self.path.parent))

    def test_absolute_base_dir_is_preserved(self):
        absolute = str(self.path.parent / "claim")
        manifest = self.write_manifest({"base_dir": absolute})
        self.assertEqual(manifest["base_dir"], absolute)

    def test_image_rewrite_is_rejected_when_loading_manifest(self):
        for option in (True, {"quality": 80}):
            with self.subTest(option=option):
                with self.assertRaisesRegex(ValueError, "rewrite_pdf_images"):
                    self.write_manifest({"rewrite_pdf_images": option})


class CommandLineTest(unittest.TestCase):
    def test_synthetic_claim_totals_pages_and_sources(self):
        with tempfile.TemporaryDirectory(prefix="reimbursement-cli-") as directory:
            base = Path(directory)
            claim = base / "claim"
            claim.mkdir()
            elsewhere = base / "elsewhere"
            elsewhere.mkdir()

            for name, texts in (
                ("attendance.pdf", ["Attendance proof"]),
                ("invoice.pdf", ["Invoice part 1", "Invoice part 2"]),
                ("printing.pdf", ["Printing receipt"]),
            ):
                with fitz.open() as pdf:
                    for text in texts:
                        page = pdf.new_page(width=300, height=400)
                        page.insert_text((20, 30), text)
                    pdf.save(claim / name)
            with Image.new("RGB", (600, 200), (20, 70, 200)) as screenshot:
                ImageDraw.Draw(screenshot).text((20, 20), "Payment USD 12.34", fill="white")
                screenshot.save(claim / "payment.png")
            sources = {path: path.read_bytes() for path in claim.iterdir()}

            manifest = {
                "base_dir": "claim",
                "out_prefix": "Test",
                "title": "Synthetic reimbursement",
                "subtitle": "Test data only",
                "claimant": "Example Claimant",
                "rates": {"USD": 7.8, "HKD": 1.0},
                "image_compress": {"dpi": 100, "quality": 80},
                "prepend_docs": [{"label": "Attendance", "file": "attendance.pdf", "pages": "all"}],
                "groups": [{
                    "group": "HKU Departmental",
                    "lines": [
                        {"desc": "Registration", "date": "2026-01-01", "currency": "USD", "amount": 12.34,
                         "docs": [{"label": "Invoice", "file": "invoice.pdf", "pages": "all"},
                                  {"label": "Payment", "file": "payment.png", "pages": "image"}]},
                        {"desc": "Printing", "date": "2026-01-02", "currency": "HKD", "amount": 5.25,
                         "docs": [{"label": "Printing", "file": "printing.pdf", "pages": [0]}]},
                    ],
                }],
            }
            manifest_path = base / "manifest.json"
            manifest_path.write_text(json.dumps(manifest), encoding="utf-8")
            result = subprocess.run(
                [sys.executable, str(SCRIPT), str(manifest_path)],
                cwd=elsewhere, capture_output=True, text=True,
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("GRAND TOTAL (HKD): 101.50", result.stdout)

            workbook = load_workbook(claim / "Test_Reimbursement_Summary.xlsx", data_only=True)
            try:
                rows = list(workbook.active.iter_rows(values_only=True))
                amounts = {row[2]: row[5] for row in rows if row[2] in ("Registration", "Printing")}
                self.assertEqual(amounts, {"Registration": 96.25, "Printing": 5.25})
                subtotal = next(row[5] for row in rows if isinstance(row[0], str) and row[0].startswith("Subtotal"))
                total = next(row[5] for row in rows if row[0] == "GRAND TOTAL (HKD)")
                self.assertEqual(subtotal, 101.5)
                self.assertEqual(total, 101.5)
            finally:
                workbook.close()
            with fitz.open(claim / "Test_Reimbursement_Summary.pdf") as cover:
                self.assertEqual(len(cover), 1)
                self.assertIn("101.50", cover[0].get_text())
                headers = {"#", "Group", "Expense Item", "Date / Period", "Original", "Amount (HKD)"}
                colors = {span["text"]: span["color"]
                          for block in cover[0].get_text("dict")["blocks"] if "lines" in block
                          for line in block["lines"] for span in line["spans"]
                          if span["text"] in headers}
                self.assertEqual(colors, {header: 0xFFFFFF for header in headers})

            expected = [
                ("Attendance proof", "Attendance | file: attendance.pdf"),
                ("Invoice part 1", "Invoice (1/2) | file: invoice.pdf"),
                ("Invoice part 2", "Invoice (2/2) | file: invoice.pdf"),
                (None, "Payment | file: payment.png"),
                ("Printing receipt", "Printing | file: printing.pdf"),
            ]
            with fitz.open(claim / "Test_Supporting_Documents.pdf") as pdf:
                self.assertEqual(len(pdf), len(expected))
                for index, (content, footer) in enumerate(expected):
                    page = pdf[index]
                    self.assertEqual((page.rect.width, page.rect.height), (612, 792))
                    text = page.get_text()
                    if content:
                        self.assertIn(content, text)
                    else:
                        self.assertTrue(page.get_images())
                        red, green, blue = page.get_pixmap(alpha=False).pixel(306, 386)
                        self.assertLess(red, 80)
                        self.assertLess(green, 120)
                        self.assertGreater(blue, 120)
                    self.assertIn(footer, text)
                    self.assertIn(f"Page {index + 1} of 5", text)
            for path, original in sources.items():
                self.assertEqual(path.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
