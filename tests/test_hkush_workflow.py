"""Exercise supporting-document builds with synthetic fixtures, without Excel."""

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

import fitz
import openpyxl
from PIL import Image, ImageDraw


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "hkush_build_supporting_pdf.py"
INVOICE_NUMBER = "00000000000000000001"


class SupportingWorkflowTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="hkush-workflow-test-")
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.run_folder = self.folder / "run"
        self.run_folder.mkdir()

    def write_pdf(self, name, text):
        with fitz.open() as pdf:
            page = pdf.new_page(width=595.28, height=841.89)
            page.insert_font(fontname="cjk", fontbuffer=fitz.Font("china-s").buffer)
            page.insert_text((36, 60), text, fontname="cjk", fontsize=12)
            pdf.save(self.folder / name)

    def write_image(self, name, label):
        with Image.new("RGB", (320, 600), "white") as image:
            draw = ImageDraw.Draw(image)
            draw.rectangle((10, 10, 309, 589), outline="black", width=2)
            draw.text((24, 32), f"{label}\nSynthetic test data\nAmount: 123.45", fill="black")
            image.save(self.folder / name)

    def make_claim(self, pending=False, invoice_amount="123.45", include_form=True):
        # This fixture has only the cells consumed by the supporting builder.
        # It is not a replacement for the official form template.
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "报销申请单"
        sheet["A11"] = 1
        sheet["F11"] = "Synthetic office supplies"
        sheet["K11"] = 123.45
        sheet["C12"] = "待补" if pending else "2026-01-15"
        sheet["F12"] = "支付记录和发票待补" if pending else f"发票 {INVOICE_NUMBER}"
        workbook.save(self.folder / "form.xlsx")
        workbook.close()

        self.write_image("order.png", "Order")
        if not pending:
            self.write_image("payment.png", "Payment")
            self.write_pdf("invoice.pdf", "SYNTHETIC TEST INVOICE\n"
                           f"Invoice number: {INVOICE_NUMBER}\nTotal: ￥{invoice_amount}")
        if include_form:
            self.write_pdf("form.pdf", "报销申请单\nSynthetic form fixture")
            timestamp = (self.folder / "form.xlsx").stat().st_mtime + 1
            os.utime(self.folder / "form.pdf", (timestamp, timestamp))

        manifest = {
            "form_xlsx": "form.xlsx",
            "form_pdf": "form.pdf",
            "supporting_pdf": "supporting.pdf",
            "invoice_zip": "invoices.zip",
            "pdf_title": "Synthetic supporting documents",
            "groups": [{
                "n": 1,
                "title": "Synthetic office supplies",
                "orders": ["order.png"],
                "payment": None if pending else "payment.png",
                "invoice": None if pending else "invoice.pdf",
            }],
        }
        self.manifest = self.folder / "manifest.json"
        self.manifest.write_text(json.dumps(manifest, ensure_ascii=False), encoding="utf-8")
        self.originals = {path: path.read_bytes() for path in self.folder.iterdir() if path.is_file()}

    def run_builder(self, *arguments):
        return subprocess.run(
            [sys.executable, "-B", str(SCRIPT), str(self.manifest), *arguments],
            cwd=self.run_folder, capture_output=True, text=True, encoding="utf-8", timeout=30,
        )

    def assert_sources_unchanged(self):
        for path, original in self.originals.items():
            with self.subTest(source=path.name):
                self.assertEqual(path.read_bytes(), original)

    def test_supporting_pdf_and_invoice_zip_preserve_sources(self):
        self.make_claim()
        result = self.run_builder("--zip")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

        with fitz.open(self.folder / "supporting.pdf") as pdf:
            self.assertEqual(pdf.page_count, 3)
            self.assertIn("报销申请单", pdf[0].get_text())
            self.assertEqual(len(pdf[1].get_images()), 2)
            self.assertIn("SYNTHETIC TEST INVOICE", pdf[2].get_text())
            for page in pdf:
                self.assertAlmostEqual(page.rect.width, 595.28, places=2)
                self.assertAlmostEqual(page.rect.height, 841.89, places=2)
            for page_number in (1, 2):
                text = pdf[page_number].get_text()
                self.assertIn("123.45", text)
                self.assertIn(INVOICE_NUMBER, text)
                self.assertIn(f"第 {page_number + 1} 页 / 共 3 页", text)

        with zipfile.ZipFile(self.folder / "invoices.zip") as archive:
            self.assertEqual(archive.namelist(), ["invoice.pdf"])
            self.assertEqual(archive.read("invoice.pdf"), self.originals[self.folder / "invoice.pdf"])
        self.assert_sources_unchanged()

    def test_pending_documents_render_placeholders_without_zip(self):
        self.make_claim(pending=True, include_form=False)
        result = self.run_builder("--no-form-page", "--zip")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertFalse((self.folder / "invoices.zip").exists())

        with fitz.open(self.folder / "supporting.pdf") as pdf:
            self.assertEqual(pdf.page_count, 2)
            self.assertIn("支付记录待补", pdf[0].get_text())
            self.assertIn("发票待补", pdf[1].get_text())
            self.assertEqual(len(pdf[0].get_images()), 1)
            self.assertEqual(len(pdf[1].get_images()), 0)
        self.assert_sources_unchanged()

    def test_invoice_amount_mismatch_fails_before_outputs(self):
        self.make_claim(invoice_amount="124.45", include_form=False)
        result = self.run_builder("--no-form-page", "--zip")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("124.45", result.stderr)
        self.assertIn("123.45", result.stderr)
        self.assertFalse((self.folder / "supporting.pdf").exists())
        self.assertFalse((self.folder / "invoices.zip").exists())
        self.assert_sources_unchanged()


if __name__ == "__main__":
    unittest.main()
