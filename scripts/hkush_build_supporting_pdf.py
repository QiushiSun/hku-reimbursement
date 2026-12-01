#!/usr/bin/env python3
"""Build the HKU Shanghai supporting-documents PDF (报销附件).

Page 1 is the Excel export of the filled form (manifest "form_pdf", when present).
Each form row then gets one A4 page with its order screenshot(s) beside the
payment record, followed by the invoice alone on the next page. Amount, date and
invoice line come from the filled form; every invoice's number and total are
checked against the form before anything is written.

An order document may be an image or a one-page PDF, given as a path or as
{"file": ..., "caption": ...}. A group with "separate_pages": true puts each
order document and the payment record on a page of its own (for A4 receipts
that would be unreadable at half width). Up to three documents share one row;
four or more (e.g. three order screenshots plus the payment record) fill two
rows with aligned columns. A missing payment record or invoice is drawn as a
dashed 待补 box, the invoice on a page of its own, so the PDF can be built
before those documents arrive.

Usage: python3 hkush_build_supporting_pdf.py MANIFEST.json [--out PATH] [--zip]
"""
import argparse
import io
import json
import os
import re
import zipfile
from decimal import Decimal

import fitz
import openpyxl
from fontTools import subset as ft_subset
from fontTools.ttLib import TTFont
from PIL import Image, ImageOps

PENDING_PAYMENT = "支付记录待补"
PENDING_INVOICE = "发票待补"
INVOICE_REF = (595, 397)       # page size of most archived invoices (全电发票), pt
W, H = 595.28, 841.89          # A4 portrait, pt
MX = 36
HEAD1_Y, HEAD2_Y, HEAD_RULE_Y = 52, 70, 80
CAPTION_Y, IMG_TOP, CONTENT_BOTTOM = 98, 106, 794
ROW_GAP = 18                   # two-row layout: first-row bottom to second-row caption baseline
FOOT_RULE_Y, FOOT_Y = 806, 820
IMG_DPI, IMG_MIN_PX, JPEG_QUALITY = 200, 600, 85
DARK, GRAY, LIGHT = (0.1, 0.1, 0.1), (0.38, 0.38, 0.38), (0.78, 0.78, 0.78)


def read_form(path):
    ws = openpyxl.load_workbook(path, data_only=True)["报销申请单"]
    rows, r = [], 11
    while isinstance(ws[f"A{r}"].value, int):
        rows.append({"n": ws[f"A{r}"].value, "desc": ws[f"F{r}"].value,
                     "amount": Decimal(str(ws[f"K{r}"].value)).quantize(Decimal("0.01")),
                     "date": ws[f"C{r + 1}"].value, "inv_line": ws[f"F{r + 1}"].value})
        r += 2
    return rows


def invoice_facts(path):
    text = "".join(p.get_text() for p in fitz.open(path))
    numbers = set(re.findall(r"(?<!\d)\d{20}(?!\d)", text))
    amounts = [Decimal(a.replace(",", "")) for a in re.findall(r"[¥￥]\s*([\d,]+\.\d{2})", text)]
    assert len(numbers) == 1, (path, numbers)
    return numbers.pop(), max(amounts)   # 价税合计 is the largest ¥ amount on the invoice


def doc_file(d):
    return d if isinstance(d, str) or d is None else d["file"]


def doc_size(p):
    if p.lower().endswith(".pdf"):
        r = fitz.open(p)[0].rect
        return r.width, r.height
    return ImageOps.exif_transpose(Image.open(p)).size


def check(rows, groups, path):
    assert [r["n"] for r in rows] == [g["n"] for g in groups], ("form rows vs manifest groups", [r["n"] for r in rows])
    for r, g in zip(rows, groups):
        evidence = [doc_file(o) for o in g["orders"]] + [g.get("payment")]
        for rel in evidence + [g.get("invoice")]:
            assert rel is None or os.path.isfile(path(rel)), rel
        for rel in evidence:
            if rel and rel.lower().endswith(".pdf"):
                assert fitz.open(path(rel)).page_count == 1, f"{rel}: order documents must be one-page PDFs"
        in_form = re.search(r"\d{20}", r["inv_line"] or "")
        if g.get("invoice"):
            number, total = invoice_facts(path(g["invoice"]))
            assert in_form and in_form.group(0) == number, (r["n"], r["inv_line"], number)
            assert total == r["amount"], (r["n"], total, r["amount"])
        else:
            assert in_form is None and "发票待补" in r["inv_line"], (r["n"], r["inv_line"])
        if not g.get("payment"):
            assert "支付记录" in r["inv_line"], (r["n"], r["inv_line"])


def page_specs(rows, groups, lead_pages, path):
    specs = []
    for r, g in zip(rows, groups):
        orders, pay, inv = g["orders"], g.get("payment"), g.get("invoice")
        default = lambda i: f"订单截图 {i}/{len(orders)}" if len(orders) > 1 else "订单截图"
        slots = [(o.get("caption") if isinstance(o, dict) and o.get("caption") else default(i), doc_file(o))
                 for i, o in enumerate(orders, 1)]
        slots.append(("支付记录", pay))
        sub = "    ".join(x for x in (f"费用日期 {r['date']}" if r["date"] else None, r["inv_line"]) if x)
        title = g.get("title") or r["desc"]
        for page_slots in ([[s] for s in slots] if g.get("separate_pages") else [slots]):
            specs.append({"kind": "evidence", "row": r, "title": title, "sub": sub, "slots": page_slots,
                          "sources": [rel for _, rel in page_slots if rel]})
        if inv:
            n_inv = fitz.open(path(inv)).page_count
            for k in range(n_inv):
                specs.append({"kind": "invoice", "row": r, "title": title, "sub": r["inv_line"], "file": inv, "page": k,
                              "sources": [inv], "part": f" ({k + 1}/{n_inv})" if n_inv > 1 else ""})
        else:
            specs.append({"kind": "invoice", "row": r, "title": title, "sub": r["inv_line"], "file": None, "page": 0,
                          "sources": []})
    n = len(specs)
    for i, s in enumerate(specs, 1):
        s["head"] = f"{s['row']['n']}  {s['title']}"
        s["amount"] = f"¥{s['row']['amount']:,.2f}"
        s["foot_left"] = "来源：" + ("；".join(os.path.basename(p) for p in s["sources"]) or PENDING_INVOICE) + s.get("part", "")
        s["foot_right"] = f"第 {i + lead_pages} 页 / 共 {n + lead_pages} 页"
    return specs


def subset_font(buffer, text):
    font = TTFont(io.BytesIO(buffer))
    opts = ft_subset.Options()
    opts.notdef_outline = True
    opts.hinting = False
    sub = ft_subset.Subsetter(options=opts)
    sub.populate(unicodes={ord(c) for c in set(text)})
    sub.subset(font)
    out = io.BytesIO()
    font.save(out)
    return out.getvalue()


def jpeg_bytes(path, width_pt):
    im = ImageOps.exif_transpose(Image.open(path))
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    px = min(im.width, max(IMG_MIN_PX, round(width_pt / 72 * IMG_DPI)))
    if px < im.width:
        im = im.resize((px, round(im.height * px / im.width)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=JPEG_QUALITY, optimize=True)
    return buf.getvalue()


class Writer:
    def __init__(self, font_buffer):
        self.buffer = font_buffer
        self.font = fitz.Font(fontbuffer=font_buffer)

    def text(self, page, x, y, s, size, color=DARK, align="left"):
        if align != "left":
            w = self.font.text_length(s, fontsize=size)
            x = x - w if align == "right" else x - w / 2
        page.insert_text((x, y), s, fontname="cjk", fontsize=size, color=color)

    def fit(self, s, size, max_w, min_size):
        while self.font.text_length(s, fontsize=size) > max_w and size > min_size:
            size -= 0.25
        while self.font.text_length(s, fontsize=size) > max_w:
            s = s[:-2] + "…"
        return s, size


def evidence_layout(sizes):
    """(rect, caption baseline) per document: one row for up to three, else two rows."""
    k = len(sizes)
    if k <= 3:
        gap = 16 if k == 2 else 12
        slot_w = (W - 2 * MX - gap * (k - 1)) / k
        avail_h = CONTENT_BOTTOM - IMG_TOP
        out = []
        for i, (w0, h0) in enumerate(sizes):
            scale = min(slot_w / w0, avail_h / h0)
            x0 = MX + i * (slot_w + gap) + (slot_w - w0 * scale) / 2
            out.append((fitz.Rect(x0, IMG_TOP, x0 + w0 * scale, IMG_TOP + h0 * scale), CAPTION_Y))
        return out
    cols = (k + 1) // 2
    gap, cap_gap = (16 if cols == 2 else 12), IMG_TOP - CAPTION_Y
    max_w = (W - 2 * MX - gap * (cols - 1)) / cols
    row_h = (CONTENT_BOTTOM - IMG_TOP - ROW_GAP - cap_gap) / 2
    scales = [min(max_w / w0, row_h / h0) for w0, h0 in sizes]
    cell_w = max(w0 * s for (w0, _), s in zip(sizes, scales))
    left = (W - cols * cell_w - gap * (cols - 1)) / 2
    out, top = [], IMG_TOP
    for row in (range(cols), range(cols, k)):
        for c, i in enumerate(row):
            (w0, h0), s = sizes[i], scales[i]
            x0 = left + c * (cell_w + gap) + (cell_w - w0 * s) / 2
            out.append((fitz.Rect(x0, top, x0 + w0 * s, top + h0 * s), top - cap_gap))
        top += max(sizes[i][1] * scales[i] for i in row) + ROW_GAP + cap_gap
    return out


def source_pdf(rel, path, sources_open):
    """Flatten annotations in memory before importing page content."""
    if rel not in sources_open:
        src = fitz.open(path(rel))
        src.bake(annots=True, widgets=True)
        sources_open[rel] = src
    return sources_open[rel]


def draw_page(doc, wr, spec, path, sources_open):
    page = doc.new_page(width=W, height=H)
    page.insert_font(fontname="cjk", fontbuffer=wr.buffer)
    wr.text(page, W - MX, HEAD1_Y, spec["amount"], 12, align="right")
    amount_w = wr.font.text_length(spec["amount"], fontsize=12)
    head, size = wr.fit(spec["head"], 12, W - 2 * MX - amount_w - 16, 9)
    wr.text(page, MX, HEAD1_Y, head, size)
    wr.text(page, MX, HEAD2_Y, spec["sub"], 9, GRAY)
    page.draw_line((MX, HEAD_RULE_Y), (W - MX, HEAD_RULE_Y), color=LIGHT, width=0.6)

    if spec["kind"] == "evidence":
        slots = spec["slots"]
        real = [rel for _, rel in slots if rel]
        ref = doc_size(path(real[0])) if real else (1320, 2868)
        sizes = [doc_size(path(rel)) if rel else ref for _, rel in slots]
        for (caption, rel), (rect, caption_y) in zip(slots, evidence_layout(sizes)):
            wr.text(page, rect.x0 + rect.width / 2, caption_y, caption, 9, GRAY, align="center")
            if rel and rel.lower().endswith(".pdf"):
                page.show_pdf_page(rect, source_pdf(rel, path, sources_open), 0)
                page.draw_rect(rect, color=LIGHT, width=0.5)
            elif rel:
                page.insert_image(rect, stream=jpeg_bytes(path(rel), rect.width))
                page.draw_rect(rect, color=LIGHT, width=0.5)
            else:
                page.draw_rect(rect, color=GRAY, width=0.8, dashes="[4 3] 0")
                wr.text(page, rect.x0 + rect.width / 2, rect.y0 + rect.height / 2, PENDING_PAYMENT, 11, GRAY, align="center")
    elif spec["file"]:
        src = source_pdf(spec["file"], path, sources_open)
        sp = src[spec["page"]].rect
        avail = fitz.Rect(MX, IMG_TOP - 10, W - MX, CONTENT_BOTTOM)
        scale = min(avail.width / sp.width, avail.height / sp.height)
        page.show_pdf_page(fitz.Rect(avail.x0, avail.y0, avail.x0 + sp.width * scale, avail.y0 + sp.height * scale), src, spec["page"])
    else:
        avail = fitz.Rect(MX, IMG_TOP - 10, W - MX, CONTENT_BOTTOM)
        scale = min(avail.width / INVOICE_REF[0], avail.height / INVOICE_REF[1])
        rect = fitz.Rect(avail.x0, avail.y0, avail.x0 + INVOICE_REF[0] * scale, avail.y0 + INVOICE_REF[1] * scale)
        page.draw_rect(rect, color=GRAY, width=0.8, dashes="[4 3] 0")
        wr.text(page, rect.x0 + rect.width / 2, rect.y0 + rect.height / 2, PENDING_INVOICE, 11, GRAY, align="center")

    page.draw_line((MX, FOOT_RULE_Y), (W - MX, FOOT_RULE_Y), color=LIGHT, width=0.6)
    wr.text(page, W - MX, FOOT_Y, spec["foot_right"], 7.5, GRAY, align="right")
    right_w = wr.font.text_length(spec["foot_right"], fontsize=7.5)
    left, size = wr.fit(spec["foot_left"], 7, W - 2 * MX - right_w - 16, 6)
    wr.text(page, MX, FOOT_Y, left, size, GRAY)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("manifest")
    ap.add_argument("--out", help="output path (default: manifest supporting_pdf)")
    ap.add_argument("--zip", nargs="?", const="", default=None, metavar="PATH",
                    help="also write the flat invoice zip (default: next to --out if given, else manifest invoice_zip)")
    ap.add_argument("--no-form-page", action="store_true", help="build without the form PDF even if the manifest names one")
    a = ap.parse_args()
    base = os.path.dirname(os.path.abspath(a.manifest))
    m = json.load(open(a.manifest, encoding="utf-8"))
    path = lambda p: p if os.path.isabs(p) else os.path.normpath(os.path.join(base, p))
    groups, form_xlsx = m["groups"], path(m["form_xlsx"])
    out = a.out or path(m["supporting_pdf"])

    rows = read_form(form_xlsx)
    check(rows, groups, path)
    form_pdf = None
    if m.get("form_pdf") and not a.no_form_page:
        if not os.path.exists(path(m["form_pdf"])):
            raise SystemExit(f"{path(m['form_pdf'])} not found: export it with hkush_export_form_pdf.py, or pass --no-form-page")
        form_pdf = fitz.open(path(m["form_pdf"]))
        assert form_pdf.page_count == 1 and "报销申请单" in form_pdf[0].get_text(), m["form_pdf"]
        assert os.path.getmtime(path(m["form_pdf"])) >= os.path.getmtime(form_xlsx), \
            "form PDF is older than the xlsx: re-export it with hkush_export_form_pdf.py first"
    specs = page_specs(rows, groups, 1 if form_pdf else 0, path)

    full = fitz.Font("china-s")
    text = "".join(s["head"] + s["amount"] + s["sub"] + s["foot_left"] + s["foot_right"]
                   + "".join(c for c, _ in s.get("slots", [])) for s in specs) + PENDING_PAYMENT + PENDING_INVOICE + "…"
    missing = sorted({c for c in text if not c.isspace() and not full.has_glyph(ord(c))})
    assert not missing, f"font lacks glyphs: {missing}"
    wr = Writer(subset_font(full.buffer, text))

    doc, sources_open = fitz.open(), {}
    if form_pdf:
        doc.insert_pdf(form_pdf)
    for spec in specs:
        draw_page(doc, wr, spec, path, sources_open)
    doc.set_metadata({"title": m.get("pdf_title", "报销附件")})
    doc.save(out, garbage=4, deflate=True)
    print(f"{doc.page_count} pages, {os.path.getsize(out) / 1e6:.2f} MB -> {out}")

    if a.zip is not None:
        default = os.path.join(os.path.dirname(os.path.abspath(out)), os.path.basename(m["invoice_zip"])) if a.out else path(m["invoice_zip"])
        zpath = a.zip or default
        invoices = [g["invoice"] for g in groups if g.get("invoice")]
        names = [os.path.basename(p) for p in invoices]
        assert len(set(names)) == len(names), "invoice file names must be unique"
        if not invoices:
            print("no invoices yet: zip not written")
        else:
            with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
                for p in invoices:
                    z.write(path(p), arcname=os.path.basename(p))
            print(f"{len(invoices)} invoices -> {zpath}")


if __name__ == "__main__":
    main()
