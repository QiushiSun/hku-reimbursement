#!/usr/bin/env python3
"""HKU Departmental reimbursement builder.

Reads a JSON manifest describing a reimbursement claim and produces three files
in the manifest's base_dir:
  <out_prefix>_Reimbursement_Summary.xlsx   – itemized summary (openpyxl)
  <out_prefix>_Reimbursement_Summary.pdf    – summary table (reportlab)
  <out_prefix>_Supporting_Documents.pdf     – every source doc merged, Letter size,
                                              each page labeled with its source filename

Usage:  python3 build_reimbursement.py manifest.json

Manifest schema — see references/departmental.md. Key fields:
  base_dir, out_prefix, title, subtitle, rates{CUR:rate}, notes[], payee[3], claimant,
  prepend_docs[], groups[ {group, lines[ {desc,date,currency,amount,basis?,docs[]} ]} ]
  doc = {label, file, pages}   pages: "all" | "image" | [0-based ints]
Amounts convert to HKD at rates[currency]; card statement stays only as payment proof.
"""
import os, sys, json, tempfile, shutil
import fitz
from PIL import Image

CUR_SYMBOL = {"USD": "US$", "HKD": "HK$", "RMB": "RMB ", "CNY": "RMB ", "EUR": "€", "GBP": "£", "JPY": "¥"}

def fmt_orig(cur, amt):
    s = CUR_SYMBOL.get(cur, cur + " ")
    return f"{s}{amt:,.2f}" if s.endswith(("$", "€", "£", "¥")) else f"{s}{amt:,.2f}"

def money(x):
    return f"{x:,.2f}"

def load(mpath):
    with open(mpath, encoding="utf-8") as f:
        m = json.load(f)
    if m.get("rewrite_pdf_images"):
        raise ValueError("rewrite_pdf_images is unsupported because it can corrupt embedded PDFs; use image_compress for screenshots")
    base = m.get("base_dir", ".")
    m["base_dir"] = base if os.path.isabs(base) else os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(mpath)), base))
    return m

def compute(m):
    """Attach hkd to each line; return groups with subtotals + grand total."""
    rates = m["rates"]
    grand = 0.0
    for g in m["groups"]:
        sub = 0.0
        for ln in g["lines"]:
            r = rates[ln["currency"]]
            ln["_hkd"] = round(ln["amount"] * r, 2)
            ln.setdefault("basis", f"{CUR_SYMBOL.get(ln['currency'], ln['currency']).strip()} x {r}")
            sub = round(sub + ln["_hkd"], 2)
        g["_sub"] = sub
        grand = round(grand + sub, 2)
    m["_grand"] = grand
    return m

# ------------------------------------------------------------------ COVER (reportlab)
def build_cover(m, out_pdf):
    from reportlab.lib.pagesizes import letter
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

    NAVY, LIGHT, YELLOW = colors.HexColor("#1F3864"), colors.HexColor("#D9E1F2"), colors.HexColor("#FFF2CC")
    st = getSampleStyleSheet()
    title_s = ParagraphStyle("t", parent=st["Title"], fontSize=15, leading=18, spaceAfter=2, textColor=NAVY)
    sub_s = ParagraphStyle("s", parent=st["Normal"], fontSize=8, leading=11, textColor=colors.HexColor("#404040"))
    cell = ParagraphStyle("c", parent=st["Normal"], fontSize=7.5, leading=9)
    cellb = ParagraphStyle("cb", parent=st["Normal"], fontSize=7.5, leading=9, fontName="Helvetica-Bold")
    header_s = ParagraphStyle("ch", parent=cellb, textColor=colors.white)
    cellb_r = ParagraphStyle("cbr", parent=cellb, alignment=2)  # TA_RIGHT
    note = ParagraphStyle("n", parent=st["Normal"], fontSize=7.3, leading=10, spaceAfter=3, textColor=colors.HexColor("#333"))
    def P(t, s=cell): return Paragraph(str(t), s)

    header = [P(h, header_s) for h in ["#", "Group", "Expense Item", "Date / Period", "Original", "Amount (HKD)"]]
    rows = [header]
    cmds = [("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (4, 0), (5, -1), "RIGHT"),
            ("ALIGN", (0, 0), (0, -1), "CENTER"), ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#AAB0BB")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]
    n = 1
    for g in m["groups"]:
        for ln in g["lines"]:
            rows.append([P(n), P(g["group"]), P(ln["desc"]), P(ln["date"]),
                         P(fmt_orig(ln["currency"], ln["amount"])), P(money(ln["_hkd"]))]); n += 1
        if len(g["lines"]) > 1:
            ri = len(rows)
            rows.append([P(f"Subtotal — {g['group']}", cellb_r), P(""), P(""), P(""), P(""), P(money(g["_sub"]), cellb)])
            cmds += [("BACKGROUND", (0, ri), (-1, ri), LIGHT), ("SPAN", (0, ri), (4, ri))]
    gi = len(rows)
    rows.append([P("GRAND TOTAL (HKD)", cellb_r), P(""), P(""), P(""), P(""), P(money(m["_grand"]), cellb)])
    cmds += [("BACKGROUND", (0, gi), (-1, gi), YELLOW), ("SPAN", (0, gi), (4, gi))]

    tbl = Table(rows, colWidths=[16, 66, 205, 74, 66, 58], repeatRows=1)
    tbl.setStyle(TableStyle(cmds))
    story = [Paragraph(m["title"], title_s), Paragraph(m["subtitle"], sub_s), Spacer(1, 8), tbl, Spacer(1, 8)]
    for nt in m.get("notes", []):
        story.append(Paragraph(nt, note))
    if m.get("payee"):
        story.append(Paragraph("<b>Payee bank account</b> — " + " · ".join(m["payee"]) + ".", note))
    doc = SimpleDocTemplate(out_pdf, pagesize=letter, leftMargin=34, rightMargin=34, topMargin=30, bottomMargin=64)
    doc.build(story)

# ------------------------------------------------------------------ XLSX (openpyxl)
def build_xlsx(m, out_xlsx):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    NAVY, LIGHT, YELLOW = "1F3864", "D9E1F2", "FFF2CC"
    wb = Workbook(); ws = wb.active; ws.title = "Summary"
    thin = Side(style="thin", color="AAB0BB"); border = Border(thin, thin, thin, thin)
    wrap = Alignment(wrap_text=True, vertical="top"); rightA = Alignment(horizontal="right", vertical="top")
    cols = ["Group", "Claimant", "Expense Item", "Date / Period", "Original Amount", "Amount (HKD)", "HKD Basis", "Files"]
    for i, w in enumerate([15, 11, 42, 20, 15, 13, 26, 46], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def merged(r, text, bold=False, size=11, italic=False, color="000000", h=None):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws.cell(r, 1, text); c.font = Font(bold=bold, size=size, italic=italic, color=color)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        if h: ws.row_dimensions[r].height = h

    merged(1, m["title"], bold=True, size=14, color=NAVY)
    merged(2, m["subtitle"], italic=True, size=9, color="404040")
    r = 3
    for nt in m.get("notes_plain", m.get("notes", [])):
        import re as _re, html as _html
        merged(r, _html.unescape(_re.sub("<[^>]+>", "", nt)), italic=True, size=8, color="404040", h=40); r += 1
    r += 1
    HR = r
    for i, h in enumerate(cols, 1):
        c = ws.cell(HR, i, h); c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = border
    r += 1

    def line_row(r, g, ln):
        files = "; ".join(os.path.basename(d["file"]) if "/" not in d["file"] else d["file"] for d in ln["docs"])
        vals = [g, m.get("claimant", ""), ln["desc"], ln["date"], fmt_orig(ln["currency"], ln["amount"]), ln["_hkd"], ln["basis"], files]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v); c.border = border; c.alignment = rightA if i == 6 else wrap
            if i == 6: c.number_format = "#,##0.00"

    def sub_row(r, label, hkd):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = ws.cell(r, 1, label); c.font = Font(bold=True); c.alignment = rightA
        for i in range(1, 9):
            ws.cell(r, i).fill = PatternFill("solid", fgColor=LIGHT); ws.cell(r, i).border = border
        hc = ws.cell(r, 6, hkd); hc.font = Font(bold=True); hc.number_format = "#,##0.00"; hc.alignment = rightA

    for g in m["groups"]:
        for ln in g["lines"]:
            line_row(r, g["group"], ln); r += 1
        if len(g["lines"]) > 1:
            sub_row(r, f"Subtotal — {g['group']}", g["_sub"]); r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    gc = ws.cell(r, 1, "GRAND TOTAL (HKD)"); gc.font = Font(bold=True, size=11); gc.alignment = rightA
    for i in range(1, 9):
        ws.cell(r, i).fill = PatternFill("solid", fgColor=YELLOW); ws.cell(r, i).border = border
    tc = ws.cell(r, 6, m["_grand"]); tc.font = Font(bold=True, size=11); tc.number_format = "#,##0.00"; tc.alignment = rightA
    r += 2
    if m.get("payee"):
        c = ws.cell(r, 1, "Payee bank account"); c.font = Font(bold=True, color="FFFFFF")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        for i in range(1, 4): ws.cell(r, i).fill = PatternFill("solid", fgColor=NAVY)
        r += 1
        for i, v in enumerate(m["payee"], 1): ws.cell(r, i, v).border = border
    wb.save(out_xlsx)

# ------------------------------------------------------------------ MERGED PDF (fitz)
MARGIN_X, TOP, BOTTOM = 34, 28, 744
FOOT_LINE_Y, FOOT_TEXT_Y = 754, 766

def ascii_foot(s):
    for a, b in (("—", "-"), ("–", "-"), ("→", "->"), ("…", "..."), ("’", "'"), ("‘", "'"), ("·", "-"), ("×", "x")):
        s = s.replace(a, b)
    return s

def _compress_image(path, rect, opts, tmpdir, idx):
    """Downscale a placed screenshot to `dpi` at its printed size and re-encode as JPEG.
    opts = {"dpi": 150, "quality": 85} or None/absent to embed the original untouched."""
    if not opts:
        return path
    dpi, q = opts.get("dpi", 175), opts.get("quality", 85)
    im = Image.open(path)
    tw = min(im.width, max(1, int(round(rect.width / 72.0 * dpi))))  # never upscale
    th = max(1, int(round(im.height * tw / im.width)))
    im = im.convert("RGB").resize((tw, th), Image.LANCZOS)
    out = os.path.join(tmpdir, f"img{idx}.jpg")
    im.save(out, format="JPEG", quality=q, optimize=True, progressive=True)
    return out

def build_merged(m, cover_pdf, out_pdf, include_cover=False):
    base = m["base_dir"]
    content = fitz.Rect(MARGIN_X, TOP, 612 - MARGIN_X, BOTTOM)
    cw, ch = content.width, content.height

    def fit(w0, h0):
        s = min(cw / w0, ch / h0); nw, nh = w0 * s, h0 * s
        x = content.x0 + (cw - nw) / 2; y = content.y0 + (ch - nh) / 2
        return fitz.Rect(x, y, x + nw, y + nh)

    # ordered doc list: (optional cover), prepend_docs, then every line's docs
    docs = []
    if include_cover:
        docs.append({"label": f"{m['title']} — Summary", "file": cover_pdf, "pages": "all", "_abs": cover_pdf})
    for d in m.get("prepend_docs", []):
        docs.append({**d, "_abs": os.path.join(base, d["file"])})
    for g in m["groups"]:
        for ln in g["lines"]:
            for d in ln["docs"]:
                docs.append({**d, "_abs": os.path.join(base, d["file"])})

    out = fitz.open(); cache = {}; labels = []
    default_c = m.get("image_compress")
    tmpdir = tempfile.mkdtemp(prefix="reimb_img_")
    for i, d in enumerate(docs):
        path = d["_abs"]; pages = d["pages"]; base_name = os.path.basename(d["file"])
        if pages == "image":
            im = Image.open(path); w0, h0 = im.size
            pg = out.new_page(width=612, height=792)
            r = fit(w0, h0)
            pg.insert_image(r, filename=_compress_image(path, r, d.get("compress", default_c), tmpdir, i),
                            keep_proportion=True)
            labels.append(f"{d['label']} | file: {base_name}")
        else:
            src = cache.setdefault(path, fitz.open(path))
            idxs = list(range(src.page_count)) if pages == "all" else pages
            for j, pno in enumerate(idxs):
                sp = src[pno]; pg = out.new_page(width=612, height=792)
                pg.show_pdf_page(fit(sp.rect.width, sp.rect.height), src, pno)
                tag = f" ({j+1}/{len(idxs)})" if len(idxs) > 1 else ""
                labels.append(f"{d['label']}{tag} | file: {base_name}")

    N = out.page_count
    for idx, pg in enumerate(out):
        pg.draw_line(fitz.Point(MARGIN_X, FOOT_LINE_Y), fitz.Point(612 - MARGIN_X, FOOT_LINE_Y), color=(0.6, 0.6, 0.6), width=0.5)
        right = f"Page {idx+1} of {N}"; fs = 7.5
        rw = fitz.get_text_length(right, fontname="helv", fontsize=fs)
        avail = (612 - 2 * MARGIN_X) - rw - 12
        lab = ascii_foot(labels[idx])
        while fitz.get_text_length(lab, fontname="helv", fontsize=fs) > avail and fs > 6:
            fs -= 0.5; rw = fitz.get_text_length(right, fontname="helv", fontsize=fs); avail = (612 - 2 * MARGIN_X) - rw - 12
        while fitz.get_text_length(lab, fontname="helv", fontsize=fs) > avail and len(lab) > 20:
            lab = lab[:-4] + "..."
        pg.insert_text(fitz.Point(MARGIN_X, FOOT_TEXT_Y), lab, fontsize=fs, fontname="helv", color=(0.3, 0.3, 0.3))
        pg.insert_text(fitz.Point((612 - MARGIN_X) - rw, FOOT_TEXT_Y), right, fontsize=7.5, fontname="helv", color=(0.3, 0.3, 0.3))
    out.save(out_pdf, deflate=True, garbage=4)
    shutil.rmtree(tmpdir, ignore_errors=True)
    return N

# ------------------------------------------------------------------ main
def main(mpath):
    m = compute(load(mpath))
    base = m["base_dir"]; pref = m["out_prefix"]
    cover = os.path.join(base, m.get("out_summary_pdf", f"{pref}_Reimbursement_Summary.pdf"))
    xlsx = os.path.join(base, m.get("out_summary_xlsx", f"{pref}_Reimbursement_Summary.xlsx"))
    merged = os.path.join(base, m.get("out_merged_pdf", f"{pref}_Supporting_Documents.pdf"))
    build_cover(m, cover)
    build_xlsx(m, xlsx)
    n = build_merged(m, cover, merged, include_cover=m.get("merged_include_cover", False))
    print(f"GRAND TOTAL (HKD): {m['_grand']:,.2f}")
    for g in m["groups"]:
        print(f"  {g['group']:<16} {g['_sub']:>12,.2f}")
    print(f"Wrote:\n  {xlsx}\n  {cover}\n  {merged}  ({n} pages)")

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "manifest.json")
