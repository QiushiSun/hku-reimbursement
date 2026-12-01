#!/usr/bin/env python3
"""Fill the HKU Shanghai 报销申请单 from its blank template, at the XML level.

openpyxl drops the form's checkbox controls on save, so this script edits the
package parts directly: item rows, merges, totals, control anchors, checkbox
states, number formats and a one-page A4 print setup.

Use it for a fresh form only. Once the claimant has edited the form in Excel
(signature picture, own wording), patch that file instead of regenerating it.
Manifest "signature_from" (optional) names a previous filled form whose single
picture (the signature in J7) is copied into the new form.

Usage: python3 hkush_fill_form.py MANIFEST.json [--out PATH] [--force]
"""
import argparse
import json
import os
import re
import sys
import zipfile
from decimal import Decimal
from xml.sax.saxutils import escape

FIRST = 11           # first item row of the template
OLD_NEXT = 17        # first row after the template's 3 item groups (合计)
ROW_HT = Decimal("15.75")
OLD_ITEM_HT = Decimal("15.75") * 5 + Decimal("13.75")
LABELS = {"对公转账", "对私转账", "银行转账", "现金", "办公费", "低值易耗品", "交通费", "其他"}


def cell(ref, s, value=None, kind="n"):
    if value is None:
        return f'<c r="{ref}" s="{s}"/>'
    if kind == "str":
        return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
    if kind == "sst":
        return f'<c r="{ref}" s="{s}" t="s"><v>{value}</v></c>'
    return f'<c r="{ref}" s="{s}"><v>{value}</v></c>'


def copy_signature(src, parts, order):
    """Copy the one picture anchored above the item rows (the signature) from another filled form."""
    drawing = src.read("xl/drawings/drawing1.xml").decode()
    pics = re.findall(r"<xdr:twoCellAnchor[^>]*>(?:(?!</xdr:twoCellAnchor>).)*?<xdr:pic>.*?</xdr:twoCellAnchor>", drawing, re.S)
    assert len(pics) == 1, f"signature_from should hold exactly one picture, found {len(pics)}"
    pic = pics[0]
    row = int(re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", pic, re.S).group(1))
    assert row < FIRST - 1, "the signature picture must sit above the item rows"
    rid = re.search(r'r:embed="(rId\d+)"', pic).group(1)
    rels = src.read("xl/drawings/_rels/drawing1.xml.rels").decode()
    rel = re.search(rf'<Relationship\b[^>]*\bId="{rid}"[^>]*/>', rels).group(0)
    media = re.search(r'Target="\.\./media/([^"]+)"', rel).group(1)
    ext = media.rsplit(".", 1)[1].lower()
    assert "xl/drawings/_rels/drawing1.xml.rels" not in parts and f"xl/media/{media}" not in parts
    parts[f"xl/media/{media}"] = src.read(f"xl/media/{media}")
    parts["xl/drawings/_rels/drawing1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{media}"/>'
        "</Relationships>").encode()
    order += ["xl/drawings/_rels/drawing1.xml.rels", f"xl/media/{media}"]
    drawing_new = parts["xl/drawings/drawing1.xml"].decode()
    parts["xl/drawings/drawing1.xml"] = drawing_new.replace("</xdr:wsDr>", pic.replace(f'r:embed="{rid}"', 'r:embed="rId1"') + "</xdr:wsDr>", 1).encode()
    ct = parts["[Content_Types].xml"].decode()
    if f'Extension="{ext}"' not in ct:
        ctype = {"png": "image/png", "jpeg": "image/jpeg", "jpg": "image/jpeg"}[ext]
        ct = ct.replace("<Default ", f'<Default Extension="{ext}" ContentType="{ctype}"/><Default ', 1)
    parts["[Content_Types].xml"] = ct.encode()


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("manifest")
    ap.add_argument("--out", help="output path (default: manifest form_xlsx)")
    ap.add_argument("--force", action="store_true", help="overwrite an existing form (drops edits made in Excel)")
    a = ap.parse_args()

    base = os.path.dirname(os.path.abspath(a.manifest))
    m = json.load(open(a.manifest, encoding="utf-8"))
    path = lambda p: p if os.path.isabs(p) else os.path.normpath(os.path.join(base, p))
    src, dst = path(m["form_template"]), a.out or path(m["form_xlsx"])
    for key in ("form_template", "signature_from"):
        if m.get(key) and not os.path.isfile(path(m[key])):
            sys.exit(f"{key} not found: {path(m[key])}")
    if os.path.exists(dst) and not a.force:
        sys.exit(f"{dst} exists; pass --force to overwrite it (this drops any edits made in Excel)")

    groups = m["groups"]
    assert [g["n"] for g in groups] == list(range(1, len(groups) + 1)), "groups must be numbered 1..N in order"
    items = [(g.get("date"), g["qty"], g.get("unit_price"), g["desc"], g["invoice_line"], g["amount"]) for g in groups]
    for _, qty, price, _, _, amount in items:
        if price is not None:
            assert Decimal(price) * qty == Decimal(amount), (price, qty, amount)
    total = sum(Decimal(it[5]) for it in items)
    check_on = set(m["checkboxes_on"])
    assert check_on <= LABELS, check_on - LABELS
    shift = 2 * len(items) - (OLD_NEXT - FIRST)
    shift_pt = ROW_HT * 2 * len(items) - OLD_ITEM_HT

    zin = zipfile.ZipFile(src)
    parts = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    order = [i.filename for i in zin.infolist()]

    def shift_row(n):
        return n + shift if n >= OLD_NEXT else n

    def shift_ref(ref):
        col, row = re.fullmatch(r"([A-Z]+)(\d+)", ref).groups()
        return f"{col}{shift_row(int(row))}"

    # styles: integer 数量 (clone of xf 46) and accounting 单价 (clone of xf 22)
    styles = parts["xl/styles.xml"].decode()
    mx = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles, re.S)
    xfs = re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", mx.group(2), re.S)
    assert len(xfs) == int(mx.group(1))

    def clone_xf(xf, fmt_id):
        xf = re.sub(r'numFmtId="\d+"', f'numFmtId="{fmt_id}"', xf, count=1)
        if "applyNumberFormat" in xf:
            return re.sub(r'applyNumberFormat="\d"', 'applyNumberFormat="1"', xf, count=1)
        return xf.replace("<xf ", '<xf applyNumberFormat="1" ', 1)

    qty_s, price_s = len(xfs), len(xfs) + 1
    styles = (styles[:mx.start()] + f'<cellXfs count="{len(xfs) + 2}">'
              + mx.group(2) + clone_xf(xfs[46], 1) + clone_xf(xfs[22], 164) + "</cellXfs>" + styles[mx.end():])
    parts["xl/styles.xml"] = styles.encode()

    # each item group uses the shared strings 原币/RMB once
    sis = [re.sub(r"<[^>]+>", "", x) for x in re.findall(r"<si>(.*?)</si>", parts["xl/sharedStrings.xml"].decode(), re.S)]
    assert sis[17] == "原币" and sis[18] == "RMB", "template shared strings 17/18 are no longer 原币/RMB"
    sst, n = re.subn(r'(<sst\b[^>]*?\scount=")(\d+)(")',
                     lambda x: f"{x.group(1)}{int(x.group(2)) + shift}{x.group(3)}", parts["xl/sharedStrings.xml"].decode(), count=1)
    assert n == 1
    parts["xl/sharedStrings.xml"] = sst.encode()

    s1 = parts["xl/worksheets/sheet1.xml"].decode()
    sd0, sd1 = s1.index("<sheetData>") + len("<sheetData>"), s1.index("</sheetData>")
    rows = re.findall(r"<row [^>]*?(?:/>|>.*?</row>)", s1[sd0:sd1], re.S)
    assert "".join(rows) == s1[sd0:sd1]
    out_rows = []
    for row in rows:
        r = int(re.match(r'<row r="(\d+)"', row).group(1))
        if r < FIRST:
            out_rows.append(row)
        elif r == FIRST:
            for i, (date, qty, price, line1, line2, amount) in enumerate(items):
                top, bot = FIRST + 2 * i, FIRST + 2 * i + 1
                attrs = 'spans="1:12" s="19" customFormat="1" ht="15.75" customHeight="1"'
                out_rows.append(
                    f'<row r="{top}" {attrs}>' + cell(f"A{top}", 110, i + 1) + cell(f"B{top}", 15, 17, "sst")
                    + cell(f"C{top}", 16) + cell(f"D{top}", 16) + cell(f"E{top}", 17) + cell(f"F{top}", 79, line1, "str")
                    + "".join(cell(f"{c}{top}", 80) for c in "GHI") + cell(f"J{top}", 81)
                    + cell(f"K{top}", 111, amount) + cell(f"L{top}", 18) + "</row>")
                out_rows.append(
                    f'<row r="{bot}" {attrs}>' + cell(f"A{bot}", 110) + cell(f"B{bot}", 20, 18, "sst")
                    + cell(f"C{bot}", 21, date, "str") + cell(f"D{bot}", qty_s, qty)
                    + (cell(f"E{bot}", price_s, price) if price else cell(f"E{bot}", 22))
                    + cell(f"F{bot}", 82, line2, "str") + "".join(cell(f"{c}{bot}", 83) for c in "GHI")
                    + cell(f"J{bot}", 84) + cell(f"K{bot}", 112) + cell(f"L{bot}", 18) + "</row>")
        elif r >= OLD_NEXT:
            row = re.sub(r'<row r="(\d+)"', lambda x: f'<row r="{shift_row(int(x.group(1)))}"', row, count=1)
            out_rows.append(re.sub(r'<c r="([A-Z]+\d+)"', lambda x: f'<c r="{shift_ref(x.group(1))}"', row))
    data = "".join(out_rows)
    total_row, pay_row, remark_row = shift_row(17), shift_row(18), shift_row(19)
    last_item = FIRST + 2 * len(items) - 1
    data, n1 = re.subn(rf'<c r="K{total_row}" s="(\d+)"><f>SUM\(K11:K16\)</f><v>[^<]*</v></c>',
                       rf'<c r="K{total_row}" s="\1"><f>SUM(K{FIRST}:K{last_item})</f><v>{total}</v></c>', data)
    data, n2 = re.subn(rf'<c r="K{pay_row}" s="(\d+)"><f>K17</f><v>[^<]*</v></c>',
                       rf'<c r="K{pay_row}" s="\1"><f>K{total_row}</f><v>{total}</v></c>', data)
    data, n3 = re.subn(rf'<c r="C{remark_row}" s="(\d+)"/>',
                       lambda x: cell(f"C{remark_row}", x.group(1), m["remark"], "str"), data)
    assert (n1, n2, n3) == (1, 1, 1), (n1, n2, n3)
    s1 = s1[:sd0] + data + s1[sd1:]

    mm = re.search(r'<mergeCells count="(\d+)">(.*?)</mergeCells>', s1, re.S)
    merges = re.findall(r'<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"/>', mm.group(2))
    assert len(merges) == int(mm.group(1))
    kept = []
    for x, y in merges:
        rx, ry = int(re.sub(r"[A-Z]", "", x)), int(re.sub(r"[A-Z]", "", y))
        if FIRST <= rx < OLD_NEXT:
            assert ry < OLD_NEXT
            continue
        assert (rx < FIRST and ry < FIRST) or rx >= OLD_NEXT, (x, y)
        kept.append(f"{shift_ref(x)}:{shift_ref(y)}")
    for i in range(len(items)):
        top, bot = FIRST + 2 * i, FIRST + 2 * i + 1
        kept += [f"A{top}:A{bot}", f"K{top}:K{bot}", f"F{top}:J{top}", f"F{bot}:J{bot}"]
    s1 = (s1[:mm.start()] + f'<mergeCells count="{len(kept)}">' + "".join(f'<mergeCell ref="{k}"/>' for k in kept)
          + "</mergeCells>" + s1[mm.end():])
    s1 = re.sub(r'<dimension ref="A1:L(\d+)"/>', lambda x: f'<dimension ref="A1:L{shift_row(int(x.group(1)))}"/>', s1)
    s1 = re.sub(r'<selection activeCell="([A-Z]+\d+)" sqref="([A-Z]+\d+):([A-Z]+\d+)"/>',
                lambda x: f'<selection activeCell="{shift_ref(x.group(1))}" sqref="{shift_ref(x.group(2))}:{shift_ref(x.group(3))}"/>', s1)

    # print setup: A4 portrait, the whole form scaled onto one page, centered
    assert "<sheetPr" not in s1 and "<pageSetup " not in s1
    s1 = s1.replace("<dimension ", '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ', 1)
    s1, n = re.subn(r"<pageMargins [^>]*/>", '<printOptions horizontalCentered="1"/>'
                    '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>'
                    '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="1"/>', s1, count=1)
    assert n == 1

    def shift_xdr_rows(xml):
        return re.sub(r"<xdr:row>(\d+)</xdr:row>",
                      lambda x: f"<xdr:row>{int(x.group(1)) + shift if int(x.group(1)) >= OLD_NEXT - 1 else x.group(1)}</xdr:row>", xml)

    c0, c1 = s1.index("<controls>"), s1.index("</controls>")
    s1 = s1[:c0] + shift_xdr_rows(s1[c0:c1]) + s1[c1:]
    parts["xl/worksheets/sheet1.xml"] = s1.encode()
    parts["xl/drawings/drawing1.xml"] = shift_xdr_rows(parts["xl/drawings/drawing1.xml"].decode()).encode()

    labels = {}

    def fix_shape(x):
        shape = x.group(0)
        sid = re.search(r'id="_x0000_s(\d+)"', shape).group(1)
        label = re.sub(r"<[^>]+>", "", re.search(r"<v:textbox.*?</v:textbox>", shape, re.S).group(0)).strip()
        labels[sid] = label
        anchor = re.search(r"<x:Anchor>\s*([\d,\s]+)</x:Anchor>", shape)
        nums = [int(v) for v in anchor.group(1).split(",")]
        if nums[2] >= OLD_NEXT - 1:
            nums[2] += shift
            nums[6] += shift
            shape = shape.replace(anchor.group(1), ", ".join(map(str, nums)))
            shape = re.sub(r"margin-top:([\d.]+)pt", lambda y: f"margin-top:{Decimal(y.group(1)) + shift_pt}pt", shape, count=1)
        checked = "<x:Checked>" in shape
        if label in check_on and not checked:
            assert "   <x:NoThreeD/>" in shape, f"unexpected VML layout for checkbox {label}"
            shape = shape.replace("   <x:NoThreeD/>", "   <x:Checked>1</x:Checked>\n   <x:NoThreeD/>", 1)
        if label not in check_on and checked:
            shape = re.sub(r"\s*<x:Checked>1</x:Checked>", "", shape)
        return shape

    vml = re.sub(r"<v:shape .*?</v:shape>", fix_shape, parts["xl/drawings/vmlDrawing1.vml"].decode(), flags=re.S)
    parts["xl/drawings/vmlDrawing1.vml"] = vml.encode()
    assert set(labels.values()) == LABELS, labels
    rels = dict(re.findall(r'Id="(rId\d+)" Type="[^"]+/ctrlProp" Target="\.\./ctrlProps/(ctrlProp\d+\.xml)"',
                           parts["xl/worksheets/_rels/sheet1.xml.rels"].decode()))
    for shape_id, rid in re.findall(r'<control shapeId="(\d+)" r:id="(rId\d+)"', s1):
        name = "xl/ctrlProps/" + rels[rid]
        xml = parts[name].decode().replace(' checked="Checked"', "")
        if labels[shape_id] in check_on:
            assert 'objectType="CheckBox" ' in xml, name
            xml = xml.replace('objectType="CheckBox" ', 'objectType="CheckBox" checked="Checked" ', 1)
        parts[name] = xml.encode()

    # drop calcChain and force a full recalculation on open
    order.remove("xl/calcChain.xml")
    parts["[Content_Types].xml"] = re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', "", parts["[Content_Types].xml"].decode()).encode()
    parts["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship Id="rId\d+" Type="[^"]+/calcChain" Target="calcChain.xml"/>', "",
                                                 parts["xl/_rels/workbook.xml.rels"].decode()).encode()
    assert '<calcPr calcId="191029"/>' in parts["xl/workbook.xml"].decode(), "template calcPr changed"
    parts["xl/workbook.xml"] = parts["xl/workbook.xml"].decode().replace(
        '<calcPr calcId="191029"/>', '<calcPr calcId="191029" fullCalcOnLoad="1"/>').encode()

    if m.get("signature_from"):
        copy_signature(zipfile.ZipFile(path(m["signature_from"])), parts, order)

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, parts[name])
    print(f"{dst}: {len(items)} groups, total {total}, checked {sorted(check_on)}")


if __name__ == "__main__":
    main()
