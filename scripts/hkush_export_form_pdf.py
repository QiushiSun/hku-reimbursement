#!/usr/bin/env python3
"""Export sheet 1 of the filled HKU Shanghai form to a one-page PDF with Excel.

Excel for Mac is sandboxed: `save as` with a POSIX path reports success but
writes nothing, so the target goes in as an HFS path. Excel exports every sheet
of the workbook, so only page 1 (报销申请单) is kept. macOS may ask once to let
the terminal control Microsoft Excel.

Save and close the form in Excel first; the script refuses while Excel's lock
file (~$<name>) exists.

Usage: python3 hkush_export_form_pdf.py MANIFEST.json [--out PATH.pdf]
"""
import argparse
import json
import os
import subprocess
import time

import fitz

APPLESCRIPT = """
on run argv
	set xlsxPath to item 1 of argv
	set pdfHFS to (POSIX file (item 2 of argv)) as text
	with timeout of 300 seconds
		tell application "Microsoft Excel"
			set wb to open workbook workbook file name xlsxPath read only true
			save as (worksheet 1 of wb) filename pdfHFS file format PDF file format
			close wb saving no
		end tell
	end timeout
end run
"""


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("manifest")
    ap.add_argument("--out", help="output path (default: manifest form_pdf)")
    a = ap.parse_args()
    base = os.path.dirname(os.path.abspath(a.manifest))
    m = json.load(open(a.manifest, encoding="utf-8"))
    path = lambda p: p if os.path.isabs(p) else os.path.normpath(os.path.join(base, p))
    xlsx = path(m["form_xlsx"])
    out = os.path.abspath(os.path.expanduser(a.out)) if a.out else path(m["form_pdf"])
    if not out.lower().endswith(".pdf"):
        raise SystemExit(f"--out must be a .pdf file path, got {out}")
    folder, name = os.path.split(xlsx)
    if any(os.path.exists(os.path.join(folder, lock)) for lock in ("~$" + name, "~$" + name[2:])):
        raise SystemExit("the form is open in Excel: save and close it first")
    raw = os.path.splitext(out)[0] + ".excel-export.pdf"
    if os.path.exists(raw):
        os.remove(raw)

    subprocess.run(["osascript", "-", xlsx, raw], input=APPLESCRIPT, text=True, check=True, timeout=360)
    for _ in range(30):
        if os.path.exists(raw):
            break
        time.sleep(1)
    else:
        raise SystemExit(f"Excel wrote nothing to {raw} (sandbox write access to that folder?)")

    doc = fitz.open(raw)
    assert "报销申请单" in doc[0].get_text(), "page 1 of the Excel export is not the 报销申请单 sheet"
    doc.select([0])
    tmp = out + ".tmp.pdf"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()
    os.replace(tmp, out)
    os.remove(raw)
    print(f"1 page -> {out}")


if __name__ == "__main__":
    main()
