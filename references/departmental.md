# HKU Departmental

For HKU main-campus reimbursements, including conference expenses.

## Outputs and conventions

`scripts/build_reimbursement.py` creates three files in `base_dir`:

1. `<out_prefix>_Reimbursement_Summary.xlsx`: group, claimant, expense, date, original amount, HKD amount, conversion basis, and source filenames. Groups with multiple lines get subtotals.
2. `<out_prefix>_Reimbursement_Summary.pdf`: the summary table, notes, and optional payee details. Aim for one page when practical; long content can paginate.
3. `<out_prefix>_Supporting_Documents.pdf`: each source page fitted onto a Letter page, with a label, source filename, and page number in the footer.

This is a document layout, not an assertion of an official FEO requirement. Confirm the current claim requirements before choosing rates or eligible items. The builder uses a fixed rate per currency and rounds each converted line to two decimals, then sums those rounded values. A payment statement proves payment; it does not override a configured exchange rate.

For a claim using a venue-endpoint rule, verify that each selected ride starts or ends at the venue. Describe it as `to <venue>` or `from <venue>` only if that summary format is requested. Retain the complete receipt as evidence. Record receipt-embedded payment proof when applicable.

## Build

Copy [the synthetic manifest](../examples/departmental/manifest.json) into the claim folder and replace its entries. Run with the skill's Python environment:

```bash
python /path/to/hku-reimbursement/scripts/build_reimbursement.py /path/to/claim/reimbursement_manifest.json
```

`base_dir` defaults to the manifest's directory. A relative `base_dir` is resolved relative to that directory; absolute paths remain valid. Source files and output names resolve relative to `base_dir`. The directory must exist. Keep output filenames distinct from sources; the builder replaces existing output files.

## Manifest fields

| Field | Meaning |
| --- | --- |
| `base_dir` | Optional claim directory, default `.` relative to the manifest |
| `out_prefix` | Required prefix for default output filenames |
| `title`, `subtitle` | Summary heading and context |
| `claimant` | Verified claimant name; used in XLSX |
| `rates` | Currency-to-HKD rates supplied for the claim; include every currency used, including `HKD: 1` if needed |
| `payee` | Optional list of verified payee/bank/account strings; omit or use `[]` until confirmed |
| `notes` | Optional summary notes; simple `<b>...</b>` markup is supported |
| `notes_plain` | Optional XLSX-only version of the notes; otherwise tags are stripped from `notes` |
| `prepend_docs` | Optional documents before expense evidence, such as an acceptance letter or signed form |
| `groups` | Ordered groups with `group` and `lines` |
| `out_summary_xlsx`, `out_summary_pdf`, `out_merged_pdf` | Optional output names |
| `merged_include_cover` | Include the summary PDF in supporting documents; default `false` |
| `image_compress` | Optional screenshot compression settings, described below |

Each expense line has `desc`, `date`, `currency`, numeric `amount`, and ordered `docs`. `basis` is optional; it defaults to a short rate description. Store supporting documents in the required order, normally invoice, receipt, then payment proof. Avoid repeating a combined invoice/receipt unnecessarily.

Each document has:

```json
{
  "label": "Registration - Invoice",
  "file": "registration/invoice.pdf",
  "pages": "all"
}
```

`pages` is `"all"` for a whole PDF, `"image"` for an image, or a zero-based list such as `[0, 2]`. Source paths may include subdirectories. Ordering is optional summary, then `prepend_docs`, then each group's lines and their `docs` in manifest order.

## Compression and rendering limits

Use `"image_compress": {"dpi": 150, "quality": 85}` as a starting point for placed screenshots. Give small-print payment evidence a per-document override, such as `"compress": {"dpi": 200, "quality": 92}`. `"compress": null` embeds that image without recompression. Omit the top-level option to preserve all placed images.

The legacy `rewrite_pdf_images` option is rejected. Rewriting images inside imported PDFs previously damaged graphics-state references. Compress placed screenshots instead, then inspect the saved PDF; file-size targets depend on the claim's submission requirements.

The summary and footer use Helvetica. Use English/Latin summary text and ASCII footer labels and filenames. The footer normalizes common punctuation such as em dashes and arrows, but does not transliterate Chinese or other unsupported text. Check long labels for truncation.

PDF page imports do not carry annotation objects. If a stamp or filled field is an annotation, flatten a working copy with a suitable PDF tool, check its rendering against the original, and use that copy in the manifest. Keep the original file. This is separate from image recompression.

After building, check totals and source mappings, render the summary and supporting pages, and inspect footers and small print. Do not treat a one-page summary or a small file size as proof that all content is present.
