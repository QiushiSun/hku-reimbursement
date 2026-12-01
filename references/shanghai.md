# HKU Shanghai purchase claims

This workflow uses RMB without currency conversion. It targets `Appendix A 报销申请单_上海市港大教育中心0629.xlsx`, obtained separately by the user. The original blank template is not bundled.

## Template and export boundaries

`hkush_fill_form.py` edits OOXML directly because saving the form with openpyxl can drop its checkbox controls. The adapter expects the original template's rows, styles, shared strings, controls, and calculation metadata. A visually similar or resaved workbook may be incompatible. Do not bypass a template assertion; adapt the script to a verified new template if necessary.

The application PDF is supplied separately. The optional `hkush_export_form_pdf.py` helper is for **macOS with Microsoft Excel**. It opens a read-only workbook in the user's actual Excel instance through AppleScript, exports it, and closes that workbook. It is not headless and may create a visible window or a macOS automation prompt. Run it only when desktop interaction is authorized. Background-only work can use an already exported PDF or `--no-form-page` for a draft.

## Organize and match

Use one subfolder per order or shop with descriptive, unique filenames for order records, payments, and invoices. Keep an existing inbox directory even when empty. Preserve established group numbering and append new groups; the filler requires consecutive `n` values from 1 to N.

Match each source by order number, amount, and invoice remarks. For Alipay merchant order numbers, a `T200P` prefix may need to be excluded when comparing with an order page. The order page is authoritative for SKU quantities; a payment record's `共N件` can be misleading. Use the payment record's charge date for pay-later orders.

Use short brand/product titles for PDF page headings and fuller descriptions in the form. Do not copy personal or banking fields from an unrelated claim.

## Manifest

Start from [the synthetic example](../examples/shanghai/manifest.json). All relative paths in this manifest resolve relative to its directory.

| Field | Meaning |
| --- | --- |
| `form_template` | Compatible blank application XLSX |
| `signature_from` | Optional previous form containing the user's authorized signature image above the item rows |
| `form_xlsx`, `form_pdf` | Filled application and reviewed one-page PDF |
| `supporting_pdf`, `invoice_zip` | Attachment PDF and flat invoice ZIP |
| `pdf_title` | Attachment PDF metadata title |
| `checkboxes_on` | Checked labels; all other supported boxes are unchecked |
| `remark` | Form remark |
| `groups` | Ordered invoice groups, one two-row form entry per group |

Supported checkbox labels are `对公转账`, `对私转账`, `银行转账`, `现金`, `办公费`, `低值易耗品`, `交通费`, and `其他`. Select them from the current claim instructions.

Each group contains:

- `n`, `date`, `qty`, `unit_price`, `amount`: use decimal strings for money. `unit_price` is `null` for multiple SKUs; describe them and use the total item count. When a unit price is present, `unit_price * qty` must equal `amount` exactly.
- `desc`, `invoice_line`, `title`: full description, invoice reference/status, and short page heading.
- `orders`: a list of paths or objects such as `{"file": "order.pdf", "caption": "Electronic receipt"}`. Each order/payment PDF must have one page; images are also supported.
- `payment`, `invoice`: file paths, or `null` while missing. Invoices may have multiple pages.
- `separate_pages`: optional boolean. Use `true` for full-page receipts that would be too small beside another document.

While a payment record is missing, set `date` to `待补`. Use `invoice_line` such as `发票待补`, `支付记录和发票待补`, or `发票 <verified 20-digit number>，支付记录待补` as appropriate. Missing payment records and invoices receive visible placeholders in the attachment PDF. Rebuild when evidence arrives.

## Build and update

1. Fill a fresh form:

   ```bash
   python /path/to/hku-reimbursement/scripts/hkush_fill_form.py /path/to/claim/reimbursement_manifest.json
   ```

   The filler refuses to overwrite an existing form without `--force`. After a claimant edits the form, preserve those edits: copy their wording into the manifest, set `signature_from` if needed, generate with `--out new-form.xlsx`, and compare cell values and the signature before replacing the edited form. Do not use `--force` as the default update path. The signature copier expects exactly one picture above the item rows, traditionally near J7.

2. Have the application reviewed, including any budget category or personal fields not populated by the script. Supply a one-page application PDF. When authorized to use Excel, the optional helper is:

   ```bash
   python /path/to/hku-reimbursement/scripts/hkush_export_form_pdf.py /path/to/claim/reimbursement_manifest.json
   ```

   Save and close the form first. The helper refuses while an Excel `~$` lock file exists. It uses an HFS output path because Excel for Mac may silently fail with POSIX paths, and keeps only the first exported page. Verify that this page contains the entire application. An `--out` destination must end in `.pdf` and be in a directory Excel can already write to.

3. Assemble attachments and invoices:

   ```bash
   python /path/to/hku-reimbursement/scripts/hkush_build_supporting_pdf.py /path/to/claim/reimbursement_manifest.json --zip
   ```

   The attachment PDF starts with the application PDF, then each group's order/payment page(s), followed by one page per invoice page. Up to three order/payment documents share one row; more documents use two rows. `separate_pages` overrides that layout. Screenshots are placed at 200 dpi.

   The builder checks group numbering against the XLSX and checks each invoice's number and total against the form. Its parser expects searchable text, exactly one distinct 20-digit number, and uses the largest amount following `¥` or `￥` as the total. Verify that assumption against the invoice; scanned or other formats need manual handling.

   A named `form_pdf` must exist, contain one page with the application title, and be at least as new as the XLSX. `--no-form-page` creates a draft without it. Preserve timestamps when copying an already verified claim folder; after editing an XLSX, re-export its PDF.

All three scripts accept `--out PATH`. For the supporting builder, bare `--zip` uses `invoice_zip`, or its basename next to `--out`; `--zip PATH` selects an explicit ZIP destination. Invoice filenames must be unique because the archive is flat. Missing invoices are omitted; if all are missing, no ZIP is written. Keep generated files separate from source evidence. Existing supporting PDFs, exports, and ZIPs may be replaced.

## Verification and archive

Render and inspect the form and representative attachment pages in the background, including long descriptions, Chinese glyphs, multi-image layouts, stamps, and missing-evidence placeholders. Check the invoice ZIP contents. PyMuPDF renders can verify the generated PDF, but do not establish native Excel compatibility for a different template.

Once the claim is complete, archive its manifest, source evidence, deliverables, the exact template used, and the script version together in a private location. Do not add the archive, signatures, or the institution's template to the public skill repository.
