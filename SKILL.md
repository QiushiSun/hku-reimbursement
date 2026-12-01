---
name: hku-reimbursement
license: MIT
description: Prepare HKU Departmental reimbursement summaries and supporting PDFs for main-campus expenses, including conference claims, from local receipts, invoices, and payment records. Also supports HKU Shanghai purchase claims using the compatible application template. Use when assembling or checking a claim folder, not for general accounting or deciding reimbursement eligibility.
---

# HKU Reimbursement

Prepare claim documents from a verified manifest. The scripts run locally; claim submission is outside this skill.

## Select the workflow

- **HKU Departmental:** read [references/departmental.md](references/departmental.md). For main-campus reimbursements, including conference expenses. Produces an itemized XLSX, a summary PDF, and a Letter-size supporting PDF.
- **HKU Shanghai purchase claim:** read [references/shanghai.md](references/shanghai.md). Fills the compatible application template and assembles A4 supporting documents and an invoice ZIP.

Use the scripts relative to this skill directory. Prefer its `.venv/bin/python` when present; otherwise use an interpreter with [requirements.txt](requirements.txt) installed. No receipts, signatures, account information, or official blank templates are bundled. The [examples](examples/) contain synthetic configuration only.

## Establish the claim

1. Inventory the user-specified folder and read every relevant source document, including screenshots. Separate original evidence from generated outputs.
2. Match invoices, orders, receipts, and payments by identifiers, amount, currency, date, and payment method. For travel, record the venue and relevant trip endpoints before selecting rides.
3. Use the user's current instructions and supplied claim requirements for eligibility, exchange rates, payee details, and grouping. Ask only for material information that remains missing. A previous claim is not evidence of the current policy or account details.
4. Write `reimbursement_manifest.json` in the claim folder using the selected workflow's schema. Keep amounts and filenames traceable to the source evidence. Mark incomplete items as drafts or pending; do not invent missing details.

## Preserve evidence and edits

- Use a verified, valid source version. Do not alter issued receipts or letters to conceal an affiliation or change transaction details.
- Keep source documents unchanged. The Shanghai merger flattens visible annotations in memory when importing them; originals remain separate. The HKU Departmental merger needs a flattened working copy if source annotations carry evidence.
- Preserve manually edited application forms and signatures. Read the Shanghai update procedure before regenerating a form.
- Render and inspect artifacts in the background. The optional Excel export helper operates the user's actual desktop application; do not invoke it unless that interaction is authorized. Supply a separately exported application PDF or create a draft without it when appropriate.

## Verify before delivery

- Reconcile every claimed amount, currency, date, group subtotal, and grand total against the manifest and original documents. Check source mappings, not just arithmetic.
- Check page count, paper size, document order, labels, and page numbering. Render the summary/form and representative supporting pages; inspect all pages affected by unusual layouts or font issues. A successful script exit is not a layout check.
- For rides, compare each source receipt total with its summary line. For Shanghai invoices, keep the script's invoice-number and amount checks enabled and manually verify the source total.
- Report deliverable paths, the total, any missing evidence, and any checks that could not be completed. Deliver links without opening desktop apps.
