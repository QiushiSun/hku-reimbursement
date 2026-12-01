# HKU Reimbursement

A local agent skill that turns receipts, invoices, and payment records into HKU reimbursement documents.

## Workflows

| Workflow | Outputs | Guide |
| --- | --- | --- |
| HKU Departmental | Itemized XLSX, summary PDF, labeled supporting PDF | [HKU](references/departmental.md) |
| HKU Shanghai Site Purchases | Application XLSX, supporting PDF, invoice ZIP | [Shanghai](references/shanghai.md) |

**HKU Departmental** covers main-campus reimbursements, including conference expenses.

## Install

Requires **Python 3.10+**. For a default Codex installation:

```bash
git clone https://github.com/QiushiSun/hku-reimbursement.git "$HOME/.codex/skills/hku-reimbursement"
cd "$HOME/.codex/skills/hku-reimbursement"
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

The repository root is the skill folder. Dependencies are listed in [requirements.txt](requirements.txt).

## Usage

### With an agent

```text
Use $hku-reimbursement to prepare an HKU Departmental claim from /path/to/claim.
Use the exchange rates and eligible expense list I supplied.
```

For Shanghai purchases, also provide the compatible blank application template. Agent instructions are in [SKILL.md](SKILL.md).

### From the command line

Copy an [example manifest](examples/) into your claim folder, replace the synthetic entries, and supply the source documents. Run from the repository root:

```bash
# HKU Departmental
.venv/bin/python scripts/build_reimbursement.py /path/to/claim/reimbursement_manifest.json

# Shanghai purchases
.venv/bin/python scripts/hkush_fill_form.py /path/to/claim/reimbursement_manifest.json
.venv/bin/python scripts/hkush_build_supporting_pdf.py /path/to/claim/reimbursement_manifest.json --zip
```

Shanghai attachments require a reviewed application PDF; use `--no-form-page` for a draft without it. See the workflow guides for manifest fields and input requirements.

## Notes

- **Policy:** supply the current eligibility rules and exchange rates. This tool prepares documents; it does not approve or submit claims.
- **Privacy:** keep claim data outside the repository or in the ignored `claims/` directory. Receipts and official templates are not bundled.
- **Shanghai Site template:** requires the original application template described in the guide.
- **Review:** inspect generated PDFs before submission. Workflow guides document font, annotation, invoice-format, and overwrite limitations.

## Tests

```bash
.venv/bin/python -m unittest discover -s tests -v
```

Tests use synthetic documents and cover totals, paths, PDF assembly, invoice matching, placeholders, and stamps. Native Excel export and the official template are not covered.

## License

[MIT](LICENSE). Copyright (c) 2026 Qiushi Sun.
