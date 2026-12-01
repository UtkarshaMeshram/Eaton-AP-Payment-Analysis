# Case A – AP payment analysis pipeline

## Run (one command)

```bash
pip install -r requirements.txt
python run_pipeline.py --input <path to the repo's input_data folder>
```

If this folder sits inside the case repo (`<repo>/submission_.../code`), `--input` can be left out: it defaults to `../../input_data`.

Each run rebuilds the following from the raw CSVs:

- `output/*.csv` and `output/ap_warehouse.sqlite`: the clean target model, KPI marts, DQ log and rejects
- `../Case_A_Results.xlsx`: refilled from `template/` (skip this with `--no-workbook`)

## Layers

| Layer | What happens |
|---|---|
| Extract | All six CSVs are read as text (BOM stripped, leading zeros kept, no type guessing). |
| Stage | Per-source parsing: SAP `YYYYMMDD` dates; Oracle `DD-MON-YYYY` and `MM/DD/YYYY` dates; thousands separators removed; vendor names trimmed. |
| Conform | One invoice model for SAP and Oracle (`invoice_key = ERP:ID`). Covers company code, currency, credit-memo sign, 1000× amount errors, vendor-key padding, due dates, FX to USD and duplicate flags. Payments are deduplicated, orphan references re-linked and future dates fixed. |
| Marts | `kpi_on_time_by_segment_month`, `kpi_on_time_by_company_month`, `duplicate_invoices`, `dq_log`, `row_counts`. |

## Tests (the run fails if any of these breaks)

- Loaded + rejected = source rows, for invoices and for payments.
- `invoice_key` and `payment_id` are unique.
- Every payment links to an invoice.
- The total payment value ties to the source.
- Every invoice has a segment, an FX rate and a USD amount.

## Main rules

These are also documented in `output/dq_log.csv` and in the workbook.

- **On time:** the sum of all payment lines on or before the due date is at least the invoice amount. Invoices are grouped by due month, Jan–Jun 2026. An invoice still unpaid after its due date counts as late at the 30-Jun-2026 extract date.
- **Kept out of the on-time denominator, but counted and reported:** credit memos, duplicate copies, and 1 invoice with no due date and no vendor terms.
- **Duplicates:** same vendor and amount, the same supplier invoice number after normalising (case, dashes, spaces, the INV/IN/BILL/TI prefix and leading zeros), and invoice dates no more than 5 days apart. The lowest internal ID is treated as the original.
- **USD:** local amount × `avg_rate` for the invoice month, after three fixes to the FX table. The duplicate EUR rate for 2026-03 is resolved, the inverted INR rate for 2026-04 is fixed, and the missing BRL rate for 2026-05 is interpolated.
