# B2B Contract Generator (Fairview Flexi-rental Schedule)

Local web app that fills in the Fairview *Flexi-rental / Contract Hire Schedule* and exports it to PDF
with the exact original layout (Microsoft Word does the PDF export).

## Features
- Form for every field in the schedule (hirer, addresses, postcode boxes, contacts, insurance,
  services Yes/No/N/A, hire charges, vehicles, additional details, signatures).
- **Quick setup**: enter number of vehicles, price per vehicle per week, weeks and start date –
  weekly net/VAT/gross, end date, initial payment, number of instalments, payment day and totals fill in automatically.
- Saved customers with contract history (open PDF, load into form).
- **Finance tab** per customer: weekly payment schedule per contract (e.g. `18.12.2026 - 24.12.2026`),
  net / VAT / gross, running totals, CSV download and print.

## Requirements
- Windows with Microsoft Word installed
- Python 3.10+ with `lxml` (`pip install lxml`) – only needed to rebuild the template

## Run
Double-click **`Start Contract App.bat`** – it opens http://127.0.0.1:8765. Keep the black window open while working.

Generated PDFs go to `Generated Contracts/<Customer>/`, customer data to `contract-app/data/contracts.db`
(both are git-ignored – they contain customer details).

## Files
| File | Purpose |
|---|---|
| `contract-app/app.py` | local web server, storage (SQLite) |
| `contract-app/generator.py` | fills `template.docx`, Word → PDF |
| `contract-app/fields.py` | every field and where it sits in the document |
| `contract-app/build_template.py` | rebuilds `template.docx` from an original filled-in contract |
| `contract-app/static/index.html` | the interface |

If the contract layout changes, rebuild the template:
`python contract-app/build_template.py "path/to/new contract.docx"` (field positions in `fields.py` may need updating).
