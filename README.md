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

## Supabase (cloud memory)
Customers, contracts and PDFs can be stored in Supabase instead of only on this PC.

1. Open `.env` in the project folder (git-ignored) and paste your Supabase personal access token
   (`SUPABASE_ACCESS_TOKEN=sbp_...`, from https://supabase.com/dashboard/account/tokens).
   Add `SUPABASE_PROJECT_REF=` if the account has more than one project.
2. Run `python contract-app/setup_supabase.py` – creates the tables (row level security on, no public access),
   a private `contracts` storage bucket, saves the project URL + secret key into `.env`, and copies existing local
   customers/contracts/PDFs up.
3. Restart the app – the header shows "Saved to Supabase (cloud)".

Without `.env` settings the app keeps everything in `contract-app/data/contracts.db`.


## Website (Vercel)

The same app runs on Vercel, password-protected, with everything stored in Supabase.

- Vercel has no Microsoft Word, so there the PDF is made by `contract-app/stamp.py`: it writes the values
  onto `stamp/blank.pdf` (Word's own render of the empty form, with Word's fonts) at the positions Word
  uses, which were measured from Word itself (`stamp/layout.json`). Tested letter by letter against
  Word's PDF of the same contract: every letter in the same place (within 0.1pt).
- A value Word would wrap onto a second line in its box is refused with a message, so a PDF from the
  site never differs from Word's.
- On the PC the app still uses Word itself.

**Vercel settings -> Environment Variables** (then redeploy):

| Name | Value |
|---|---|
| `SUPABASE_URL` | same as in `.env` |
| `SUPABASE_SERVICE_KEY` | same as in `.env` (secret - only ever in Vercel's settings) |
| `APP_PASSWORD` | a password of your choice; the browser asks for it (any user name) |

Without `APP_PASSWORD` the site stays locked.

**If the Word template changes**, re-measure on the PC (needs Word, about 5 minutes) and push the
updated `contract-app/stamp/` folder:

    cd contract-app
    python tools/build_stamp.py
    python tools/compare.py some_contract.json out_folder   # pixel + letter check against Word


## Vehicle lookup (Yardao)

Typing a registration in the vehicle table fills Make/Model from the Yardao fleet (either plate of a
private-plate vehicle works). Needs `YARDAO_API_KEY` in `.env` on the PC, and the same key in
Vercel's Environment Variables for the website.
