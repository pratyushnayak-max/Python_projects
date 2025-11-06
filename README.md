# Entry Portal

A simple Flask portal to collect entries with name, sangha name, age, phone, photo, and receipt image. Data is stored in SQLite and also appended to an Excel file (`submissions.xlsx`).

## Setup

```bash
# From project root
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Run

```bash
python app.py
```

Then open `http://localhost:5000` in your browser.

- Uploaded files are saved under `static/uploads/photos/` and `static/uploads/receipts/`.
- Database file: `data.sqlite3`
- Excel file: `submissions.xlsx`

## Notes
- First run will create the database table and Excel file with headers.
- The Excel file is appended on each successful submission.
- You can view submissions at `/list` and download the Excel at `/download/excel`.

