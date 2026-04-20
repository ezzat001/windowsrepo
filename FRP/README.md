# Call Campaign Dashboard

Dark analytics dashboard for cold calling data. Reads a CSV exported from your dialer.

## Project structure

```
call_dashboard/
├── app.py               ← Flask app + data logic
├── requirements.txt
├── templates/
│   └── dashboard.html   ← Jinja2 template
└── data/
    └── calls.csv        ← Drop your CSV here (default path)
```

## CSV expected columns

| Column                   | Description                                      |
|--------------------------|--------------------------------------------------|
| Call: Start Date         | Date of the call (YYYY-MM-DD or M/D/YYYY)        |
| Campaign: Name           | Campaign name — blank = Inbound/Manual           |
| App User: Full Name      | Agent name — blank row = dial only (no convo)    |
| Call Disposition: Name   | Lead, Not Interested, Voicemail, etc.            |
| Call: Contact Id         | Unique contact identifier                        |
| Contact: City            | City of the contact                              |

## Setup

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Drop your CSV in the data/ folder (or set CSV_PATH env var)
mkdir data
cp /path/to/your/export.csv data/calls.csv

# 3. Run
python app.py
# → http://localhost:5000
```

## Changing the CSV path

```bash
# Option A: env var
CSV_PATH=/path/to/report.csv python app.py

# Option B: edit the default in app.py line 9
CSV_PATH = "data/calls.csv"
```

## Django integration

To embed this into GoRemote later:
1. Copy the data processing logic from `app.py` into a Django view.
2. Move `dashboard.html` to your Django `templates/` folder.
3. Replace the `/api/data` fetch URL with your Django endpoint.
4. Pass `campaigns`, `agents`, `dispositions`, `dates` from the Django view context.
