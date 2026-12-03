# UPI Fraud Alerts Dashboard

An interactive Streamlit dashboard for exploring UPI transaction, alert, fraud, and false-positive metrics.

## Features

- Filter data by date, transaction source, status, type, device, SI flag, and alert rule
- Compare transaction, alert, fraud, and false-positive metrics
- View daily trends, time-of-day risk, device and transaction-type summaries
- Use individual alert rules when an alert record contains multiple rules
- Compare month-over-month and recent 7-day results

## Requirements

- Python 3.9 or newer
- The packages listed in `requirements.txt`

## Setup

Create and activate a virtual environment, then install the dependencies:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

On macOS or Linux:

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

## Run

Start the dashboard from the repository root:

```bash
streamlit run app.py
```

Streamlit will print a local URL, normally `http://localhost:8501`.

## Data

The dashboard reads `upi fraud transaction alerts dashboard.xlsx` from the repository root. The workbook contains aggregate UPI transaction and fraud metrics; no direct customer identifiers are displayed by the app.

Review the data source and obtain appropriate approval before using it or redistributing it. Replace the workbook with an approved data source that follows the same sheet structure when needed.

## Project files

- `app.py` - Streamlit dashboard application
- `requirements.txt` - Python dependencies
- `upi fraud transaction alerts dashboard.xlsx` - dashboard data source