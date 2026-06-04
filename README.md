# 🏊 SwimSafer NYC — Live Assessment Dashboard

An interactive Streamlit dashboard for tracking SwimSafer NYC assessment results. Upload your Excel file and get instant visualizations of pass/fail rates, trends, failure analysis, and assessor performance.

## Quick Start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run the dashboard
streamlit run app.py
```

The dashboard opens at `http://localhost:8501`. Upload your SwimSafer Excel file using the sidebar.

## Features

| Tab | What it shows |
|-----|--------------|
| **Overview** | Pass/fail bar charts, pass rate by stage, detailed breakdown table |
| **Timeline** | Monthly volume (stacked), pass rate trend line, monthly totals |
| **Locations** | Assessment distribution across swimming complexes |
| **Failure Analysis** | Per-stage failure reasons with bar chart, pie chart, and individual records |
| **Assessors** | Top 12 assessors by volume with pass/fail breakdown |

## Deploy to Streamlit Community Cloud (Free)

1. Push this folder to a GitHub repository
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Click **"New app"** → select your repo → set `app.py` as the main file
4. Click **Deploy**

Your dashboard will be live at `https://your-app.streamlit.app` — share the link with anyone.

## Connect to Google Sheets (Optional)

To auto-refresh from Google Sheets instead of uploading files manually:

1. Install: `pip install gspread google-auth`
2. Create a Google Cloud service account and share your sheet with it
3. Replace the file uploader in `app.py` with:

```python
import gspread
from google.oauth2.service_account import Credentials

creds = Credentials.from_service_account_file("credentials.json",
    scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
client = gspread.authorize(creds)
sheet = client.open("SwimSafer_NYC").sheet1
data = sheet.get_all_records()
```

Or use Streamlit's built-in `st.connection("gsheets")` with `streamlit-gsheets-connection`.

## File Structure

```
swimsafer_app/
├── app.py                  # Main dashboard application
├── requirements.txt        # Python dependencies
├── .streamlit/
│   └── config.toml         # Dark theme configuration
└── README.md               # This file
```

## Requirements

- Python 3.9+
- Your SwimSafer Excel file (.xlsx) with these sheets:
  - **Results (Replacable)** — assessment results with pass/fail status
  - **Stage 1–6** — failure reasons per stage (columns E–H)
