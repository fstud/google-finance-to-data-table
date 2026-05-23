# google-finance-to-data-table

Converts Google Finance portfolio PDFs into editable holdings and activity tables, then exports them to Excel or CSV.

The app uses `pdfplumber` by default and supports Adobe PDF Services as an optional higher-fidelity extractor. If Adobe extraction succeeds but the layout is not parser-friendly, the app automatically retries with `pdfplumber`.

## What it does

- Parses Google Finance `Investments` PDFs into holdings and lot-level tables
- Parses Google Finance `Activity` PDFs into trade history tables
- Lets you review and edit parsed data inside Streamlit
- Exports holdings and activity to CSV or Excel
- Supports optional Adobe PDF Services credentials from the UI or environment variables

## Important export requirement

Before printing from Google Finance, expand all holdings and all purchase lots that you want captured in the PDF. If the rows are collapsed in the browser, they will not exist in the PDF and cannot be recovered later.

Recommended export flow:

1. Open your Google Finance portfolio.
2. Go to `Investments`.
3. Expand every holding row and all visible purchase-lot details.
4. Print to PDF and save the file.
5. Go to `Activity`.
6. Print that page to a second PDF and save it.
7. Upload both PDFs into the app.

## Setup

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Run

```bash
streamlit run streamlit_app.py
```

## Optional Adobe PDF Services setup

Adobe extraction is optional. The app works without credentials and will use `pdfplumber`.

You can either:

- paste your Adobe credentials into the app UI, or
- set these environment variables before launching Streamlit:

```bash
PDF_SERVICES_CLIENT_ID=your_client_id
PDF_SERVICES_CLIENT_SECRET=your_client_secret
```

## Notes

- Adobe extraction is useful for dense or multi-column PDFs, but Google Finance exports can still vary in reading order.
- The app includes an automatic fallback from Adobe extraction back to `pdfplumber` when holdings or activity do not parse correctly from Adobe text alone.
- Some Google Finance activity exports may contain obvious source-data anomalies in sell prices or gains; the app surfaces those for manual review.

## Main file

- `streamlit_app.py`: the Streamlit application
- `requirements.txt`: pinned Python dependencies
