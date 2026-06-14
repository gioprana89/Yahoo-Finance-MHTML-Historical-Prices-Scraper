# STATCAL ONLINE - Yahoo Finance MHTML Historical Prices Scraper

This Streamlit application extracts Yahoo Finance historical stock price tables from Microsoft Edge MHT/MHTML documents (`.mhtml` or `.mht`), cleans the scraped table, separates corporate action rows such as dividends, and exports the result to Microsoft Excel.

## Files

- `app.py` - Streamlit application.
- `requirements.txt` - Python dependencies.
- `logo_statcal.png` - STATCAL logo used in the application header.

## How to run

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Input file

Upload a file saved from Yahoo Finance Historical Data using Microsoft Edge as a Microsoft Edge MHT Document (`.mhtml`).

## Output

The Excel file contains:

- `Metadata`
- `Historical Prices`
- `Corporate Actions` when dividend/split rows are detected
- `Raw Scraped Table` when the option is enabled
