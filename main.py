import re
from typing import Dict, List, Optional, Tuple
from email import policy
from email.parser import BytesParser
from io import BytesIO, StringIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =====================================================
# PAGE CONFIG
# =====================================================

st.set_page_config(
    page_title="STATCAL ONLINE - Yahoo Finance MHTML Scraper",
    page_icon="📈",
    layout="wide",
)


# =====================================================
# CONSTANTS
# =====================================================

APP_NAME = "STATCAL ONLINE"
BRAND_COLOR = "1F4E79"
LOGO_PATH = Path("logo_statcal.png")
TRAINING_DATA_URL = "https://drive.google.com/drive/folders/1aqETgbSZ3dgt2X8685SIWI7HBiai9mOl?usp=sharing"

EXPECTED_COLUMNS = ["Date", "Open", "High", "Low", "Close", "Adj Close", "Volume"]


# =====================================================
# HELPER FUNCTIONS: MHTML AND HTML SCRAPING
# =====================================================

def _decode_payload(payload: bytes, charset: Optional[str] = None) -> str:
    """Decode bytes safely into text."""
    encodings = [charset, "utf-8", "latin-1"]
    for encoding in [x for x in encodings if x]:
        try:
            return payload.decode(encoding, errors="replace")
        except Exception:
            continue
    return payload.decode("utf-8", errors="replace")


def extract_html_from_mhtml(file_bytes: bytes) -> Tuple[str, Dict]:
    """
    Extract the HTML part from a Microsoft Edge MHT/MHTML document.
    The parser also supports a direct HTML file if the uploaded content is not multipart.
    """
    metadata: Dict[str, str] = {}

    try:
        message = BytesParser(policy=policy.default).parsebytes(file_bytes)
    except Exception as exc:
        raise ValueError(f"The uploaded file could not be parsed as MHTML: {exc}") from exc

    snapshot_url = message.get("Snapshot-Content-Location")
    if snapshot_url:
        metadata["Snapshot URL"] = str(snapshot_url)

    if message.is_multipart():
        html_candidates: List[Tuple[str, bytes, Optional[str]]] = []

        for part in message.walk():
            content_type = part.get_content_type()
            if content_type != "text/html":
                continue

            payload = part.get_payload(decode=True)
            if not payload:
                continue

            content_location = part.get("Content-Location") or ""
            charset = part.get_content_charset()
            html_candidates.append((str(content_location), payload, charset))

        if not html_candidates:
            raise ValueError("No text/html section was found inside the MHTML document.")

        # Prefer the Yahoo Finance history page if more than one HTML part exists.
        selected_location, selected_payload, selected_charset = max(
            html_candidates,
            key=lambda item: (
                "finance.yahoo" in item[0].lower(),
                "/history" in item[0].lower(),
                len(item[1]),
            ),
        )

        if selected_location:
            metadata["HTML Content Location"] = selected_location

        return _decode_payload(selected_payload, selected_charset), metadata

    # Fallback: some users may upload a plain HTML file with .mhtml extension.
    content_type = message.get_content_type()
    payload = message.get_payload(decode=True)
    if content_type == "text/html" and payload:
        return _decode_payload(payload, message.get_content_charset()), metadata

    return _decode_payload(file_bytes), metadata


def extract_title(html_text: str) -> str:
    match = re.search(r"<title[^>]*>(.*?)</title>", html_text, flags=re.IGNORECASE | re.DOTALL)
    if not match:
        return ""

    title = re.sub(r"\s+", " ", match.group(1)).strip()
    title = (
        title.replace("&amp;", "&")
        .replace("&#x27;", "'")
        .replace("&quot;", '"')
    )
    return title


def extract_symbol(title: str, metadata: dict) -> str:
    candidates = " ".join([title] + [str(v) for v in metadata.values()])

    url_match = re.search(r"/quote/([^/]+)/history", candidates)
    if url_match:
        return url_match.group(1)

    title_match = re.search(r"\(([A-Za-z0-9.\-_=^]+)\)", title)
    if title_match:
        return title_match.group(1)

    return ""


def normalize_column_name(column) -> str:
    if isinstance(column, tuple):
        column = " ".join(str(item) for item in column if str(item).strip())

    text = re.sub(r"\s+", " ", str(column)).strip()
    text_lower = text.lower()

    if text_lower == "date" or text_lower.startswith("date"):
        return "Date"
    if text_lower == "open" or text_lower.startswith("open"):
        return "Open"
    if text_lower == "high" or text_lower.startswith("high"):
        return "High"
    if text_lower == "low" or text_lower.startswith("low"):
        return "Low"
    if text_lower.startswith("adj close"):
        return "Adj Close"
    if text_lower == "close" or text_lower.startswith("close close") or text_lower.startswith("close price"):
        return "Close"
    if text_lower == "volume" or text_lower.startswith("volume"):
        return "Volume"

    return text


def find_yahoo_historical_table(html_text: str) -> pd.DataFrame:
    """Find the Yahoo Finance historical price table from the extracted HTML."""
    try:
        tables = pd.read_html(StringIO(html_text), flavor="lxml")
    except Exception as exc:
        raise ValueError(f"No HTML table could be extracted from the uploaded document: {exc}") from exc

    if not tables:
        raise ValueError("No HTML table was found in the uploaded document.")

    best_table = None
    best_score = -1

    for table in tables:
        normalized_columns = [normalize_column_name(col) for col in table.columns]
        score = sum(col in normalized_columns for col in EXPECTED_COLUMNS)

        # Yahoo's historical data table normally has the Date, OHLC, Adj Close, and Volume fields.
        if "Date" in normalized_columns and score > best_score:
            best_score = score
            best_table = table.copy()
            best_table.columns = normalized_columns

    if best_table is None or best_score < 5:
        raise ValueError(
            "The application could not identify a Yahoo Finance historical prices table. "
            "Please upload the MHTML file saved from Yahoo Finance > Historical Data."
        )

    # Keep only relevant columns, preserving any columns that were successfully detected.
    keep_columns = [col for col in EXPECTED_COLUMNS if col in best_table.columns]
    return best_table[keep_columns]


def parse_numeric(series: pd.Series) -> pd.Series:
    text = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("−", "-", regex=False)
        .str.strip()
    )
    text = text.replace({"-": pd.NA, "—": pd.NA, "": pd.NA, "nan": pd.NA, "None": pd.NA})
    return pd.to_numeric(text, errors="coerce")


def extract_corporate_actions(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Extract dividend or stock split rows from the Yahoo table, if any exist."""
    if raw_df.empty:
        return pd.DataFrame(columns=["Date", "Action", "Value"])

    text_rows = raw_df.astype(str).agg(" ".join, axis=1)
    action_mask = text_rows.str.contains("Dividend|Stock Split|Split", case=False, na=False, regex=True)

    actions = []
    for _, row in raw_df.loc[action_mask].iterrows():
        row_text = " ".join(str(x) for x in row.tolist())
        date_value = pd.to_datetime(row.get("Date"), errors="coerce")

        if "dividend" in row_text.lower():
            action = "Dividend"
            value_match = re.search(r"([0-9]+(?:[.,][0-9]+)?)\s*Dividend", row_text, flags=re.IGNORECASE)
        else:
            action = "Stock Split"
            value_match = re.search(r"([0-9]+(?:[.,][0-9]+)?\s*[:/\-]\s*[0-9]+(?:[.,][0-9]+)?)", row_text)

        actions.append(
            {
                "Date": date_value.date() if pd.notna(date_value) else row.get("Date"),
                "Action": action,
                "Value": value_match.group(1).replace(",", "") if value_match else "",
            }
        )

    return pd.DataFrame(actions, columns=["Date", "Action", "Value"])


def clean_historical_prices(raw_df: pd.DataFrame, sort_order: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Clean Yahoo Finance historical price data and separate corporate action rows."""
    df = raw_df.copy()
    df.columns = [normalize_column_name(col) for col in df.columns]

    missing = [col for col in EXPECTED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError(f"The historical table is missing these columns: {', '.join(missing)}")

    corporate_actions = extract_corporate_actions(df)

    row_text = df.astype(str).agg(" ".join, axis=1)
    action_mask = row_text.str.contains("Dividend|Stock Split|Split", case=False, na=False, regex=True)

    clean_df = df.loc[~action_mask, EXPECTED_COLUMNS].copy()
    clean_df["Date"] = pd.to_datetime(clean_df["Date"], errors="coerce")

    for col in ["Open", "High", "Low", "Close", "Adj Close", "Volume"]:
        clean_df[col] = parse_numeric(clean_df[col])

    clean_df = clean_df.dropna(subset=["Date", "Open", "High", "Low", "Close", "Adj Close"])
    clean_df["Volume"] = clean_df["Volume"].fillna(0).round().astype("int64")

    ascending = sort_order == "Oldest to newest"
    clean_df = clean_df.sort_values("Date", ascending=ascending).reset_index(drop=True)
    clean_df["Date"] = clean_df["Date"].dt.date

    return clean_df, corporate_actions


def scrape_uploaded_mhtml(file_bytes: bytes, sort_order: str) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, Dict]:
    html_text, metadata = extract_html_from_mhtml(file_bytes)
    raw_df = find_yahoo_historical_table(html_text)

    page_title = extract_title(html_text)
    if page_title:
        metadata["Page Title"] = page_title

    symbol = extract_symbol(page_title, metadata)
    if symbol:
        metadata["Detected Symbol"] = symbol

    metadata["Scraping Source"] = "Microsoft Edge MHT/MHTML document saved from Yahoo Finance Historical Data"
    metadata["Application"] = APP_NAME

    clean_df, actions_df = clean_historical_prices(raw_df, sort_order=sort_order)
    return clean_df, actions_df, raw_df.copy(), metadata


# =====================================================
# HELPER FUNCTIONS: EXCEL EXPORT
# =====================================================

def build_metadata_table(metadata: dict, clean_df: pd.DataFrame, actions_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for key, value in metadata.items():
        rows.append({"Item": key, "Value": value})

    rows.extend(
        [
            {"Item": "Rows in Historical Prices", "Value": len(clean_df)},
            {"Item": "Rows in Corporate Actions", "Value": len(actions_df)},
        ]
    )

    if not clean_df.empty:
        rows.extend(
            [
                {"Item": "Start Date", "Value": str(clean_df["Date"].min())},
                {"Item": "End Date", "Value": str(clean_df["Date"].max())},
            ]
        )

    return pd.DataFrame(rows)


def style_workbook(workbook, price_sheet_name="Historical Prices") -> None:
    header_fill = PatternFill(start_color=BRAND_COLOR, end_color=BRAND_COLOR, fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3"),
    )

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.font = white_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin_border

        for col_idx in range(1, worksheet.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_length = 0
            for cell in worksheet[col_letter]:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
            worksheet.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 45)

    if price_sheet_name in workbook.sheetnames:
        ws = workbook[price_sheet_name]
        header_map = {cell.value: cell.column for cell in ws[1]}

        if "Date" in header_map:
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=header_map["Date"]).number_format = "yyyy-mm-dd"

        for col_name in ["Open", "High", "Low", "Close", "Adj Close"]:
            if col_name in header_map:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=header_map[col_name]).number_format = "#,##0.00"

        if "Volume" in header_map:
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=header_map["Volume"]).number_format = "#,##0"


def dataframe_to_excel_bytes(
    clean_df: pd.DataFrame,
    actions_df: pd.DataFrame,
    raw_df: pd.DataFrame,
    metadata: dict,
    include_raw_table: bool,
) -> bytes:
    output = BytesIO()
    metadata_df = build_metadata_table(metadata, clean_df, actions_df)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        metadata_df.to_excel(writer, sheet_name="Metadata", index=False)
        clean_df.to_excel(writer, sheet_name="Historical Prices", index=False)

        if not actions_df.empty:
            actions_df.to_excel(writer, sheet_name="Corporate Actions", index=False)

        if include_raw_table:
            raw_df.to_excel(writer, sheet_name="Raw Scraped Table", index=False)

        style_workbook(writer.book)

    output.seek(0)
    return output.getvalue()


def make_download_filename(symbol: str, suffix: str = "xlsx") -> str:
    cleaned_symbol = re.sub(r"[^A-Za-z0-9_.-]+", "_", symbol or "yahoo_finance")
    return f"statcal_online_{cleaned_symbol}_historical_prices.{suffix}"


# =====================================================
# USER INTERFACE
# =====================================================

with st.container():
    left, right = st.columns([1, 4])
    with left:
        if LOGO_PATH.exists():
            st.image(str(LOGO_PATH), use_container_width=True)
        else:
            st.markdown("### STATCAL")
    with right:
        st.title("STATCAL ONLINE")
        st.subheader("Yahoo Finance MHTML Historical Prices Scraper")
        st.caption(
            "STATCAL ONLINE is a Python Streamlit application designed to extract stock historical price "
            "tables from Microsoft Edge MHT Document (.mhtml) files saved from Yahoo Finance, clean the "
            "scraped data, and export the results to Microsoft Excel."
        )
TRAINING_DATA_URL = "https://drive.google.com/drive/folders/1aqETgbSZ3dgt2X8685SIWI7HBiai9mOl?usp=sharing"
st.markdown(
    """
    
    **Website:** [statcal.com](https://statcal.com/)  

    ---
    """
)

st.sidebar.header("Training Data")
st.sidebar.markdown(
    f"[Open sample training data folder]({TRAINING_DATA_URL})"
)
st.sidebar.caption(
    "Download sample .mhtml files from this folder, then upload them below to practice scraping."
)
st.sidebar.markdown("---")

st.sidebar.header("1. Upload MHTML File")
uploaded_file = st.sidebar.file_uploader(
    "Upload Microsoft Edge MHT Document (.mhtml)",
    type=["mhtml", "mht"],
    help="Open Yahoo Finance Historical Data in Microsoft Edge, save the page as an MHT/MHTML document, then upload it here.",
)

st.sidebar.header("2. Output Settings")
sort_order = st.sidebar.radio(
    "Date order",
    ["Newest to oldest", "Oldest to newest"],
    index=0,
)
include_raw_table = st.sidebar.checkbox("Include raw scraped table in Excel", value=True)
preview_rows = st.sidebar.slider("Rows to preview", 5, 200, 30, step=5)

st.info(
    "Upload a Yahoo Finance historical prices file saved as a Microsoft Edge MHT Document (.mhtml). "
    "The application will scrape the Date, Open, High, Low, Close, Adj Close, and Volume columns."
)

if uploaded_file is None:
    st.warning("Please upload a Microsoft Edge MHT Document (.mhtml) to start scraping.")
    st.stop()

try:
    file_bytes = uploaded_file.getvalue()
    html_text, metadata = extract_html_from_mhtml(file_bytes)
    raw_table = find_yahoo_historical_table(html_text)

    page_title = extract_title(html_text)
    if page_title:
        metadata["Page Title"] = page_title

    detected_symbol = extract_symbol(page_title, metadata)
    if detected_symbol:
        metadata["Detected Symbol"] = detected_symbol

    metadata["Uploaded File"] = uploaded_file.name
    metadata["Scraping Source"] = "Microsoft Edge MHT/MHTML document saved from Yahoo Finance Historical Data"
    metadata["Application"] = APP_NAME

    clean_data, corporate_actions = clean_historical_prices(raw_table, sort_order=sort_order)

except Exception as exc:
    st.error("Scraping failed.")
    st.exception(exc)
    st.stop()

if clean_data.empty:
    st.error("No valid historical price rows were found after cleaning the scraped table.")
    st.stop()

symbol = metadata.get("Detected Symbol", "")

st.success("Scraping completed successfully.")

metric_1, metric_2, metric_3, metric_4 = st.columns(4)
with metric_1:
    st.metric("Detected Symbol", symbol or "Not detected")
with metric_2:
    st.metric("Historical Price Rows", f"{len(clean_data):,}")
with metric_3:
    st.metric("Corporate Action Rows", f"{len(corporate_actions):,}")
with metric_4:
    st.metric("Date Range", f"{clean_data['Date'].min()} to {clean_data['Date'].max()}")

with st.expander("Scraping metadata", expanded=False):
    st.dataframe(build_metadata_table(metadata, clean_data, corporate_actions), use_container_width=True)

st.subheader("Clean Historical Prices")
st.dataframe(clean_data.head(preview_rows), use_container_width=True)

if not corporate_actions.empty:
    st.subheader("Corporate Actions Detected")
    st.dataframe(corporate_actions, use_container_width=True)

with st.expander("Raw scraped Yahoo Finance table", expanded=False):
    st.dataframe(raw_table.head(preview_rows), use_container_width=True)

excel_bytes = dataframe_to_excel_bytes(
    clean_df=clean_data,
    actions_df=corporate_actions,
    raw_df=raw_table,
    metadata=metadata,
    include_raw_table=include_raw_table,
)

st.download_button(
    label="⬇️ Download Scraped Data to Excel",
    data=excel_bytes,
    file_name=make_download_filename(symbol, suffix="xlsx"),
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
