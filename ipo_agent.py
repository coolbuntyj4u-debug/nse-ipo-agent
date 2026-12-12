import io
import json
import os
import time
from datetime import datetime, timedelta, timezone

import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import requests
import yfinance as yf
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

IST = timezone(timedelta(hours=5, minutes=30))
DRIVE_FOLDER_PATH = ["AI", "AI_Agents", "IPO_2"]
EXCEL_FILENAME = "IPO 2.0.xlsx"
SHEET_NAME = "IPO_Tracker"
ROLLING_DAYS = 90
VALID_SERIES = {"EQ", "BE"}

SYMBOL_ALIASES = {
    "OLAPP": "OLAELEC",
}

GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
AMBER_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def get_drive_service():
    raw_token = os.environ.get("GDRIVE_OAUTH_TOKEN_JSON", "").strip()
    if not raw_token:
        raise RuntimeError("Missing GDRIVE_OAUTH_TOKEN_JSON environment variable.")

    token_info = json.loads(raw_token)
    creds = Credentials.from_authorized_user_info(
        token_info, scopes=["https://www.googleapis.com/auth/drive"]
    )
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())

    return build("drive", "v3", credentials=creds, cache_discovery=False)


def get_or_create_folder_path(service, path_parts):
    parent_id = "root"
    for folder_name in path_parts:
        safe_name = folder_name.replace("'", "\\'")
        query = (
            f"name = '{safe_name}' and "
            f"mimeType = 'application/vnd.google-apps.folder' and "
            f"'{parent_id}' in parents and trashed = false"
        )
        res = service.files().list(q=query, spaces="drive", fields="files(id, name)").execute()
        files = res.get("files", [])
        if files:
            parent_id = files[0]["id"]
        else:
            meta = {
                "name": folder_name,
                "mimeType": "application/vnd.google-apps.folder",
                "parents": [parent_id],
            }
            created = service.files().create(body=meta, fields="id").execute()
            parent_id = created["id"]
    return parent_id


def find_file_in_folder(service, folder_id, filename):
    safe_name = filename.replace("'", "\\'")
    query = (
        f"name = '{safe_name}' and "
        f"'{folder_id}' in parents and trashed = false"
    )
    res = service.files().list(q=query, spaces="drive", fields="files(id, name)").execute()
    files = res.get("files", [])
    return files[0]["id"] if files else None


def download_excel_bytes(service, file_id):
    request = service.files().get_media(fileId=file_id)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    buf.seek(0)
    return buf.read()


def upload_excel_bytes(service, folder_id, filename, file_id, content_bytes):
    media = MediaIoBaseUpload(
        io.BytesIO(content_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )
    if file_id:
        service.files().update(fileId=file_id, media_body=media).execute()
        return file_id
    meta = {
        "name": filename,
        "parents": [folder_id],
        "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    created = service.files().create(body=meta, media_body=media, fields="id").execute()
    return created["id"]


def create_nse_session():
    session = requests.Session()
    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://www.nseindia.com/",
        "Connection": "keep-alive",
    })
    try:
        r = session.get("https://www.nseindia.com/", timeout=15)
        print(f"NSE homepage warmup status: {r.status_code}")
        time.sleep(1.5)
    except Exception as exc:
        print(f"Warning during NSE session warmup: {exc}")
    return session


def is_strict_mainboard(item):
    sec_type = str(item.get("securityType") or "").strip().upper()
    series = str(item.get("series") or "").strip().upper()
    company = str(item.get("company") or item.get("companyName") or "").strip().upper()
    category = str(
        item.get("issueCategory") or item.get("category") or item.get("marketType") or ""
    ).strip().upper()

    if (
        "SME" in category
        or "EMERGE" in category
        or "SME" in company
        or "EMERGE" in company
        or series in {"SM", "ST"}
    ):
        return False

    return (
        sec_type == "EQUITY"
        or series in VALID_SERIES
        or "MAINBOARD" in category
        or "MAIN BOARD" in category
    )


def parse_nse_date(date_val):
    s = str(date_val or "").strip()
    if not s or s in {"-", "NA", "N/A", "NONE", "NULL"}:
        return None
    for fmt in ("%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s.title(), fmt).date()
        except ValueError:
            continue
    return None


def fetch_recent_mainboard_ipos(session):
    today = datetime.now(IST).date()
    cutoff = today - timedelta(days=ROLLING_DAYS)
    url = "https://www.nseindia.com/api/public-past-issues"
    records = []

    try:
        resp = session.get(url, timeout=20)
        print(f"Fetched {url} -> status {resp.status_code}")
        if resp.status_code == 200:
            data = resp.json()
            rows = data if isinstance(data, list) else data.get("data") or data.get("result") or []
            print(f"Raw items from {url}: {len(rows)}")
            for item in rows:
                if not is_strict_mainboard(item):
                    continue

                symbol = str(
                    item.get("symbol") or item.get("securitySymbol") or ""
                ).strip().upper()
                company = str(
                    item.get("company")
                    or item.get("companyName")
                    or item.get("securityName")
                    or symbol
                ).strip()

                listing_date = parse_nse_date(item.get("listingDate"))
                if symbol and listing_date and cutoff <= listing_date <= today:
                    records.append({
                        "Symbol": symbol,
                        "Company": company,
                        "Listing_Date": listing_date,
                    })
    except Exception as exc:
        print(f"Error fetching {url}: {exc}")

    deduped = {}
    for rec in records:
        if rec["Symbol"] not in deduped:
            deduped[rec["Symbol"]] = rec
    return list(deduped.values())


def fetch_yfinance_fallback(symbol):
    yf_sym = SYMBOL_ALIASES.get(symbol, symbol)
    ltp = None
    first_day_high = None
    support = None
    try:
        ticker = yf.Ticker(f"{yf_sym}.NS")
        hist = ticker.history(period="3mo", interval="1d", timeout=10)
        if hist is not None and not hist.empty:
            first_day_high = float(hist["High"].iloc[0])
            support = float(hist["Low"].min())
            ltp = float(hist["Close"].iloc[-1])

        if ltp is None:
            fast = getattr(ticker, "fast_info", None) or {}
            last_px = fast.get("lastPrice") or fast.get("previousClose")
            if last_px is not None:
                ltp = float(last_px)

        if ltp is None:
            info = getattr(ticker, "info", None) or {}
            px = (
                info.get("currentPrice")
                or info.get("regularMarketPrice")
                or info.get("previousClose")
            )
            if px is not None:
                ltp = float(px)
    except Exception as exc:
        print(f"yfinance fallback error for {yf_sym}.NS: {exc}")
    finally:
        time.sleep(0.8)
    return ltp, first_day_high, support


def fetch_symbol_metrics(session, symbol, existing_first_day_high=None, existing_support=None):
    ltp = None
    first_day_high = existing_first_day_high
    support = existing_support
    series_found = "EQ"

    try:
        q_resp = session.get(
            f"https://www.nseindia.com/api/quote-equity?symbol={symbol}", timeout=12
        )
        if q_resp.status_code == 200:
            q_data = q_resp.json()
            price_info = q_data.get("priceInfo") or {}
            metadata = q_data.get("metadata") or {}
            series_found = str(metadata.get("series") or "EQ").strip().upper()
            raw_ltp = price_info.get("lastPrice") or price_info.get("close")
            if raw_ltp is not None:
                ltp = float(raw_ltp)
            intra_high = (price_info.get("intraDayHighLow") or {}).get("max")
            intra_low = (price_info.get("intraDayHighLow") or {}).get("min")
            if first_day_high is None and intra_high is not None:
                first_day_high = float(intra_high)
            if support is None and intra_low is not None:
                support = float(intra_low)
        else:
            print(f"NSE quote status {q_resp.status_code} for {symbol}")
    except Exception as exc:
        print(f"Quote error for {symbol}: {exc}")

    try:
        to_dt = datetime.now(IST).strftime("%d-%m-%Y")
        from_dt = (datetime.now(IST) - timedelta(days=ROLLING_DAYS)).strftime("%d-%m-%Y")
        h_resp = session.get(
            f"https://www.nseindia.com/api/historical/cm/equity?symbol={symbol}&from={from_dt}&to={to_dt}",
            timeout=12,
        )
        if h_resp.status_code == 200:
            hist_rows = (h_resp.json() or {}).get("data") or []
            valid_rows = [
                r
                for r in hist_rows
                if str(r.get("CH_SERIES") or series_found).strip().upper() in VALID_SERIES
            ]
            if valid_rows:
                chrono = list(reversed(valid_rows))
                first_row = chrono[0]
                day1_high = first_row.get("CH_TRADE_HIGH_PRICE") or first_row.get("CH_HIGH_PRICE")
                if day1_high is not None and first_day_high is None:
                    first_day_high = float(day1_high)

                lows = [
                    float(r.get("CH_TRADE_LOW_PRICE") or r.get("CH_LOW_PRICE"))
                    for r in chrono
                    if (r.get("CH_TRADE_LOW_PRICE") or r.get("CH_LOW_PRICE")) is not None
                ]
                if lows:
                    period_low = min(lows)
                    support = min(support, period_low) if support is not None else period_low
        else:
            print(f"NSE historical status {h_resp.status_code} for {symbol}")
    except Exception as exc:
        print(f"Historical error for {symbol}: {exc}")

    if ltp is None or first_day_high is None or support is None:
        yf_ltp, yf_high, yf_supp = fetch_yfinance_fallback(symbol)
        if ltp is None and yf_ltp is not None:
            ltp = yf_ltp
        if first_day_high is None and yf_high is not None:
            first_day_high = yf_high
        if support is None and yf_supp is not None:
            support = yf_supp

    print(f"[DEBUG] {symbol}: nse_ltp={ltp}, nse_high={first_day_high}, nse_supp={support}")

    if first_day_high is not None:
        first_day_high = round(float(first_day_high), 2)
    if ltp is not None:
        ltp = round(float(ltp), 2)
    if support is not None:
        support = round(float(support), 2)

    return ltp, first_day_high, support


def build_workbook(existing_bytes, ipo_rows, session):
    existing_map = {}
    if existing_bytes:
        try:
            prev_df = pd.read_excel(io.BytesIO(existing_bytes), sheet_name=SHEET_NAME)
            for _, r in prev_df.iterrows():
                sym = str(r.get("Symbol") or "").strip().upper()
                if sym:
                    existing_map[sym] = {
                        "First_Day_High": r.get("First_Day_High"),
                        "Support": r.get("Support"),
                        "Breakout_Date": r.get("Breakout_Date"),
                    }
        except Exception as exc:
            print(f"Note reading existing sheet: {exc}")

    now_str = datetime.now(IST).strftime("%Y-%m-%d %H:%M IST")
    today_str = datetime.now(IST).strftime("%Y-%m-%d")
    output_rows = []

    for item in ipo_rows:
        sym = item["Symbol"]
        prev = existing_map.get(sym, {})
        prev_high = float(prev["First_Day_High"]) if pd.notna(prev.get("First_Day_High")) else None
        prev_supp = float(prev["Support"]) if pd.notna(prev.get("Support")) else None
        prev_bdate = prev.get("Breakout_Date") if pd.notna(prev.get("Breakout_Date")) else ""

        ltp, high_1d, support = fetch_symbol_metrics(session, sym, prev_high, prev_supp)
        time.sleep(0.4)

        pct_vs_high = None
        signal = "Tracking"
        breakout_date = prev_bdate

        if ltp is not None and high_1d and high_1d > 0:
            pct_vs_high = round(((ltp - high_1d) / high_1d) * 100.0, 2)
            if ltp >= high_1d:
                signal = "Crossed High"
                if not breakout_date:
                    breakout_date = today_str
            elif ltp >= high_1d * 0.98:
                signal = "Near Breakout"

        output_rows.append({
            "Symbol": sym,
            "Company": item["Company"],
            "Listing_Date": str(item["Listing_Date"]),
            "First_Day_High": high_1d,
            "LTP": ltp,
            "Diff_Pct_vs_High": pct_vs_high,
            "Support": support,
            "Breakout_Date": breakout_date,
            "Signal": signal,
            "Last_Updated": now_str,
        })

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    headers = [
        "Symbol",
        "Company",
        "Listing_Date",
        "First_Day_High",
        "LTP",
        "Diff_Pct_vs_High",
        "Support",
        "Breakout_Date",
        "Signal",
        "Last_Updated",
    ]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    for r_idx, row_dict in enumerate(output_rows, start=2):
        row_vals = [row_dict.get(h) for h in headers]
        ws.append(row_vals)

        sig = row_dict.get("Signal")
        fill = None
        if sig == "Crossed High":
            fill = GREEN_FILL
        elif sig == "Near Breakout":
            fill = AMBER_FILL

        if fill:
            for c_idx in range(1, len(headers) + 1):
                ws.cell(row=r_idx, column=c_idx).fill = fill

    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


def main():
    drive_service = get_drive_service()
    target_folder_id = get_or_create_folder_path(drive_service, DRIVE_FOLDER_PATH)
    existing_file_id = find_file_in_folder(drive_service, target_folder_id, EXCEL_FILENAME)
    existing_bytes = (
        download_excel_bytes(drive_service, existing_file_id) if existing_file_id else None
    )

    session = create_nse_session()
    ipo_rows = fetch_recent_mainboard_ipos(session)
    print(f"Found {len(ipo_rows)} NSE Mainboard IPOs in rolling {ROLLING_DAYS}-day window.")

    excel_bytes = build_workbook(existing_bytes, ipo_rows, session)
    file_id = upload_excel_bytes(
        drive_service, target_folder_id, EXCEL_FILENAME, existing_file_id, excel_bytes
    )
    print(f"Updated '{EXCEL_FILENAME}' (ID: {file_id}) in {' > '.join(DRIVE_FOLDER_PATH)}.")


if __name__ == "__main__":
    main()
