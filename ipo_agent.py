import io
import json
import math
import time
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import requests
import yfinance as yf

IST = timezone(timedelta(hours=5, minutes=30))
DATA_DIR = Path(__file__).resolve().parent / "data"
EXCEL_PATH = DATA_DIR / "ipo_tracker.xlsx"
CSV_PATH = DATA_DIR / "ipo_tracker.csv"
STATUS_PATH = DATA_DIR / "last_run.json"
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


def clean_num(val):
    if val is None:
        return None
    try:
        num = float(val)
        return None if math.isnan(num) or math.isinf(num) or num <= 0 else num
    except (TypeError, ValueError):
        return None


def write_csv(excel_bytes):
    """Plain-text copy of the sheet, read by the job that fills the Google Sheet."""
    df = pd.read_excel(io.BytesIO(excel_bytes), sheet_name=SHEET_NAME)
    df.to_csv(CSV_PATH, index=False)
    return len(df)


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


def fetch_latest_bhavcopy_map(session):
    """Fetch the most recent available NSE CM UDiFF Bhavcopy for bulk EQ/BE LTP lookup."""
    bhav_map = {}
    today = datetime.now(IST).date()
    for offset in range(0, 7):
        dt = today - timedelta(days=offset)
        if dt.weekday() >= 5:
            continue
        ymd = dt.strftime("%Y%m%d")
        url = f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{ymd}_F_0000.csv.zip"
        try:
            resp = session.get(url, timeout=15)
            if resp.status_code == 200 and resp.content[:2] == b"PK":
                with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
                    csv_names = [n for n in zf.namelist() if n.lower().endswith(".csv")]
                    if csv_names:
                        df = pd.read_csv(zf.open(csv_names[0]))
                        sym_col = "TckrSymb" if "TckrSymb" in df.columns else "SYMBOL"
                        ser_col = "SctySrs" if "SctySrs" in df.columns else "SERIES"
                        cls_col = "ClsPric" if "ClsPric" in df.columns else "CLOSE"
                        last_col = "LastPric" if "LastPric" in df.columns else cls_col
                        high_col = "HghPric" if "HghPric" in df.columns else "HIGH"
                        low_col = "LwPric" if "LwPric" in df.columns else "LOW"

                        for _, r in df.iterrows():
                            srs = str(r.get(ser_col) or "").strip().upper()
                            if srs not in VALID_SERIES:
                                continue
                            sym = str(r.get(sym_col) or "").strip().upper()
                            px = clean_num(r.get(last_col)) or clean_num(r.get(cls_col))
                            if sym and px:
                                bhav_map[sym] = {
                                    "ltp": px,
                                    "high": clean_num(r.get(high_col)),
                                    "low": clean_num(r.get(low_col)),
                                }
                bhav_map["_date"] = dt
                print(f"Loaded {len(bhav_map) - 1} EQ/BE prices from Bhavcopy ({ymd}).")
                break
        except Exception as exc:
            print(f"Bhavcopy check {ymd} skipped: {exc}")
    return bhav_map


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


def fetch_live_price_map(symbols):
    """Today's latest prices from Yahoo. The Bhavcopy only has them after the close."""
    today = datetime.now(IST).date()
    tickers = {f"{SYMBOL_ALIASES.get(s, s)}.NS": s for s in symbols}
    live = {}
    try:
        df = yf.download(
            list(tickers), period="1d", interval="1m", group_by="ticker",
            progress=False, threads=4, timeout=20,
        )
    except Exception as exc:
        print(f"Live price download failed: {exc}")
        return live
    for ticker, symbol in tickers.items():
        try:
            bars = df[ticker].dropna(subset=["Close"])
        except KeyError:
            continue
        if bars.empty or bars.index[-1].tz_convert(IST).date() != today:
            continue
        live[symbol] = {
            "ltp": clean_num(bars["Close"].iloc[-1]),
            "high": clean_num(bars["High"].max()),
            "low": clean_num(bars["Low"].min()),
            "time": bars.index[-1].tz_convert(IST).strftime("%H:%M"),
        }
    print(f"Live prices for {len(live)} of {len(tickers)} symbols.")
    return live


def first_day_high_is_final(listing_date, last_updated):
    """A high read while the listing day was still trading can still go up."""
    try:
        seen = datetime.strptime(str(last_updated), "%Y-%m-%d %H:%M IST")
    except ValueError:
        return True
    return seen >= datetime.combine(listing_date, datetime.min.time()) + timedelta(hours=16)


def fetch_yfinance_fallback(symbol):
    yf_sym = SYMBOL_ALIASES.get(symbol, symbol)
    ltp = None
    first_day_high = None
    support = None
    try:
        ticker = yf.Ticker(f"{yf_sym}.NS")
        hist = ticker.history(period="3mo", interval="1d", timeout=10)
        if hist is not None and not hist.empty:
            valid_highs = hist["High"].dropna()
            valid_lows = hist["Low"].dropna()
            valid_closes = hist["Close"].dropna()

            if not valid_highs.empty:
                first_day_high = clean_num(valid_highs.iloc[0])
            if not valid_lows.empty:
                support = clean_num(valid_lows.min())
            if not valid_closes.empty:
                ltp = clean_num(valid_closes.iloc[-1])

        if ltp is None:
            fast = getattr(ticker, "fast_info", None) or {}
            ltp = clean_num(fast.get("lastPrice")) or clean_num(fast.get("previousClose"))

        if ltp is None:
            info = getattr(ticker, "info", None) or {}
            ltp = (
                clean_num(info.get("currentPrice"))
                or clean_num(info.get("regularMarketPrice"))
                or clean_num(info.get("previousClose"))
            )
    except Exception as exc:
        print(f"yfinance fallback error for {yf_sym}.NS: {exc}")
    finally:
        time.sleep(0.5)
    return ltp, first_day_high, support


def fetch_symbol_metrics(
    session, symbol, bhav_map, existing_first_day_high=None, existing_support=None,
    live_entry=None, listed_today=False,
):
    ltp = None
    first_day_high = clean_num(existing_first_day_high)
    support = clean_num(existing_support)
    series_found = "EQ"

    # 1. Check NSE Bhavcopy bulk cache first
    aliased = SYMBOL_ALIASES.get(symbol, symbol)
    bhav_entry = bhav_map.get(symbol) or bhav_map.get(aliased)
    if bhav_entry:
        ltp = clean_num(bhav_entry.get("ltp"))
        b_low = clean_num(bhav_entry.get("low"))
        if b_low is not None:
            support = min(support, b_low) if support is not None else b_low

    # 2. Try NSE live quote endpoint
    try:
        q_resp = session.get(
            f"https://www.nseindia.com/api/quote-equity?symbol={aliased}", timeout=12
        )
        if q_resp.status_code == 200:
            q_data = q_resp.json()
            price_info = q_data.get("priceInfo") or {}
            metadata = q_data.get("metadata") or {}
            series_found = str(metadata.get("series") or "EQ").strip().upper()
            raw_ltp = clean_num(price_info.get("lastPrice")) or clean_num(price_info.get("close"))
            if raw_ltp is not None:
                ltp = raw_ltp
            intra_high = clean_num((price_info.get("intraDayHighLow") or {}).get("max"))
            intra_low = clean_num((price_info.get("intraDayHighLow") or {}).get("min"))
            if listed_today and first_day_high is None and intra_high is not None:
                first_day_high = intra_high
            if support is None and intra_low is not None:
                support = intra_low
    except Exception as exc:
        print(f"Quote error for {symbol}: {exc}")

    # Today's own trades beat the last published close
    if live_entry and live_entry["ltp"] is not None:
        ltp = live_entry["ltp"]
        if live_entry["low"] is not None:
            support = min(support, live_entry["low"]) if support is not None else live_entry["low"]
        if listed_today and live_entry["high"] is not None:
            first_day_high = max(first_day_high or 0, live_entry["high"])

    # 3. Try NSE historical endpoint if Day-1 High or Support is missing
    if first_day_high is None or support is None:
        try:
            to_dt = datetime.now(IST).strftime("%d-%m-%Y")
            from_dt = (datetime.now(IST) - timedelta(days=ROLLING_DAYS)).strftime("%d-%m-%Y")
            h_resp = session.get(
                f"https://www.nseindia.com/api/historical/cm/equity?symbol={aliased}&from={from_dt}&to={to_dt}",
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
                    day1_high = clean_num(
                        first_row.get("CH_TRADE_HIGH_PRICE") or first_row.get("CH_HIGH_PRICE")
                    )
                    if day1_high is not None and first_day_high is None:
                        first_day_high = day1_high

                    lows = [
                        clean_num(r.get("CH_TRADE_LOW_PRICE") or r.get("CH_LOW_PRICE"))
                        for r in chrono
                    ]
                    lows = [x for x in lows if x is not None]
                    if lows:
                        period_low = min(lows)
                        support = min(support, period_low) if support is not None else period_low
        except Exception as exc:
            print(f"Historical error for {symbol}: {exc}")

    # 4. Fallback to yfinance (NaN-safe)
    if ltp is None or first_day_high is None or support is None:
        yf_ltp, yf_high, yf_supp = fetch_yfinance_fallback(symbol)
        if ltp is None and yf_ltp is not None:
            ltp = yf_ltp
        if first_day_high is None and yf_high is not None:
            first_day_high = yf_high
        if support is None and yf_supp is not None:
            support = yf_supp

    print(f"[DEBUG] {symbol}: ltp={ltp}, high={first_day_high}, supp={support}")

    if first_day_high is not None:
        first_day_high = round(first_day_high, 2)
    if ltp is not None:
        ltp = round(ltp, 2)
    if support is not None:
        support = round(support, 2)

    return ltp, first_day_high, support


def build_workbook(existing_bytes, ipo_rows, session, bhav_map):
    existing_map = {}
    if existing_bytes:
        try:
            prev_df = pd.read_excel(io.BytesIO(existing_bytes), sheet_name=SHEET_NAME)
            for _, r in prev_df.iterrows():
                sym = str(r.get("Symbol") or "").strip().upper()
                if sym:
                    existing_map[sym] = {
                        "First_Day_High": clean_num(r.get("First_Day_High")),
                        "Support": clean_num(r.get("Support")),
                        "Breakout_Date": r.get("Breakout_Date"),
                        "Last_Updated": r.get("Last_Updated"),
                    }
        except Exception as exc:
            print(f"Note reading existing sheet: {exc}")

    now_str = datetime.now(IST).strftime("%Y-%m-%d %H:%M IST")
    today_str = datetime.now(IST).strftime("%Y-%m-%d")
    today = datetime.now(IST).date()
    symbols = [item["Symbol"] for item in ipo_rows]
    official_today = bhav_map.get("_date") == today
    # Once today's official file is out, its close is better than the last trade.
    live_map = {} if official_today else fetch_live_price_map(symbols)
    if official_today:
        fresh = {s for s in symbols if s in bhav_map or SYMBOL_ALIASES.get(s) in bhav_map}
    else:
        fresh = set(live_map)
    output_rows = []

    for item in ipo_rows:
        sym = item["Symbol"]
        prev = existing_map.get(sym, {})
        prev_high = prev.get("First_Day_High")
        prev_supp = prev.get("Support")
        prev_bdate = prev.get("Breakout_Date") if pd.notna(prev.get("Breakout_Date")) else ""

        listing_date = item["Listing_Date"]
        listed_today = listing_date == today
        high_final = first_day_high_is_final(listing_date, prev.get("Last_Updated"))

        ltp, high_1d, support = fetch_symbol_metrics(
            session, sym, bhav_map, prev_high if high_final else None, prev_supp,
            live_map.get(sym), listed_today,
        )
        if high_1d is None:
            high_1d = prev_high
        time.sleep(0.3)

        pct_vs_high = None
        signal = "Tracking"
        breakout_date = prev_bdate

        if ltp is not None and high_1d and high_1d > 0:
            pct_vs_high = round(((ltp - high_1d) / high_1d) * 100.0, 2)
            if ltp >= high_1d and not (listed_today and datetime.now(IST).hour < 16):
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

    STATUS_PATH.parent.mkdir(exist_ok=True)
    STATUS_PATH.write_text(json.dumps({
        "last_updated": now_str,
        "total": len(symbols),
        "price_from_today": len(fresh),
        "price_source": "NSE closing file" if official_today else "Yahoo, during the day",
        "latest_price_time": max((v["time"] for v in live_map.values()), default=None),
        "price_from_last_close": [s for s in symbols if s not in fresh],
    }, indent=2) + "\n")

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
    existing_bytes = EXCEL_PATH.read_bytes() if EXCEL_PATH.exists() else None

    session = create_nse_session()
    bhav_map = fetch_latest_bhavcopy_map(session)
    ipo_rows = fetch_recent_mainboard_ipos(session)
    print(f"Found {len(ipo_rows)} NSE Mainboard IPOs in rolling {ROLLING_DAYS}-day window.")
    if not ipo_rows:
        raise RuntimeError("NSE returned no IPOs; keeping the previous data.")

    excel_bytes = build_workbook(existing_bytes, ipo_rows, session, bhav_map)
    DATA_DIR.mkdir(exist_ok=True)
    EXCEL_PATH.write_bytes(excel_bytes)
    print(f"Saved {write_csv(excel_bytes)} rows to {EXCEL_PATH.name} and {CSV_PATH.name}.")


if __name__ == "__main__":
    main()
