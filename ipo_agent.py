def fetch_recent_mainboard_ipos(session):
    today = datetime.now(IST).date()
    cutoff = today - timedelta(days=ROLLING_DAYS)
    endpoints = [
        "https://www.nseindia.com/api/public-past-issues",
        "https://www.nseindia.com/api/ipo-current-issue",
    ]
    records = []
    for url in endpoints:
        try:
            resp = session.get(url, timeout=20)
            print(f"Fetched {url} -> status {resp.status_code}")
            if resp.status_code != 200:
                continue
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
                    item.get("companyName") or item.get("securityName") or symbol
                ).strip()

                # Prefer actual listingDate; only include issues that have ALREADY listed
                listing_str = str(item.get("listingDate") or "").strip()
                if not listing_str or listing_str in {"-", "NA", "N/A", "None"}:
                    continue

                parsed_date = None
                for fmt in ("%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
                    try:
                        parsed_date = datetime.strptime(listing_str, fmt).date()
                        break
                    except ValueError:
                        continue

                if symbol and parsed_date and cutoff <= parsed_date <= today:
                    records.append({
                        "Symbol": symbol,
                        "Company": company,
                        "Listing_Date": parsed_date,
                    })
        except Exception as exc:
            print(f"Error fetching {url}: {exc}")

    deduped = {}
    for rec in records:
        if rec["Symbol"] not in deduped:
            deduped[rec["Symbol"]] = rec
    return list(deduped.values())
