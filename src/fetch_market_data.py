"""Fetch authentic NSE market price series and summary info for TCS and IT peers via yfinance."""
from datetime import datetime, timezone
import json
from pathlib import Path
import pandas as pd
import yfinance as yf

RAW_DIR = Path(__file__).resolve().parents[1] / "data" / "raw"
RAW_DIR.mkdir(parents=True, exist_ok=True)

TICKERS = {
    "TCS": "TCS.NS",
    "INFY": "INFY.NS",
    "HCLTECH": "HCLTECH.NS",
    "WIPRO": "WIPRO.NS",
    "TECHM": "TECHM.NS",
    "NIFTY50": "^NSEI",
}

def main() -> None:
    access_ts = datetime.now(timezone.utc).isoformat()
    cache_dir = RAW_DIR / ".yf_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    try:
        yf.set_tz_cache_location(str(cache_dir))
    except Exception:
        pass

    meta = {"access_utc": access_ts, "tickers": {}}
    close_series = {}

    for name, sym in TICKERS.items():
        tk = yf.Ticker(sym)
        hist = tk.history(period="6y", interval="1d", auto_adjust=True)
        if hist is not None and not hist.empty and "Close" in hist.columns:
            s = hist["Close"].copy()
            s.index = pd.to_datetime(s.index).tz_localize(None)
            close_series[sym] = s
            last_dt = str(s.dropna().index[-1].date())
            last_px = float(s.dropna().iloc[-1])
        else:
            last_dt = "NOT FOUND"
            last_px = None

        info = {}
        try:
            info = tk.info or {}
        except Exception as exc:
            info = {"info_error": str(exc)}

        meta["tickers"][name] = {
            "symbol": sym,
            "shortName": info.get("shortName", "NOT FOUND"),
            "currency": info.get("currency", "INR"),
            "currentPrice": info.get("currentPrice") or info.get("regularMarketPrice") or last_px,
            "previousClose": info.get("previousClose"),
            "marketCap": info.get("marketCap"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "trailingPE": info.get("trailingPE"),
            "enterpriseValue": info.get("enterpriseValue"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "ebitda": info.get("ebitda"),
            "totalRevenue": info.get("totalRevenue"),
            "beta_yahoo": info.get("beta"),
            "last_price_date": last_dt,
            "last_adj_close": last_px,
        }
        if name != "NIFTY50":
            try:
                inc = tk.income_stmt
                bs = tk.balance_sheet
                cf = tk.cashflow
                if inc is not None and not inc.empty:
                    inc.to_csv(RAW_DIR / f"{name}_yf_income_stmt.csv")
                if bs is not None and not bs.empty:
                    bs.to_csv(RAW_DIR / f"{name}_yf_balance_sheet.csv")
                if cf is not None and not cf.empty:
                    cf.to_csv(RAW_DIR / f"{name}_yf_cashflow.csv")
            except Exception as exc:
                meta["tickers"][name]["stmt_error"] = str(exc)

    if close_series:
        close_df = pd.DataFrame(close_series)
        close_df.to_csv(RAW_DIR / "nse_daily_adj_close_6y.csv")

    with open(RAW_DIR / "market_snapshot_meta.json", "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2, default=str)
    print("Saved market snapshot and statements to", RAW_DIR)

if __name__ == "__main__":
    main()
