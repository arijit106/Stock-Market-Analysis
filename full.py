# -*- coding: utf-8 -*-
"""
Stock App (Alpha Vantage)
Features:
- Single lookup: Symbol + Date -> popup + append to Excel history
- Bulk from CSV or Google Sheet CSV URL for a chosen date -> append to Excel history
- Optional: 6-month candlestick chart
Packages: alpha_vantage, pandas, openpyxl, mplfinance
"""

import os
import re
import time
from datetime import datetime
from tkinter import *
from tkinter import messagebox, filedialog

import pandas as pd
import mplfinance as mpf
from alpha_vantage.timeseries import TimeSeries


# ---------- Config ----------
DEFAULT_EXCEL = "Stock_History.xlsx"
DEFAULT_TIMEOUT_SLEEP = 15  # seconds between free-tier calls (Alpha Vantage: 5/min)
DATE_FMT = "%Y-%m-%d"


# ---------- Helpers ----------
def normalize_ticker(t: str) -> str:
    """Ensure ticker has .BSE or .NS suffix (if neither is present, default to .BSE)."""
    t = t.strip().upper()
    if t.endswith(".BSE") or t.endswith(".NS"):
        return t
    return t + ".BSE"


def looks_like_date_or_number(val: str) -> bool:
    """Filter out cells that are dates or pure numbers (not tickers)."""
    s = str(val).strip()
    if not s:
        return True
    # pure number?
    if s.isdigit():
        return True
    # date-like?
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s) or re.match(r"^\d{2}-\d{2}-\d{4}$", s):
        return True
    return False


def av_client(api_key: str) -> TimeSeries:
    return TimeSeries(key=api_key, output_format="pandas")


def rename_av_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Alpha Vantage columns -> OHLCV."""
    return df.rename(columns={
        "1. open": "Open",
        "2. high": "High",
        "3. low": "Low",
        "4. close": "Close",
        "5. volume": "Volume",
    })


def get_row_for_date(df: pd.DataFrame, date_str: str) -> pd.Series | None:
    """Return the OHLCV row for the given date (YYYY-MM-DD) or None if missing."""
    df = df.copy()
    df.index = pd.to_datetime(df.index)
    if date_str in df.index.strftime(DATE_FMT):
        return df.loc[date_str]
    return None


def append_rows_to_excel(rows: list[list], filename: str = DEFAULT_EXCEL):
    """Append rows to Excel (create if missing)."""
    cols = ["Symbol", "Date", "Open", "High", "Low", "Close", "Volume"]
    new_df = pd.DataFrame(rows, columns=cols)
    if os.path.exists(filename):
        old_df = pd.read_excel(filename)
        out = pd.concat([old_df, new_df], ignore_index=True)
        out.to_excel(filename, index=False)
    else:
        new_df.to_excel(filename, index=False)


def sleep_gate(sec: int):
    """Helper to respect free-tier rate limits politely."""
    time.sleep(sec)


# ---------- Core Operations ----------
def fetch_single(symbol: str, date_str: str, api_key: str, excel_file: str = DEFAULT_EXCEL):
    if not symbol or not date_str or not api_key:
        messagebox.showwarning("Input Error", "Please enter API Key, Symbol, and Date.")
        return

    try:
        # Normalize inputs
        symbol = normalize_ticker(symbol)
        # Validate date format
        try:
            datetime.strptime(date_str, DATE_FMT)
        except ValueError:
            messagebox.showerror("Date Error", f"Use YYYY-MM-DD (e.g., 2025-01-15). You entered: {date_str}")
            return

        ts = av_client(api_key)
        # Alpha Vantage free: call once, then sleep to avoid throttle when user repeats quickly
        data, _meta = ts.get_daily(symbol=symbol, outputsize="full")
        data = rename_av_columns(data)

        row = get_row_for_date(data, date_str)
        if row is None:
            messagebox.showerror("Not Found", f"No trading data for {symbol} on {date_str}")
            return

        # Popup
        messagebox.showinfo(
            f"{symbol} on {date_str}",
            f"Open:  {row['Open']}\n"
            f"High:  {row['High']}\n"
            f"Low:   {row['Low']}\n"
            f"Close: {row['Close']}\n"
            f"Volume:{row['Volume']}"
        )

        # Save
        append_rows_to_excel([[symbol, date_str, row["Open"], row["High"], row["Low"], row["Close"], row["Volume"]]],
                             filename=excel_file)

        # polite sleep
        sleep_gate(DEFAULT_TIMEOUT_SLEEP)

    except Exception as e:
        messagebox.showerror("Error", f"Failed to fetch {symbol}: {e}")


def fetch_bulk_from_csv_or_url(csv_source: str, date_str: str, api_key: str, excel_file: str = DEFAULT_EXCEL):
    if not csv_source or not date_str or not api_key:
        messagebox.showwarning("Input Error", "Please enter API Key, CSV/URL, and Date.")
        return

    # Validate date
    try:
        datetime.strptime(date_str, DATE_FMT)
    except ValueError:
        messagebox.showerror("Date Error", f"Use YYYY-MM-DD (e.g., 2025-01-15). You entered: {date_str}")
        return

    try:
        df = pd.read_csv(csv_source)
    except Exception as e:
        messagebox.showerror("CSV Error", f"Unable to read CSV/URL:\n{e}")
        return

    # Collect potential tickers
    raw_vals = []
    for col in df.columns:
        raw_vals.extend(df[col].dropna().tolist())

    # Filter out dates/numbers and normalize
    tickers = []
    for v in raw_vals:
        s = str(v).strip()
        if not s or looks_like_date_or_number(s):
            continue
        tickers.append(normalize_ticker(s))

    if not tickers:
        messagebox.showerror("No Tickers", "No valid tickers found in the CSV/URL.")
        return

    ts = av_client(api_key)
    saved_rows = []
    failures = []

    for i, ticker in enumerate(tickers, start=1):
        try:
            data, _ = ts.get_daily(symbol=ticker, outputsize="full")
            data = rename_av_columns(data)
            row = get_row_for_date(data, date_str)
            if row is not None:
                saved_rows.append([ticker, date_str, row["Open"], row["High"], row["Low"], row["Close"], row["Volume"]])
                print(f"✔ {i}/{len(tickers)} saved: {ticker}")
            else:
                print(f"⚠ No data for {ticker} on {date_str}")
            # Rate limit: 5 calls/min -> sleep ~15s between calls
            sleep_gate(DEFAULT_TIMEOUT_SLEEP)
        except Exception as e:
            failures.append((ticker, str(e)))
            print(f"✖ {i}/{len(tickers)} error: {ticker} -> {e}")
            # Still sleep to be polite even on error
            sleep_gate(DEFAULT_TIMEOUT_SLEEP)

    if saved_rows:
        append_rows_to_excel(saved_rows, filename=excel_file)
        messagebox.showinfo("Bulk Done", f"Saved {len(saved_rows)} rows to {excel_file}.")
    else:
        messagebox.showwarning("Bulk Done", "No rows saved (no data found for the given date).")

    if failures:
        fail_text = "\n".join(f"- {t}: {err}" for t, err in failures[:10])
        messagebox.showwarning("Some Failed", f"{len(failures)} tickers failed.\n(Showing up to 10)\n{fail_text}")


def plot_candles_6m(symbol: str, api_key: str):
    if not symbol or not api_key:
        messagebox.showwarning("Input Error", "Please enter API Key and Symbol.")
        return

    try:
        symbol = normalize_ticker(symbol)
        ts = av_client(api_key)
        data, _meta = ts.get_daily(symbol=symbol, outputsize="full")
        data = rename_av_columns(data)
        data.index = pd.to_datetime(data.index)

        last_6m = data.last("6M")
        if last_6m.empty:
            messagebox.showerror("No Data", f"No data available for last 6 months: {symbol}")
            return

        mpf.plot(
            last_6m,
            type="candle",
            style="yahoo",
            title=f"{symbol} - Last 6 Months",
            ylabel="Price",
            volume=True
        )
        # polite sleep
        sleep_gate(DEFAULT_TIMEOUT_SLEEP)

    except Exception as e:
        messagebox.showerror("Chart Error", f"Could not plot chart for {symbol}:\n{e}")


def open_history_excel(path: str = DEFAULT_EXCEL):
    if not os.path.exists(path):
        messagebox.showwarning("Missing", f"{path} not found yet.")
        return
    try:
        if os.name == "nt":  # Windows
            os.startfile(path)
        else:
            # macOS/Linux attempt
            opener = "open" if sys.platform == "darwin" else "xdg-open"
            os.system(f'{opener} "{path}"')
    except Exception as e:
        messagebox.showerror("Open Error", f"Could not open {path}:\n{e}")


# ---------- UI ----------
def build_ui():
    root = Tk()
    root.title("Stock App (Alpha Vantage)")
    root.geometry("560x420")

    # Title
    Label(root, text="Stock App — Alpha Vantage", font=("Segoe UI", 14, "bold")).pack(pady=10)

    # API Key
    frm_api = Frame(root)
    frm_api.pack(fill="x", padx=14, pady=4)
    Label(frm_api, text="API Key:", width=12, anchor="w").pack(side=LEFT)
    api_entry = Entry(frm_api, width=40, show="*")
    api_entry.pack(side=LEFT, padx=6)
    # Optional default from env
    if "ALPHAVANTAGE_API_KEY" in os.environ:
        api_entry.insert(0, os.environ["ALPHAVANTAGE_API_KEY"])

    # Single lookup section
    Frame(root, height=8).pack()  # spacer
    Label(root, text="Single Lookup", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=14)

    frm_single1 = Frame(root)
    frm_single1.pack(fill="x", padx=14, pady=2)
    Label(frm_single1, text="Symbol:", width=12, anchor="w").pack(side=LEFT)
    symbol_entry = Entry(frm_single1, width=20)
    symbol_entry.pack(side=LEFT, padx=6)
    symbol_entry.insert(0, "INFY.BSE")

    frm_single2 = Frame(root)
    frm_single2.pack(fill="x", padx=14, pady=2)
    Label(frm_single2, text="Date (YYYY-MM-DD):", width=18, anchor="w").pack(side=LEFT)
    date_entry = Entry(frm_single2, width=20)
    date_entry.pack(side=LEFT, padx=6)
    date_entry.insert(0, datetime.today().strftime(DATE_FMT))

    frm_single_btn = Frame(root)
    frm_single_btn.pack(fill="x", padx=14, pady=6)
    Button(frm_single_btn, text="Fetch & Save", width=18,
           command=lambda: fetch_single(symbol_entry.get(), date_entry.get(), api_entry.get())).pack(side=LEFT)
    Button(frm_single_btn, text="6M Candlestick", width=18,
           command=lambda: plot_candles_6m(symbol_entry.get(), api_entry.get())).pack(side=LEFT, padx=8)

    # Bulk from CSV/URL section
    Frame(root, height=10).pack()  # spacer
    Label(root, text="Bulk from CSV or Google Sheet URL", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=14)

    frm_bulk1 = Frame(root)
    frm_bulk1.pack(fill="x", padx=14, pady=2)
    Label(frm_bulk1, text="CSV/URL:", width=12, anchor="w").pack(side=LEFT)
    csv_entry = Entry(frm_bulk1, width=40)
    csv_entry.pack(side=LEFT, padx=6)
    # Tip label
    Label(root, text="Example Google Sheet CSV URL:\n"
                     "https://docs.google.com/spreadsheets/.../export?format=csv&gid=...", 
          justify=LEFT, fg="#555").pack(anchor="w", padx=14, pady=2)

    frm_bulk2 = Frame(root)
    frm_bulk2.pack(fill="x", padx=14, pady=2)
    Label(frm_bulk2, text="Date (YYYY-MM-DD):", width=18, anchor="w").pack(side=LEFT)
    bulk_date_entry = Entry(frm_bulk2, width=20)
    bulk_date_entry.pack(side=LEFT, padx=6)
    bulk_date_entry.insert(0, datetime.today().strftime(DATE_FMT))

    frm_bulk_btn = Frame(root)
    frm_bulk_btn.pack(fill="x", padx=14, pady=6)
    def browse_csv():
        path = filedialog.askopenfilename(
            title="Select CSV file",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if path:
            csv_entry.delete(0, END)
            csv_entry.insert(0, path)

    Button(frm_bulk_btn, text="Browse CSV", width=14, command=browse_csv).pack(side=LEFT)
    Button(frm_bulk_btn, text="Fetch Bulk & Save", width=18,
           command=lambda: fetch_bulk_from_csv_or_url(csv_entry.get(), bulk_date_entry.get(), api_entry.get())).pack(side=LEFT, padx=8)

    # Excel actions
    Frame(root, height=10).pack()
    frm_excel = Frame(root)
    frm_excel.pack(fill="x", padx=14, pady=6)
    Button(frm_excel, text="Open History Excel", width=18, command=lambda: open_history_excel(DEFAULT_EXCEL)).pack(side=LEFT)

    # Footer
    Label(root, text="Note: Free Alpha Vantage = 5 requests/min. Bulk mode sleeps between calls.",
          fg="#666").pack(pady=8)

    root.mainloop()


if __name__ == "__main__":
    build_ui()
