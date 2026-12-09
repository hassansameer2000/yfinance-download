#!/usr/bin/env python3
"""Append daily Yahoo Finance Close prices to multiple Google Sheets tabs.

Expected layout for each destination tab:
  - Row 1: Date, TICKER_1, TICKER_2, ...
  - Column A (from row 2): dates, displayed as DD-MM-YYYY
  - Remaining cells: unadjusted daily Close prices

The `masterdata` tab contains exchange holidays in column A.
Each destination tab is processed independently from its own latest date.
"""

from __future__ import annotations

import json
import logging
import os
import sys
import time
from collections import defaultdict
from datetime import date, datetime, timedelta
from typing import Any
from zoneinfo import ZoneInfo

import gspread
import pandas as pd
import yfinance as yf

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
SPREADSHEET_ID = os.environ.get("GOOGLE_SHEET_ID", "").strip()
SERVICE_ACCOUNT_JSON = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()

MASTERDATA_TAB = "masterdata"
DATA_TABS = [
    "mf_ulips",
    "ulip_constituents",
    "stocks",
    "rsi",
    "smallcase",
    "pmf",
    "moneycontrol",
]

DATE_FORMAT = "%d-%m-%Y"
TIMEZONE = ZoneInfo("Asia/Kolkata")
BATCH_SIZE = 40
YF_RETRIES = 3
YF_RETRY_DELAYS_SECONDS = (5, 15, 30)

# Optional: required only if a destination tab has headers but no historical
# date rows. Format: DD-MM-YYYY. Leave unset for tabs that already contain data.
INITIAL_START_DATE = os.environ.get("INITIAL_START_DATE", "").strip()

logging.basicConfig(
    level=os.environ.get("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s %(levelname)s %(message)s",
)
logger = logging.getLogger("yfinance-download")


def parse_date(value: Any) -> date | None:
    """Parse common date formats used by Google Sheets and Excel exports."""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None

    formats = (
        DATE_FORMAT,
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%d-%b-%Y",
        "%d %b %Y",
        "%m/%d/%Y",
    )
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    # Google Sheets/Excel serial date, should a cell be returned as a number.
    try:
        serial = float(text)
        if 1 <= serial <= 100000:
            return (datetime(1899, 12, 30) + timedelta(days=serial)).date()
    except (TypeError, ValueError, OverflowError):
        pass

    return None


def parse_holidays(masterdata_ws: gspread.Worksheet) -> set[date]:
    """Read holidays from masterdata column A, excluding a normal header."""
    values = masterdata_ws.col_values(1)
    holidays: set[date] = set()
    header_values = {"date", "holiday", "holidays", "holiday date", "holiday dates"}

    for row_number, value in enumerate(values, start=1):
        text = str(value).strip()
        if not text:
            continue
        parsed = parse_date(text)
        if parsed is not None:
            holidays.add(parsed)
        elif text.lower() not in header_values:
            raise ValueError(
                f"Unrecognised value in {MASTERDATA_TAB}!A{row_number}: {text!r}. "
                "Please ensure column A contains valid dates or a header."
            )

    logger.info("Loaded %d holiday dates from %s!A:A", len(holidays), MASTERDATA_TAB)
    return holidays


def is_working_day(day: date, holidays: set[date]) -> bool:
    return day.weekday() < 5 and day not in holidays


def get_working_dates(start_exclusive: date, end_inclusive: date, holidays: set[date]) -> list[date]:
    """Return working dates strictly after start_exclusive through end_inclusive."""
    result: list[date] = []
    current = start_exclusive + timedelta(days=1)
    while current <= end_inclusive:
        if is_working_day(current, holidays):
            result.append(current)
        current += timedelta(days=1)
    return result


def connect_to_spreadsheet() -> gspread.Spreadsheet:
    if not SPREADSHEET_ID:
        raise RuntimeError("Missing GitHub Secret GOOGLE_SHEET_ID.")
    if not SERVICE_ACCOUNT_JSON:
        raise RuntimeError("Missing GitHub Secret GOOGLE_SERVICE_ACCOUNT_JSON.")

    try:
        credentials_info = json.loads(SERVICE_ACCOUNT_JSON)
    except json.JSONDecodeError as exc:
        raise RuntimeError("GOOGLE_SERVICE_ACCOUNT_JSON is not valid JSON.") from exc

    client = gspread.service_account_from_dict(credentials_info)
    return client.open_by_key(SPREADSHEET_ID)


def inspect_data_tab(
    spreadsheet: gspread.Spreadsheet,
    tab_name: str,
    today: date,
    holidays: set[date],
) -> dict[str, Any]:
    """Read headers and latest date; determine the date range for this tab."""
    try:
        worksheet = spreadsheet.worksheet(tab_name)
    except gspread.WorksheetNotFound as exc:
        raise RuntimeError(f"Google Sheets tab not found: {tab_name!r}.") from exc

    # Read only the header row and date column. Avoid downloading all historical
    # price cells merely to discover the latest date.
    headers = worksheet.row_values(1)
    date_values = worksheet.col_values(1)
    if not headers:
        raise ValueError(f"Tab {tab_name!r} is empty; it must have ticker headers in row 1.")

    if str(headers[0]).strip().lower() != "date":
        raise ValueError(
            f"Tab {tab_name!r}: cell A1 must contain the header 'Date'. "
            f"Found {headers[0]!r}."
        )

    # Preserve blank header positions so appended price values stay aligned
    # with the original Google Sheets columns.
    tickers = [str(item).strip() for item in headers[1:]]
    if not any(tickers):
        raise ValueError(f"Tab {tab_name!r} has no ticker symbols in row 1.")

    existing_dates: list[date] = []
    for row_number, raw_date in enumerate(date_values[1:], start=2):
        if not str(raw_date).strip():
            continue
        parsed = parse_date(raw_date)
        if parsed is None:
            raise ValueError(
                f"Unrecognised date in {tab_name}!A{row_number}: {raw_date!r}. "
                "Expected DD-MM-YYYY or another supported date format."
            )
        existing_dates.append(parsed)

    if existing_dates:
        last_date = max(existing_dates)
    elif INITIAL_START_DATE:
        parsed_initial = parse_date(INITIAL_START_DATE)
        if parsed_initial is None:
            raise ValueError("INITIAL_START_DATE must be a valid date in DD-MM-YYYY format.")
        last_date = parsed_initial - timedelta(days=1)
        logger.warning(
            "%s has no date rows; initial history will start at %s",
            tab_name,
            parsed_initial.strftime(DATE_FORMAT),
        )
    else:
        raise ValueError(
            f"Tab {tab_name!r} has no dates below its header. Populate historical data "
            "or set the optional INITIAL_START_DATE GitHub Secret."
        )

    work_dates = get_working_dates(last_date, today, holidays)
    logger.info(
        "%s: %d tickers; latest date %s; %d candidate working dates",
        tab_name,
        len(tickers),
        last_date.strftime(DATE_FORMAT),
        len(work_dates),
    )

    return {
        "name": tab_name,
        "worksheet": worksheet,
        "tickers": tickers,
        "last_date": last_date,
        "work_dates": work_dates,
        "next_row_number": len(date_values) + 1,
    }


def extract_close_frame(downloaded: pd.DataFrame, tickers: list[str]) -> pd.DataFrame:
    """Normalise yfinance's version-dependent column layout to ticker columns."""
    if downloaded is None or downloaded.empty:
        return pd.DataFrame()

    if isinstance(downloaded.columns, pd.MultiIndex):
        close_frame: pd.DataFrame | None = None
        for level in range(downloaded.columns.nlevels):
            level_values = downloaded.columns.get_level_values(level)
            if "Close" in level_values:
                candidate = downloaded.xs("Close", axis=1, level=level, drop_level=True)
                close_frame = candidate.to_frame() if isinstance(candidate, pd.Series) else candidate
                break
        if close_frame is None:
            return pd.DataFrame()
    elif "Close" in downloaded.columns:
        # This shape is commonly returned for a single ticker.
        if len(tickers) == 1:
            close_frame = downloaded[["Close"]].rename(columns={"Close": tickers[0]})
        else:
            return pd.DataFrame()
    else:
        return pd.DataFrame()

    close_frame.columns = [str(column) for column in close_frame.columns]
    return close_frame


def download_close_prices(ticker_start_dates: dict[str, date], end_exclusive: date) -> dict[str, dict[date, float]]:
    """Download unadjusted daily Close data in controlled ticker batches."""
    prices: dict[str, dict[date, float]] = defaultdict(dict)
    grouped: dict[date, list[str]] = defaultdict(list)
    for ticker, first_date in ticker_start_dates.items():
        grouped[first_date].append(ticker)

    successful_batches = 0
    failed_batches: list[str] = []

    for first_date in sorted(grouped):
        symbols = sorted(set(grouped[first_date]))
        for offset in range(0, len(symbols), BATCH_SIZE):
            batch = symbols[offset : offset + BATCH_SIZE]
            frame: pd.DataFrame | None = None
            last_error: Exception | None = None

            for attempt in range(1, YF_RETRIES + 1):
                try:
                    logger.info(
                        "Downloading Close for %d tickers from %s through %s (exclusive)",
                        len(batch),
                        first_date.isoformat(),
                        end_exclusive.isoformat(),
                    )
                    raw = yf.download(
                        tickers=batch,
                        start=first_date.isoformat(),
                        end=end_exclusive.isoformat(),
                        interval="1d",
                        auto_adjust=False,
                        actions=False,
                        group_by="column",
                        multi_level_index=True,
                        threads=False,
                        progress=False,
                        keepna=False,
                        timeout=30,
                    )
                    frame = extract_close_frame(raw, batch)
                    successful_batches += 1
                    break
                except Exception as exc:  # network/rate-limit/transient errors
                    last_error = exc
                    logger.warning("Yahoo Finance batch attempt %d/%d failed: %s", attempt, YF_RETRIES, exc)
                    if attempt < YF_RETRIES:
                        time.sleep(YF_RETRY_DELAYS_SECONDS[attempt - 1])

            if frame is None:
                failed_batches.append(
                    f"{first_date.isoformat()} [{', '.join(batch)}]: {last_error}"
                )
                continue

            if frame.empty:
                logger.warning("Yahoo Finance returned no Close data for batch: %s", ", ".join(batch))
                continue

            frame.index = pd.to_datetime(frame.index, errors="coerce")
            frame = frame.loc[frame.index.notna()]
            for ticker in batch:
                if ticker not in frame.columns:
                    logger.warning("Ticker missing from Yahoo Finance response: %s", ticker)
                    continue
                series = pd.to_numeric(frame[ticker], errors="coerce")
                for timestamp, value in series.items():
                    if pd.notna(value):
                        prices[ticker][timestamp.date()] = round(float(value), 2)

    if successful_batches == 0 and ticker_start_dates:
        detail = "\n".join(failed_batches)
        raise RuntimeError("All Yahoo Finance download batches failed. " + detail)

    if failed_batches:
        logger.warning("%d Yahoo Finance batch(es) failed after retries.", len(failed_batches))
        for failure in failed_batches:
            logger.warning("Yahoo Finance failure: %s", failure)

    return prices


def build_rows_for_tab(
    tab: dict[str, Any],
    prices: dict[str, dict[date, float]],
) -> tuple[list[list[Any]], list[tuple[date, list[str]]]]:
    """Build one row per date with at least one available price for this tab."""
    rows: list[list[Any]] = []
    skipped: list[tuple[date, list[str]]] = []

    for day in tab["work_dates"]:
        # ISO date text is unambiguous when sent with USER_ENTERED. The
        # destination cells are then formatted to display DD-MM-YYYY.
        row: list[Any] = [day.isoformat()]
        missing: list[str] = []
        available_count = 0

        for ticker in tab["tickers"]:
            if not ticker:
                row.append("")
                continue
            value = prices.get(ticker, {}).get(day)
            if value is None:
                row.append("")
                missing.append(ticker)
            else:
                row.append(value)
                available_count += 1

        if available_count == 0:
            # Do not append an entirely empty row. Stop this tab at the first
            # missing date so a later date cannot move the sheet's max date
            # past this gap. The same date will be retried on the next run.
            skipped.append((day, missing))
            break

        rows.append(row)
        if missing:
            logger.warning(
                "%s %s: blank prices for %d/%d tickers: %s",
                tab["name"],
                day.strftime(DATE_FORMAT),
                len(missing),
                len(tab["tickers"]),
                ", ".join(missing),
            )

    return rows, skipped


def update_tab(tab: dict[str, Any], rows: list[list[Any]]) -> int:
    if not rows:
        logger.info("%s: no rows to append.", tab["name"])
        return 0

    # A single append request per tab. Successful tabs are not repeated on a
    # rerun because their last date will already have advanced.
    worksheet = tab["worksheet"]
    start_row = tab["next_row_number"]
    end_row = start_row + len(rows) - 1
    worksheet.append_rows(
        rows,
        # ISO YYYY-MM-DD is interpreted unambiguously as a date; the cell
        # number format below controls its visible DD-MM-YYYY presentation.
        value_input_option="USER_ENTERED",
        insert_data_option="INSERT_ROWS",
        table_range="A1",
    )
    worksheet.format(
        f"A{start_row}:A{end_row}",
        {"numberFormat": {"type": "DATE", "pattern": "dd-mm-yyyy"}},
    )
    logger.info(
        "%s: appended %d row(s), %s through %s",
        tab["name"], len(rows), rows[0][0], rows[-1][0],
    )
    return len(rows)


def main() -> int:
    logger.info("Starting Yahoo Finance to Google Sheets updater.")
    today = datetime.now(TIMEZONE).date()
    logger.info("Current India date: %s", today.strftime(DATE_FORMAT))

    spreadsheet = connect_to_spreadsheet()
    try:
        masterdata_ws = spreadsheet.worksheet(MASTERDATA_TAB)
    except gspread.WorksheetNotFound as exc:
        raise RuntimeError(f"Google Sheets tab not found: {MASTERDATA_TAB!r}.") from exc

    holidays = parse_holidays(masterdata_ws)

    tabs: list[dict[str, Any]] = []
    failed_tabs: list[str] = []
    for tab_name in DATA_TABS:
        try:
            tabs.append(inspect_data_tab(spreadsheet, tab_name, today, holidays))
        except Exception as exc:
            failed_tabs.append(f"{tab_name}: {exc}")
            logger.exception("Could not inspect tab %s; continuing with other tabs.", tab_name)

    if not tabs:
        logger.error("None of the destination tabs could be inspected.")
        return 1

    # A ticker may occur in more than one tab. Fetch it once, beginning at the
    # earliest date required by any tab that contains it.
    ticker_start_dates: dict[str, date] = {}
    for tab in tabs:
        if not tab["work_dates"]:
            continue
        first_needed = tab["work_dates"][0]
        for ticker in tab["tickers"]:
            if not ticker:
                continue
            current = ticker_start_dates.get(ticker)
            if current is None or first_needed < current:
                ticker_start_dates[ticker] = first_needed

    if not ticker_start_dates:
        logger.info("All seven data tabs are already up to date.")
        return 0

    # yfinance's end parameter is exclusive; tomorrow includes today's daily bar.
    prices = download_close_prices(ticker_start_dates, today + timedelta(days=1))

    updated_tabs = 0
    total_rows = 0

    for tab in tabs:
        rows, skipped_dates = build_rows_for_tab(tab, prices)
        for skipped_day, missing in skipped_dates:
            logger.warning(
                "%s %s: no Close price returned for any of its tickers; date not appended. "
                "It will be checked again on the next run.",
                tab["name"],
                skipped_day.strftime(DATE_FORMAT),
            )
        try:
            appended = update_tab(tab, rows)
            if appended:
                updated_tabs += 1
                total_rows += appended
        except Exception as exc:
            failed_tabs.append(f"{tab['name']}: {exc}")
            logger.exception("Failed updating tab %s", tab["name"])

    logger.info("Finished. Updated %d tab(s), appended %d row(s).", updated_tabs, total_rows)
    if failed_tabs:
        raise RuntimeError("One or more tabs failed to update:\n" + "\n".join(failed_tabs))

    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        logger.exception("Updater failed.")
        sys.exit(1)
