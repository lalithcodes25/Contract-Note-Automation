"""Contract-note -> Excel (Google Drive) pipeline.

Segments (independent, run together or alone):
  stocks : Stock_Trades + Stock_Charges   (status file: run_status.json)
  fno    : FNO_Trades   + FNO_Charges     (status file: run_status_fno.json)
Total_Charges (5th sheet) is rebuilt on every save with LIVE Excel formulas
(SUMIF by date over Stock_Charges + FNO_Charges).

Run with --help for the list of options.
"""
import os

os.environ["OPENBLAS_NUM_THREADS"] = "1"
os.environ["OMP_NUM_THREADS"] = "1"

from datetime import datetime, timedelta
import email
import imaplib
import io
import json
from openpyxl.styles import PatternFill, Font
import re
import shutil
import sys
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

import camelot
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
import pandas as pd
from pypdf import PdfReader, PdfWriter
from dotenv import load_dotenv
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload

SCOPES = ["https://www.googleapis.com/auth/drive"]

# Load variables from .env file
load_dotenv()

EMAIL_USER = os.getenv("EMAIL_USER")
EMAIL_PASS = os.getenv("EMAIL_PASS")
IMAP_SERVER = os.getenv("IMAP_SERVER")
DOWNLOAD_DIR = os.getenv("DOWNLOAD_DIR")
PDF_PASSWORD = os.getenv("PDF_PASSWORD")
EXCEL_PATH = os.getenv("EXCEL_PATH") or "./trade_book.xlsx"

# ----------------------------------------------------------------------------
# Schema / configuration
# ----------------------------------------------------------------------------
SEGMENTS = ("stocks", "fno")
SEGMENT_CFG = {
    "stocks": {
        "trades": "Stock_Trades",
        "charges": "Stock_Charges",
        "status": "run_status.json",  # same file as before (backwards compatible)
        "trades_table": "StockTradesTable",
        "charges_table": "StockChargesTable",
    },
    "fno": {
        "trades": "FNO_Trades",
        "charges": "FNO_Charges",
        "status": "run_status_fno.json",
        "trades_table": "FNOTradesTable",
        "charges_table": "FNOChargesTable",
    },
}
TOTAL_SHEET = "Total_Charges"
TOTAL_TABLE = "TotalChargesTable"

TRADE_COLS = [
    "date",
    "stock name",
    "B/S",
    "qty",
    "price of share",
    "brokerage per share",
    "total value",
]
TRADE_NUM = ["qty", "price of share", "brokerage per share", "total value"]
CHARGE_COLS = [
    "date",
    "brokerage",
    "stt",
    "other charges (excep brokerage, stt)",
    "total charges",
]
CHARGE_NUM = CHARGE_COLS[1:]

# Rounding tolerance used by the reconciliation checks (rupees).
# The contract note rounds each column separately, so NET TOTAL can differ
# from cash + F&O by 0.01 (e.g. 1.44 + 6.49 shows as 7.94).
TOL_CHARGES = 0.05
# When True, a stock-trade value that does not tie to the NCL-Cash obligation
# marks the date as Error and nothing is written for it.
STOCK_RECON_BLOCKING = True

USAGE = """
Usage: python contract_notes.py [dates] [options]

Segment selection (default = BOTH segments):
  --stocks         only Stock_Trades / Stock_Charges
  --fno            only FNO_Trades / FNO_Charges
  (both flags, or neither  -> both segments)

Which dates:
  (nothing)        catch-up: every date after the last successful run of each
                   selected segment, plus dates previously marked 'Error'
  20261130 | 2026-11-30 | 30-11-2026-contract-notes_XNY058.pdf
                   one or more explicit dates
  --all            every contract-note PDF found in the mailbox (historical sync)
  --from YYYYMMDD  process each date from this date through yesterday
Behaviour:
  --strict         ignore run_status; compare extracted rows with the rows already
                   in Excel for that date. Identical -> untouched.
                   Different -> that date's rows are replaced.
                   (without --strict rows are only ever appended, never de-duplicated;
                    a date that is already in a sheet is skipped)

Testing / safety:
  --dry-run        full run but writes ONLY to <excel>_dryrun.xlsx, no Drive upload,
                   no run_status changes, PDFs are kept
  --local          do not touch Google Drive; use EXCEL_PATH on disk (file is kept)
  --offline        do not connect to e-mail; use PDFs already in DOWNLOAD_DIR
  --debug-tables   print the tables camelot extracted (to check layout detection)
  -h, --help       this text

Examples:
  python contract_note_automation.py                              # daily run, both segments
  python contract_note_automation.py --fno                        # only F&O catch-up
  python contract_note_automation.py --all                        # full history, both segments
  python contract_note_automation.py --all --stocks               # full history, stocks only
  python contract_note_automation.py 20261130 --strict --fno      # re-verify F&O for one day
  python contract_note_automation.py 20261130 --dry-run --local --offline
"""


class Config:
  """Run-time options + the in-memory workbook."""

  def __init__(self, dry_run=False, offline=False, local=False,
               debug_tables=False, work_path=EXCEL_PATH):
    self.dry_run = dry_run
    self.offline = offline
    self.local = local
    self.debug_tables = debug_tables
    self.work_path = work_path
    self.book = {}
    self.saved_any = False


# ----------------------------------------------------------------------------
# Status tracking (one JSON file per segment, so segments stay independent)
# ----------------------------------------------------------------------------
def _status_path(segment):
  return SEGMENT_CFG[segment]["status"]


def _read_status(segment):
  path = _status_path(segment)
  if not os.path.exists(path):
    return {}
  try:
    with open(path, "r") as f:
      data = json.load(f)
    return data if isinstance(data, dict) else {}
  except (IOError, json.JSONDecodeError):
    return {}


def get_last_run_date(segment):
  """Latest date marked 'Success' or 'Not Found' for this segment."""
  dates = []
  try:
    for d, status in _read_status(segment).items():
      if status in ("Success", "Not Found"):
        dates.append(datetime.strptime(d.split()[0], "%Y-%m-%d").date())
  except ValueError:
    return None
  return max(dates) if dates else None

def get_first_status_date(segment):
    """Earliest date recorded in this segment's status JSON."""
    dates = []

    for d in _read_status(segment):
        try:
            dates.append(
                datetime.strptime(d.split()[0], "%Y-%m-%d").date()
            )
        except (ValueError, IndexError):
            continue

    return min(dates) if dates else None

def get_error_dates(segment):
  """Sorted dates marked 'Error' for this segment."""
  out = set()
  try:
    for d, status in _read_status(segment).items():
      if status == "Error":
        out.add(datetime.strptime(d.split()[0], "%Y-%m-%d").date())
  except ValueError:
    return []
  return sorted(out)


def update_status(segment, target_date, status, cfg=None):
  if cfg is not None and cfg.dry_run:
    print(f"    [dry-run] status[{segment}] {target_date} -> {status} (not saved)")
    return
  data = _read_status(segment)
  date_str = f"{target_date.strftime('%Y-%m-%d')} ({target_date.strftime('%A')})"
  data[date_str] = status
  sorted_data = dict(
      sorted(
          data.items(),
          key=lambda x: datetime.strptime(x[0].split()[0], "%Y-%m-%d"),
      )
  )
  with open(_status_path(segment), "w") as f:
    json.dump(sorted_data, f, indent=4)


def is_date_processed(segment, target_date):
  """True only if this segment already succeeded for target_date."""
  date_str = f"{target_date.strftime('%Y-%m-%d')} ({target_date.strftime('%A')})"
  return _read_status(segment).get(date_str) == "Success"


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def get_client_suffix(download_dir):
  if not os.path.exists(download_dir):
    return "XNY058"
  for f in os.listdir(download_dir):
    if f.endswith(".pdf") and "_unlocked" not in f:
      match = re.search(r"-contract-notes_(.*?)\.pdf", f)
      if match:
        return match.group(1)
  return "XNY058"


def _parse_single_date(token):
  s = token.strip()
  if re.match(r"^\d{8}$", s):
    return datetime.strptime(s, "%Y%m%d").date()
  if ".pdf" in s.lower():
    match = re.search(r"(\d{2})-(\d{2})-(\d{4})", s)
    if match:
      d, m, y = match.groups()
      return datetime(int(y), int(m), int(d)).date()
  return datetime.strptime(s, "%Y-%m-%d").date()


def clean_val(val):
  s = str(val).strip()
  if not s or s == "nan":
    return 0.0
  s = s.replace("₹", "").replace(",", "").strip()
  if s.startswith("(") and s.endswith(")"):
    s = "-" + s[1:-1]
  try:
    return float(s)
  except ValueError:
    return 0.0


def _norm(val):
  """Lower-case, whitespace-collapsed text of a table cell."""
  return re.sub(r"\s+", " ", str(val)).strip().lower()


def _find_idx(cells, pred, default=None):
  for i, c in enumerate(cells):
    if pred(c):
      return i
  return default


def _norm_date_value(v):
  """Returns 'YYYYMMDD' text for the many shapes a date cell can take."""
  if v is None or (isinstance(v, float) and pd.isna(v)):
    return None
  s = str(v).strip()
  m = re.fullmatch(r"(\d{8})(?:\.0+)?", s)
  if m:
    return m.group(1)
  m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
  if m:
    return "".join(m.groups())
  return None


def _clean_contract_name(raw_contract):
    """
    Extract the actual contract/security name from the description.

    Examples:
      SENSEX26N1275700PE- / / 12 November 2026
          -> SENSEX26N1275700PE

      NIFTY26DECFUT / 30 December 2026
          -> NIFTY26DECFUT

      INFY -A
          -> INFY -A
    """
    name = str(raw_contract).strip()

    if not name or name.lower() == "nan":
        return ""

    # Contract description may contain expiry information after '/'.
    name = name.split("/")[0].strip()

    # Remove exchange suffixes.
    name = re.sub(
        r"\s*-\s*(NSE|BSE|NFO|BFO|MCX)\s*$",
        "",
        name,
        flags=re.I,
    ).strip()

    # Remove trailing punctuation, including the PE- case.
    name = re.sub(r"[-\s.,;:]+$", "", name).strip()

    return name


def _looks_like_derivative(name):
    """
    Recognise derivative contract names, including names ending in PE-,
    CE-, or FUT- in the original PDF extraction.
    """
    token = str(name).strip().split()[0] if str(name).strip() else ""

    token = re.sub(r"[^A-Z0-9]+$", "", token.upper())

    return (
        bool(re.search(r"\d", token))
        and bool(re.search(r"(CE|PE|FUT)$", token))
    )


def _segment_has_activity(seg):
    """
    Determine whether the charges summary indicates activity in a segment.
    """
    if seg is None:
        return False

    for field in (
        "obligation",
        "net_amount",
        "brokerage",
        "stt",
        "other",
    ):
        value = seg.get(field)

        if value is not None and abs(float(value)) > TOL_CHARGES:
            return True

    return False

def _concat(a, b):
  if a.empty:
    return b.copy()
  if b.empty:
    return a.copy()
  return pd.concat([a, b], ignore_index=True)


# ----------------------------------------------------------------------------
# E-mail download (unchanged logic)
# ----------------------------------------------------------------------------
def extract_pdf_recursively(msg, target_filename, download_dir):
  downloaded = False
  for part in msg.walk():
    content_type = part.get_content_type()
    if content_type == "message/rfc822":
      payload = part.get_payload()
      if isinstance(payload, list):
        for sub_msg in payload:
          if downloaded:
            break
          if extract_pdf_recursively(sub_msg, target_filename, download_dir):
            downloaded = True
      elif isinstance(payload, email.message.Message):
        if extract_pdf_recursively(payload, target_filename, download_dir):
          downloaded = True
      if downloaded:
        break

    filename = part.get_filename()
    if filename and filename.lower() == target_filename.lower():
      filepath = os.path.join(download_dir, filename)
      if not os.path.exists(filepath):
        payload_data = part.get_payload(decode=True)
        if payload_data:
          with open(filepath, "wb") as f:
            f.write(payload_data)
          print(f"Downloaded: {filename} to {download_dir}")
          downloaded = True
      else:
        print(f"Skipped download (already exists): {filename}")
        downloaded = True
  return downloaded


def cleanup_downloads():
  """Scans download directory and removes all remaining PDF files."""
  if not DOWNLOAD_DIR or not os.path.exists(DOWNLOAD_DIR):
    return

  print(f"Scanning directory for PDF cleanup: {DOWNLOAD_DIR}")
  deleted_count = 0

  for filename in os.listdir(DOWNLOAD_DIR):
    if filename.lower().endswith(".pdf"):
      file_path = os.path.join(DOWNLOAD_DIR, filename)
      try:
        os.remove(file_path)
        print(f"Deleted: {filename}")
        deleted_count += 1
      except Exception as e:
        print(f"Failed to delete {filename}: {e}")

  print(f"Cleanup complete. Successfully removed {deleted_count} PDF file(s).")


def download_all_contract_notes(mail, from_date=None, end_date=None):
  """Downloads all contract note PDFs from the inbox into DOWNLOAD_DIR."""
  if not os.path.exists(DOWNLOAD_DIR):
    os.makedirs(DOWNLOAD_DIR)

  print("Searching inbox for all contract-note emails...")
  status, messages = mail.search(None, 'X-GM-RAW "contract-notes"')
  email_ids = messages[0].split() if messages and messages[0] else []
  print(f"Found {len(email_ids)} matching email(s). Downloading attachments...")

  for e_id in email_ids:
    res, msg_data = mail.fetch(e_id, "(RFC822)")
    for response_part in msg_data:
      if isinstance(response_part, tuple):
        msg = email.message_from_bytes(response_part[1])
        for part in msg.walk():
          filename = part.get_filename()
          if (
              filename
              and "contract-notes" in filename.lower()
              and not filename.endswith("_unlocked.pdf")
          ):
            match = re.search(
                r"(\d{2})-(\d{2})-(\d{4})-contract-notes",
                filename
            )

            if not match:
              continue

            day, month, year = match.groups()
            pdf_date = datetime(int(year), int(month), int(day)).date()

            if from_date and pdf_date < from_date:
              continue

            if end_date and pdf_date > end_date:
              continue

            filepath = os.path.join(DOWNLOAD_DIR, filename)
            if not os.path.exists(filepath):
              payload_data = part.get_payload(decode=True)
              if payload_data:
                with open(filepath, "wb") as f:
                  f.write(payload_data)
                print(f"Downloaded: {filename}")


# ----------------------------------------------------------------------------
# PDF parsing
# ----------------------------------------------------------------------------
def dump_tables(tables):
  """Debug helper: shows what camelot extracted."""
  for i, t in enumerate(tables):
    df = t.df
    print(f"    [table {i}] page={getattr(t, 'page', '?')} shape={df.shape}")
    for r in range(min(2, len(df))):
      print("        ", [" ".join(str(v).split())[:26] for v in df.iloc[r].values])


def _classify_charge(desc):
  """Maps a row label of the charges summary to a field name."""
  if desc.startswith("pay in"):
    return "obligation"
  if desc.startswith("net amount"):
    return "net_amount"
  if desc.startswith("taxable value"):
    return "brokerage"
  if desc.startswith("securities transaction tax"):
    return "stt"
  if desc.startswith(
      ("exchange transaction", "clearing", "cgst", "sgst", "igst", "sebi", "stamp")
  ):
    return "other"
  return None


def parse_charges_summary(tables):
  """Reads the NCL-Cash | NCL-F&O | NET TOTAL table by HEADER NAME.

  Returns (summary, row_checks):
    summary = {"cash": {...}, "fno": {...} or None, "net": {...}}
    each segment dict holds obligation, net_amount (signed) and the absolute
    brokerage / stt / other charges.
  """
  for t in tables:
    df = t.df
    if df.empty:
      continue
    header = None
    for r in range(min(3, len(df))):
      cells = [_norm(v) for v in df.iloc[r].values]
      if any("net total" in c for c in cells) and any("cash" in c for c in cells):
        header = (r, cells)
        break
    if header is None:
      continue

    r0, cells = header
    cols = {
        "cash": _find_idx(cells, lambda c: "cash" in c),
        "fno": _find_idx(
            cells, lambda c: "f&o" in c or "f & o" in c or "fno" in c
        ),
        "net": _find_idx(cells, lambda c: "net total" in c),
    }

    def blank():
      return {"obligation": None, "net_amount": None,
              "brokerage": 0.0, "stt": 0.0, "other": 0.0}

    summary = {k: (blank() if cols[k] is not None else None) for k in cols}
    row_checks = []
    for r in range(r0 + 1, len(df)):
      row = df.iloc[r]
      desc = _norm(row.iloc[0])
      kind = _classify_charge(desc)
      if kind is None:
        continue
      vals = {}
      for name, ci in cols.items():
        if ci is None:
          continue
        v = clean_val(row.iloc[ci])
        vals[name] = v
        if kind in ("obligation", "net_amount"):
          summary[name][kind] = v
        else:
          summary[name][kind] += abs(v)
      if len(vals) == 3:
        row_checks.append((desc, vals["cash"], vals["fno"], vals["net"]))
    return summary, row_checks

  raise ValueError(
      "Charges summary table (NCL-Cash / NCL-F&O / NET TOTAL) not found in PDF."
  )


def _charges_df(trade_date, seg, has_trades):
  brokerage, stt, other = seg["brokerage"], seg["stt"], seg["other"]
  total = brokerage + stt + other
  if not has_trades and round(total, 2) == 0:
    return pd.DataFrame(columns=CHARGE_COLS)  # nothing happened in this segment
  return pd.DataFrame([{
      "date": trade_date,
      "brokerage": round(brokerage, 2),
      "stt": round(stt, 2),
      "other charges (excep brokerage, stt)": round(other, 2),
      "total charges": round(total, 2),
  }], columns=CHARGE_COLS)


def _check_charges_reconcile(label, seg):
  """total charges must equal |net amount - pay in/out obligation|."""
  total = seg["brokerage"] + seg["stt"] + seg["other"]
  ob, net = seg["obligation"], seg["net_amount"]
  if ob is None or net is None:
    if round(total, 2) == 0:
      return
    raise ValueError(
        f"{label}: obligation / net-amount row missing in charges summary."
    )
  expected = abs(net - ob)
  if abs(total - expected) > TOL_CHARGES:
    raise ValueError(
        f"{label}: charges {total:.2f} do not reconcile with |net amount - "
        f"obligation| = {expected:.2f}."
    )



def _check_trade_value_reconcile(
    label,
    trades_df,
    obligation,
    extra_tol=0.0,
):
    """
    -(sum of signed qty * price) must equal the pay-in/pay-out
    obligation.

    Includes a rounding allowance for prices rounded to two decimals.
    """

    if obligation is None:
        raise ValueError(
            f"{label}: pay-in/pay-out obligation not found."
        )

    if trades_df.empty:
        traded = 0.0
        qty_sum = 0.0
    else:
        traded = -float(
            (
                trades_df["qty"]
                * trades_df["price of share"]
            ).sum()
        )

        qty_sum = float(
            trades_df["qty"].abs().sum()
        )

    # Half-paisa rounding allowance per traded unit.
    rounding_tolerance = 0.005 * qty_sum

    tol = TOL_CHARGES + rounding_tolerance + extra_tol

    if abs(traded - obligation) > tol:
        raise ValueError(
            f"{label}: trades total {traded:.2f} "
            f"!= obligation {obligation:.2f} "
            f"(tolerance {tol:.2f}). "
            "A row may be missing or mis-parsed."
        )

def _find_annexure_header(df):
    """
    Identify the detailed equity or derivatives annexure header.

    Deliberately requires 'Net Rate per Unit' so that the aggregated
    F&O WAP summary table is not mistaken for the detailed annexure.
    """
    for r in range(min(5, len(df))):
        cells = [_norm(v) for v in df.iloc[r].values]

        contract_idx = _find_idx(
            cells,
            lambda c: (
                "contract description" in c
                or ("security" in c and "description" in c)
            )
        )

        side_idx = _find_idx(
            cells,
            lambda c: "buy" in c and "sell" in c
        )

        qty_idx = _find_idx(
            cells,
            lambda c: "quantity" in c or c == "qty"
        )

        price_idx = _find_idx(
            cells,
            lambda c: (
                "net rate" in c
                and "unit" in c
                and "closing" not in c
            )
        )

        brokerage_idx = _find_idx(
            cells,
            lambda c: "brokerage" in c
        )

        if (
            contract_idx is not None
            and side_idx is not None
            and qty_idx is not None
            and price_idx is not None
        ):
            return r, {
                "contract": contract_idx,
                "side": side_idx,
                "qty": qty_idx,
                "price": price_idx,
                "brokerage": brokerage_idx,
            }

    return None, None


def _extract_annexure_rows(tables, trade_date, segment):
    """
    Extract rows from detailed annexure tables.

    Supports:
      - Multiple Camelot tables.
      - Repeated headers.
      - Headerless continuation tables.
      - Derivatives-only contract notes.
      - Stock-only contract notes.

    Stock extraction:
      - Accepts only non-derivative contracts.

    F&O extraction is handled separately by parse_fno_trades().
    """

    rows = []
    active = False
    found_table = False
    indices = None
    expected_columns = None

    for table_number, table in enumerate(tables):
        df = table.df

        if df.empty:
            continue

        header_row, detected_indices = _find_annexure_header(df)

        if header_row is not None:
            indices = detected_indices
            expected_columns = df.shape[1]
            active = True
            found_table = True

            print(
                f"    -> [{segment}] Detailed annexure header found "
                f"in Camelot table #{table_number}"
            )

            start_row = header_row + 1

        elif active and indices is not None:
            if df.shape[1] != expected_columns:
                active = False
                indices = None
                expected_columns = None
                continue

            start_row = 0

        else:
            continue

        max_idx = max(
            v for v in indices.values()
            if v is not None
        )

        if df.shape[1] <= max_idx:
            active = False
            indices = None
            expected_columns = None
            continue

        extracted = []

        for r in range(start_row, len(df)):
            row = df.iloc[r]

            raw_contract = str(
                row.iloc[indices["contract"]]
            ).strip()

            if not raw_contract or raw_contract.lower() == "nan":
                continue

            name = _clean_contract_name(raw_contract)

            if not name:
                continue

            # ----------------------------------------------------
            # CRITICAL: Skip derivatives BEFORE checking the rate.
            # ----------------------------------------------------
            if segment == "stocks" and _looks_like_derivative(name):
                print(
                    f"    -> [stocks] Ignoring derivative contract "
                    f"'{name}' in equity extraction."
                )
                continue

            side = str(
                row.iloc[indices["side"]]
            ).strip().upper()

            if side not in ("B", "S"):
                continue

            qty_raw = clean_val(row.iloc[indices["qty"]])

            if qty_raw == 0:
                raise ValueError(
                    f"[{segment}] Invalid quantity in Camelot table "
                    f"#{table_number}, row {r + 1}: {name}"
                )

            price = clean_val(row.iloc[indices["price"]])

            if price <= 0:
                raise ValueError(
                    f"[{segment}] Invalid net rate in Camelot table "
                    f"#{table_number}, row {r + 1}: {name}"
                )

            qty = abs(qty_raw)
            qty = int(qty) if qty.is_integer() else qty

            brokerage = 0.0

            if indices["brokerage"] is not None:
                brokerage = abs(
                    clean_val(row.iloc[indices["brokerage"]])
                )

            if segment == "stocks":
                name = re.sub(r"\s*-A$", "", name, flags=re.I).strip()

                brokerage_per_unit = brokerage

            else:
                brokerage_per_unit = brokerage / abs(qty)

            extracted.append({
                "date": trade_date,
                "stock name": name,
                "B/S": side,
                "qty": -qty if side == "S" else qty,
                "price of share": price,
                "brokerage per share": brokerage_per_unit,
                "total value": round(abs(qty) * price, 2),
            })

        if extracted:
            if header_row is None:
                print(
                    f"    -> [{segment}] Continuation table "
                    f"#{table_number}: {len(extracted)} row(s)"
                )

            rows.extend(extracted)

        elif header_row is None:
            # A headerless table with no valid rows should not be
            # assumed to be a continuation of this annexure.
            active = False
            indices = None
            expected_columns = None

    return rows, found_table


# ---- Stocks ----------------------------------------------------------------


def build_stock_data(tables, summary, trade_date):
    """
    Builds stock trades from the detailed equity annexure.

    If the PDF contains only derivatives:
      - Returns empty stock trades when NCL-Cash has no activity.
      - Raises an error if NCL-Cash indicates missing stock activity.
    """

    trade_rows, found_table = _extract_annexure_rows(
        tables,
        trade_date,
        "stocks",
    )

    trades_df = pd.DataFrame(
        trade_rows,
        columns=TRADE_COLS,
    )

    cash = summary["cash"]

    if cash is None:
        raise ValueError(
            "NCL-Cash column missing in charges summary."
        )

    _check_charges_reconcile("Stocks", cash)

    # No stock trades were extracted.
    if trades_df.empty:
        if _segment_has_activity(cash):
            raise ValueError(
                "Stock activity exists in NCL-Cash summary, but no "
                "valid equity trade rows were found in the detailed "
                "equity annexure. Check the PDF tables."
            )

        # No stock activity: an absent equity table is acceptable.
        print(
            "    -> Stocks: no equity trades found and NCL-Cash "
            "shows no activity. Treating stocks as empty."
        )

    elif STOCK_RECON_BLOCKING:
        _check_trade_value_reconcile(
            "Stocks",
            trades_df,
            cash["obligation"],
            extra_tol=cash["brokerage"],
        )

    charges_df = _charges_df(
        trade_date,
        cash,
        has_trades=not trades_df.empty,
    )

    print(
        f"    -> Stocks: {len(trades_df)} trade row(s) "
        f"extracted from detailed annexure."
    )

    return trades_df, charges_df
# ---- F&O -------------------------------------------------------------------




def parse_fno_trades(tables, trade_date):
    """
    Extract F&O transactions from the detailed Derivatives annexure.

    Supports:
      - Multiple derivatives tables.
      - Repeated headers.
      - Headerless continuation tables.
      - Derivative descriptions with trailing hyphens.
      - Zero-rate placeholder rows.
      - Stock-only contract notes.
    """

    rows = []
    found_table = False

    active_schema = None
    active_column_count = None

    def find_fno_header(df):
        for r in range(min(5, len(df))):
            cells = [_norm(v) for v in df.iloc[r].values]

            contract_idx = _find_idx(
                cells,
                lambda c: (
                    "contract description" in c
                    and "security" not in c
                )
            )

            side_idx = _find_idx(
                cells,
                lambda c: "buy" in c and "sell" in c
            )

            qty_idx = _find_idx(
                cells,
                lambda c: c.startswith("quantity")
            )

            rate_idx = _find_idx(
                cells,
                lambda c: (
                    "net rate" in c
                    and "unit" in c
                    and "closing" not in c
                )
            )

            brokerage_idx = _find_idx(
                cells,
                lambda c: "brokerage" in c
            )

            if all(x is not None for x in (
                contract_idx,
                side_idx,
                qty_idx,
                rate_idx,
                brokerage_idx,
            )):
                return r, {
                    "contract": contract_idx,
                    "side": side_idx,
                    "qty": qty_idx,
                    "rate": rate_idx,
                    "brokerage": brokerage_idx,
                    "brokerage_per_unit": (
                        "per unit" in cells[brokerage_idx]
                    ),
                }

        return None, None

    def extract_rows(df, start_row, schema, table_index):
        extracted = []

        for r in range(start_row, len(df)):
            row = df.iloc[r]

            raw_contract = str(
                row.iloc[schema["contract"]]
            ).strip()

            if not raw_contract or raw_contract.lower() == "nan":
                continue

            if "contract description" in _norm(raw_contract):
                continue

            if "total" in raw_contract.lower():
                continue

            name = _clean_contract_name(raw_contract)

            if not name:
                continue

            # F&O parser must never accept an equity security.
            if not _looks_like_derivative(name):
                continue

            side = str(
                row.iloc[schema["side"]]
            ).strip().upper()

            # Carry-forward rows are not trades.
            if side in ("BF", "CF"):
                continue

            if side not in ("B", "S"):
                continue

            qty_raw = clean_val(row.iloc[schema["qty"]])
            rate = clean_val(row.iloc[schema["rate"]])

            # Zero or missing values are not actual trade rows.
            # If real activity exists in the summary, build_fno_data()
            # will catch missing transactions during validation.
            if qty_raw <= 0 or rate <= 0:
                print(
                    f"    -> [fno] Skipping zero/invalid quantity or "
                    f"net-rate row in table #{table_index}, "
                    f"row {r + 1}: {name}"
                )
                continue

            qty = abs(qty_raw)

            brokerage_raw = clean_val(
                row.iloc[schema["brokerage"]]
            )

            if schema["brokerage_per_unit"]:
                brokerage_per_unit = abs(brokerage_raw)
            else:
                brokerage_per_unit = abs(brokerage_raw) / qty

            signed_qty = -qty if side == "S" else qty

            extracted.append({
                "date": trade_date,
                "stock name": name,
                "B/S": side,
                "qty": signed_qty,
                "price of share": rate,
                "brokerage per share": brokerage_per_unit,
                "total value": round(qty * rate, 2),
            })

        return extracted

    for table_index, table in enumerate(tables):
        df = table.df

        if df.empty:
            continue

        header_row, schema = find_fno_header(df)

        if schema is not None:
            found_table = True
            active_schema = schema
            active_column_count = df.shape[1]

            print(
                f"    -> F&O: detailed annexure header found "
                f"in Camelot table #{table_index}"
            )

            extracted = extract_rows(
                df,
                header_row + 1,
                active_schema,
                table_index,
            )

            if extracted:
                print(
                    f"    -> F&O: extracted {len(extracted)} "
                    f"row(s) from table #{table_index}"
                )

            rows.extend(extracted)
            continue

        # Process headerless continuation tables only when their
        # column layout matches the last recognised F&O table.
        if (
            active_schema is not None
            and df.shape[1] == active_column_count
        ):
            extracted = extract_rows(
                df,
                0,
                active_schema,
                table_index,
            )

            if extracted:
                print(
                    f"    -> F&O: continuation table #{table_index}, "
                    f"{len(extracted)} row(s)"
                )
                rows.extend(extracted)
            else:
                active_schema = None
                active_column_count = None

        elif active_schema is not None:
            active_schema = None
            active_column_count = None

    trades_df = pd.DataFrame(
        rows,
        columns=TRADE_COLS,
    )

    print(
        f"    -> F&O: {len(trades_df)} trade row(s) "
        f"extracted from detailed annexure."
    )

    return trades_df, found_table


def build_fno_data(tables, summary, trade_date):
    trades_df, found_table = parse_fno_trades(
        tables,
        trade_date,
    )

    fno = summary["fno"]

    if fno is None:
        if not trades_df.empty:
            raise ValueError(
                "F&O trades found but NCL-F&O column missing "
                "in charges summary."
            )

        return trades_df, pd.DataFrame(columns=CHARGE_COLS)

    _check_charges_reconcile("F&O", fno)

    # No actual F&O transactions were extracted.
    if trades_df.empty:
        if _segment_has_activity(fno):
            raise ValueError(
                "F&O activity exists in NCL-F&O summary, but no "
                "valid derivative trade rows were found in the "
                "detailed Derivatives annexure. Check the PDF tables."
            )

        print(
            "    -> F&O: no derivative trades found and NCL-F&O "
            "shows no activity. Treating F&O as empty."
        )

    else:
        brk = float(
            (
                trades_df["qty"].abs()
                * trades_df["brokerage per share"]
            ).sum()
        )

        if abs(brk - fno["brokerage"]) > max(
            1.0,
            0.02 * fno["brokerage"],
        ):
            print(
                f"    -> WARNING F&O: extracted brokerage = {brk:.2f}, "
                f"charges summary brokerage = {fno['brokerage']:.2f}."
            )

        _check_trade_value_reconcile(
            "F&O",
            trades_df,
            fno["obligation"],
        )

    charges_df = _charges_df(
        trade_date,
        fno,
        has_trades=not trades_df.empty,
    )

    return trades_df, charges_df

# ----------------------------------------------------------------------------
# Workbook model: load, merge (no blanket de-dup), save
# ----------------------------------------------------------------------------
def _empty(cols):
  return pd.DataFrame(columns=cols)


def _clean_sheet_df(df, cols, num_cols):
  df = df.reindex(columns=cols).copy()
  df["date"] = df["date"].map(_norm_date_value)
  df = df[df["date"].notna()].copy()  # drops totals row / blanks
  for c in cols:
    if c in num_cols:
      df[c] = pd.to_numeric(df[c], errors="coerce")
    elif c != "date":
      df[c] = df[c].astype(str).str.strip()
  return df.reset_index(drop=True)


def load_book(path):
  """Loads the four managed sheets from the workbook (empty if absent)."""
  book = {}
  for seg in SEGMENTS:
    for kind, cols, nums in (
        ("trades", TRADE_COLS, TRADE_NUM),
        ("charges", CHARGE_COLS, CHARGE_NUM),
    ):
      name = SEGMENT_CFG[seg][kind]
      df = _empty(cols)
      if path and os.path.exists(path):
        try:
          df = pd.read_excel(path, sheet_name=name, dtype={"date": str})
        except ValueError:
          pass  # sheet does not exist yet
      book[name] = _clean_sheet_df(df, cols, nums)
  return book


def _canon(df, cols, nums, decimals):
  out = df.reindex(columns=cols).copy()
  out["date"] = out["date"].astype(str).str.strip()
  for c in cols:
    if c in nums:
      out[c] = pd.to_numeric(out[c], errors="coerce").round(decimals)
    elif c != "date":
      out[c] = out[c].astype(str).str.strip()
  return out.sort_values(by=cols, kind="mergesort").reset_index(drop=True)


def merge_into_book(book, seg, date_key, new_trades, new_charges, strict):
  """Merges one date of one segment into the in-memory sheets.

  Normal mode : append rows only if the date is not already in that sheet.
                Identical fills on the same day are all kept (no de-dup).
  Strict mode : rows for the date are compared with the extracted rows.
                Identical -> untouched.  Different -> replaced.
  """
  report = {}
  for kind, new_df, cols, nums, dec in (
      ("trades", new_trades, TRADE_COLS, TRADE_NUM, 4),
      ("charges", new_charges, CHARGE_COLS, CHARGE_NUM, 2),
  ):
    name = SEGMENT_CFG[seg][kind]
    existing = book[name]
    on_date = existing[existing["date"] == date_key]
    new_df = new_df.reindex(columns=cols)

    if not strict:
      if len(on_date) > 0:
        action = f"skipped ({len(on_date)} row(s) already for this date; use --strict to verify)"
      elif new_df.empty:
        action = "nothing to add"
      else:
        book[name] = _concat(existing, new_df)
        action = f"added {len(new_df)} row(s)"
    else:
      same = len(on_date) == len(new_df) and _canon(
          on_date, cols, nums, dec
      ).equals(_canon(new_df, cols, nums, dec))
      if same:
        action = "identical to Excel, left untouched"
      else:
        kept = existing[existing["date"] != date_key]
        book[name] = _concat(kept, new_df)
        action = f"MISMATCH -> replaced {len(on_date)} old row(s) with {len(new_df)} new row(s)"
    report[name] = action
  return report


def _cell_value(v, col):
  if v is None or (isinstance(v, float) and pd.isna(v)):
    return None
  if col == "date":
    return str(v)
  if col == "qty":
    f = float(v)
    return int(f) if f.is_integer() else f
  if col in TRADE_NUM or col in CHARGE_NUM:
    return float(v)
  return str(v)


def _write_df(ws, df, cols):
  ws.append(cols)
  if not df.empty:
    for rec in df[cols].itertuples(index=False):
      ws.append([_cell_value(v, c) for v, c in zip(rec, cols)])
  for i, c in enumerate(cols, start=1):
    ws.column_dimensions[get_column_letter(i)].width = max(len(c) + 2, 13)


def _add_table(ws, display_name, style, totals=False):
  n_data = ws.max_row - 1
  if n_data < 1:
    return  # header only: Excel tables need at least one data row
  ncols = ws.max_column
  last_col = get_column_letter(ncols)
  ref = f"A1:{last_col}{ws.max_row}"
  if totals:
    tr = ws.max_row + 1
    ws.cell(row=tr, column=1, value="Total")
    for c in range(2, ncols + 1):
      L = get_column_letter(c)
      ws.cell(row=tr, column=c, value=f"=SUBTOTAL(109,{L}2:{L}{tr - 1})")
    ref = f"A1:{last_col}{tr}"
  tab = Table(displayName=display_name, ref=ref)
  tab.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
  if totals:
    tab.totalsRowCount = 1
    tcols = []
    for i in range(ncols):
      tc = TableColumn(id=i + 1, name=str(ws.cell(row=1, column=i + 1).value))
      if i == 0:
        tc.totalsRowLabel = "Total"
      else:
        tc.totalsRowFunction = "sum"
      tcols.append(tc)
    tab.tableColumns = tcols
  ws.add_table(tab)


def _fresh_sheet(wb, name):
  """Re-creates a sheet at the same position; other sheets are not touched."""
  if name in wb.sheetnames:
    idx = wb.sheetnames.index(name)
    del wb[name]
    return wb.create_sheet(name, idx)
  return wb.create_sheet(name)



def save_book(book, path):
    """Save the DataFrame-based workbook while preserving unrelated sheets."""

    if not path:
        raise ValueError("Excel output path is missing.")

    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)

    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
    else:
        wb = openpyxl.Workbook()
        wb.active.title = "_temporary"

    # ---------------------------------------------------------
    # Rebuild the four managed sheets
    # ---------------------------------------------------------
    for segment in SEGMENTS:
        settings = SEGMENT_CFG[segment]

        trades_name = settings["trades"]
        charges_name = settings["charges"]

        trades_ws = _fresh_sheet(wb, trades_name)
        charges_ws = _fresh_sheet(wb, charges_name)

        trades_df = book.get(trades_name, _empty(TRADE_COLS))
        charges_df = book.get(charges_name, _empty(CHARGE_COLS))

        _write_df(trades_ws, trades_df, TRADE_COLS)
        _write_df(charges_ws, charges_df, CHARGE_COLS)

        _add_table(
            trades_ws,
            settings["trades_table"],
            "TableStyleMedium2",
        )

        _add_table(
            charges_ws,
            settings["charges_table"],
            "TableStyleMedium2",
            totals=True,
        )

    # Remove the temporary default sheet if this is a new workbook.
    if "_temporary" in wb.sheetnames:
        del wb["_temporary"]

    # ---------------------------------------------------------
    # Rebuild Total_Charges with live SUMIF formulas
    # ---------------------------------------------------------
    total_ws = _fresh_sheet(wb, TOTAL_SHEET)

    total_headers = [
        "date",
        "Stock Charges",
        "FNO Charges",
        "Total Charges",
    ]

    total_ws.append(total_headers)

    dates = set()

    for sheet_name in (
        SEGMENT_CFG["stocks"]["charges"],
        SEGMENT_CFG["fno"]["charges"],
    ):
        df = book.get(sheet_name, _empty(CHARGE_COLS))

        if not df.empty:
            dates.update(
                str(d).strip()
                for d in df["date"].dropna()
            )

    stock_charges_sheet = SEGMENT_CFG["stocks"]["charges"]
    fno_charges_sheet = SEGMENT_CFG["fno"]["charges"]

    for row_number, trade_date in enumerate(sorted(dates), start=2):
        total_ws.append([
            trade_date,
            (
                f"=SUMIF('{stock_charges_sheet}'!$A:$A,"
                f"$A{row_number},"
                f"'{stock_charges_sheet}'!$E:$E)"
            ),
            (
                f"=SUMIF('{fno_charges_sheet}'!$A:$A,"
                f"$A{row_number},"
                f"'{fno_charges_sheet}'!$E:$E)"
            ),
            f"=SUM(B{row_number}:C{row_number})",
        ])

    for column_number, header in enumerate(total_headers, start=1):
        total_ws.column_dimensions[
            get_column_letter(column_number)
        ].width = max(len(header) + 2, 16)

    _add_table(
        total_ws,
        TOTAL_TABLE,
        "TableStyleMedium2",
        totals=True,
    )

    # ---------------------------------------------------------
    # Format Total rows only when they actually exist
    # ---------------------------------------------------------
    total_fill = PatternFill(
        fill_type="solid",
        fgColor="000000",
    )

    total_font = Font(
        color="FFFFFF",
        bold=True,
    )

    for ws in wb.worksheets:
        if (
            ws.max_row > 1
            and ws.cell(ws.max_row, 1).value == "Total"
        ):
            for cell in ws[ws.max_row]:
                cell.fill = total_fill
                cell.font = total_font

    # Tell Excel to recalculate formulas when the workbook opens.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"

    wb.save(path)

    print(f"Excel workbook saved: {path}")


def download_one_date(target_date):
    """Download one contract note using an independent IMAP connection."""
    mail = None
    try:
        if not IMAP_SERVER or not IMAP_SERVER.strip():
            raise ValueError("IMAP_SERVER is missing or empty.")

        imap_server = IMAP_SERVER.strip()

        print(f"Connecting to IMAP server: {IMAP_SERVER}")

        mail = imaplib.IMAP4_SSL(imap_server)
        mail.login(EMAIL_USER, EMAIL_PASS)
        mail.select("inbox")

        client_suffix = get_client_suffix(DOWNLOAD_DIR)
        filename = (
            f"{target_date.strftime('%d-%m-%Y')}"
            f"-contract-notes_{client_suffix}.pdf"
        )

        if os.path.exists(os.path.join(DOWNLOAD_DIR, filename)):
            return target_date, True

        status, messages = mail.search(
            None, f"X-GM-RAW filename:{filename}"
        )

        email_ids = messages[0].split() if status == "OK" and messages[0] else []

        for e_id in email_ids:
            res, msg_data = mail.fetch(e_id, "(RFC822)")
            if res != "OK":
                raise RuntimeError(f"IMAP fetch failed: {res}")

            for part in msg_data:
                if isinstance(part, tuple):
                    msg = email.message_from_bytes(part[1])
                    if extract_pdf_recursively(msg, filename, DOWNLOAD_DIR):
                        return target_date, True

        return target_date, False

    except Exception as e:
        return target_date, e

    finally:
        if mail is not None:
            try:
                mail.logout()
            except Exception:
                pass
# ----------------------------------------------------------------------------
# One date
# ----------------------------------------------------------------------------

def process_date(target_date, mail, cfg, segments, strict=False):
    target_date_str = target_date.strftime("%Y-%m-%d")
    client_suffix = get_client_suffix(DOWNLOAD_DIR)
    date_str_formatted = target_date.strftime("%d-%m-%Y")

    target_filename = (
        f"{date_str_formatted}-contract-notes_{client_suffix}.pdf"
    )

    subject_date_str = (
        f"{target_date.strftime('%B')} {target_date.day}, {target_date.year}"
    )

    target_subject_phrase = (
        f"Combined Equity Contract Note for {client_suffix} - {subject_date_str}"
    )

    print(
        f"==> Processing contract note for {target_date_str}"
        f" ({target_date.strftime('%A')}) | segments: {', '.join(segments)}"
        f" | Target file: {target_filename}"
    )

    if not os.path.exists(DOWNLOAD_DIR):
        os.makedirs(DOWNLOAD_DIR)

    # ---------------------------------------------------------
    # 1. Fetch PDF through IMAP if a mail connection is supplied
    # ---------------------------------------------------------
    if mail is not None:
        try:
            status, messages = mail.search(
                None,
                f"X-GM-RAW filename:{target_filename}"
            )

            if status != "OK":
                raise RuntimeError(
                    f"IMAP filename search failed with status: {status}"
                )

            email_ids = (
                messages[0].split()
                if messages and messages[0]
                else []
            )

            if not email_ids:
                print(
                    "    -> Filename search failed. "
                    "Trying fallback search by subject..."
                )

                search_query = (
                    f'X-GM-RAW "subject:\\"{target_subject_phrase}\\""'
                )

                status, messages = mail.search(None, search_query)

                if status != "OK":
                    raise RuntimeError(
                        f"IMAP subject search failed with status: {status}"
                    )

                email_ids = (
                    messages[0].split()
                    if messages and messages[0]
                    else []
                )

            for e_id in email_ids:
                res, msg_data = mail.fetch(e_id, "(RFC822)")

                if res != "OK":
                    raise RuntimeError(
                        f"IMAP fetch failed for message {e_id}: {res}"
                    )

                for response_part in msg_data:
                    if isinstance(response_part, tuple):
                        msg = email.message_from_bytes(response_part[1])

                        extract_pdf_recursively(
                            msg,
                            target_filename,
                            DOWNLOAD_DIR,
                        )

        except Exception as e:
            print(
                f"    -> Execution error during IMAP search/fetch "
                f"for {target_date_str}: {e}"
            )

            for seg in segments:
                update_status(seg, target_date, "Error", cfg)

            raise

    file_path = os.path.join(DOWNLOAD_DIR, target_filename)

    unlocked_path = os.path.join(
        DOWNLOAD_DIR,
        target_filename.replace(".pdf", "_unlocked.pdf")
    )

    if not os.path.exists(file_path):
        print(
            f"    -> No contract note found locally or via email "
            f"for {target_date_str}."
        )

        for seg in segments:
            update_status(seg, target_date, "Not Found", cfg)

        return False

    # ---------------------------------------------------------
    # 2. Unlock PDF and extract Camelot tables
    # ---------------------------------------------------------
    try:
        reader = PdfReader(file_path)

        if reader.is_encrypted:
            decrypt_result = reader.decrypt(PDF_PASSWORD)

            if not decrypt_result:
                raise ValueError(
                    "Unable to decrypt contract-note PDF. "
                    "Check PDF_PASSWORD."
                )

        writer = PdfWriter()

        for page in reader.pages:
            writer.add_page(page)

        with open(unlocked_path, "wb") as f:
            writer.write(f)

        tables = camelot.read_pdf(
            unlocked_path,
            pages="all",
            flavor="lattice",
        )

        if cfg.debug_tables:
            dump_tables(tables)

        # Charges summary is shared by stocks and F&O.
        summary, row_checks = parse_charges_summary(tables)

        for desc, cash_value, fno_value, net_value in row_checks:
            if abs((cash_value + fno_value) - net_value) > TOL_CHARGES:
                print(
                    f"    -> WARNING summary row '{desc[:40]}': "
                    f"cash {cash_value} + F&O {fno_value} "
                    f"!= NET TOTAL {net_value}"
                )

    except Exception as e:
        print(
            f"    -> Execution error reading PDF "
            f"for {target_date_str}: {e}"
        )

        for seg in segments:
            update_status(seg, target_date, "Error", cfg)

        raise

    trade_date = target_date.strftime("%Y%m%d")

    ok_segments = []
    errors = []

    # ---------------------------------------------------------
    # 3. Build, validate and merge each segment independently
    # ---------------------------------------------------------
    for seg in segments:
        try:
            if seg == "stocks":
                trades_df, charges_df = build_stock_data(
                    tables,
                    summary,
                    trade_date,
                )

            elif seg == "fno":
                trades_df, charges_df = build_fno_data(
                    tables,
                    summary,
                    trade_date,
                )

            else:
                raise ValueError(
                    f"Unknown segment requested: {seg}"
                )

            # Empty trades are valid when that segment has no activity.
            if trades_df.empty:
                print(
                    f"    [{seg}] No trades extracted. "
                    "The segment summary has been checked for activity."
                )

            report = merge_into_book(
                cfg.book,
                seg,
                trade_date,
                trades_df,
                charges_df,
                strict,
            )

            print(
                f"    [{seg}] extracted {len(trades_df)} trade row(s), "
                f"{len(charges_df)} charge row(s); checks passed."
            )

            for sheet, action in report.items():
                print(f"        {sheet}: {action}")

            if cfg.dry_run:
                if not trades_df.empty:
                    print("        --- extracted trades ---")
                    print(
                        "        "
                        + trades_df.to_string(index=False).replace(
                            "\n",
                            "\n        "
                        )
                    )

                if not charges_df.empty:
                    print("        --- extracted charges ---")
                    print(
                        "        "
                        + charges_df.to_string(index=False).replace(
                            "\n",
                            "\n        "
                        )
                    )

            ok_segments.append(seg)

        except Exception as e:
            print(
                f"    -> [{seg}] FAILED for {target_date_str}: "
                f"{e} (nothing written for this segment)"
            )

            update_status(
                seg,
                target_date,
                "Error",
                cfg,
            )

            errors.append(f"{seg}: {e}")

    # ---------------------------------------------------------
    # 4. Save successful segments and update their statuses
    # ---------------------------------------------------------
    if ok_segments:
        try:
            save_book(
                cfg.book,
                cfg.work_path,
            )

            cfg.saved_any = True

        except Exception as e:
            print(
                f"    -> Excel save error for {target_date_str}: {e}"
            )

            for seg in ok_segments:
                update_status(
                    seg,
                    target_date,
                    "Error",
                    cfg,
                )

            raise

        for seg in ok_segments:
            update_status(
                seg,
                target_date,
                "Success",
                cfg,
            )

        print(
            f"Successfully processed {target_date_str} for: "
            f"{', '.join(ok_segments)}"
        )

    # ---------------------------------------------------------
    # 5. Report failures without undoing successful segments
    # ---------------------------------------------------------
    if errors:
        raise RuntimeError(
            f"{target_date_str}: " + " | ".join(errors)
        )

    return True


# ----------------------------------------------------------------------------
# Google Drive
# ----------------------------------------------------------------------------
def _get_drive_service():
  """Authenticates with Google Drive using a Service Account (env var or local file)."""
  creds_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON")

  if creds_json:
    creds_dict = json.loads(creds_json)
    creds = service_account.Credentials.from_service_account_info(
        creds_dict, scopes=SCOPES
    )
  else:
    creds_path = "service_account.json"
    if not os.path.exists(creds_path):
      raise FileNotFoundError(
          f"'{creds_path}' not found locally and GDRIVE_SERVICE_ACCOUNT_JSON is not set."
      )
    creds = service_account.Credentials.from_service_account_file(
        creds_path, scopes=SCOPES
    )

  return build("drive", "v3", credentials=creds)


def handle_google_drive_sync(local_excel_path="./trade_book.xlsx"):
  """Downloads the workbook by DRIVE_FILE_ID and returns an upload callback."""
  service = _get_drive_service()
  file_name = os.path.basename(local_excel_path)
  file_id = os.getenv("DRIVE_FILE_ID")

  if not file_id:
    raise ValueError("DRIVE_FILE_ID is missing in your .env file or environment variables.")

  try:
    request = service.files().get_media(fileId=file_id)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
      _, done = downloader.next_chunk()

    fh.seek(0)
    with open(local_excel_path, "wb") as f:
      f.write(fh.read())
    print(f"Successfully downloaded latest '{file_name}' from Google Drive using File ID.")
  except Exception as e:
    print(f"Drive download failed: {e}")
    raise

  def upload_back_to_drive():
    try:
      media = MediaFileUpload(
          local_excel_path,
          mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      )
      service.files().update(fileId=file_id, media_body=media).execute()
      print(f"Successfully updated '{file_name}' on Google Drive.")
    except Exception as e:
      print(f"Drive upload failed: {e}")
      raise

  return upload_back_to_drive


# ----------------------------------------------------------------------------
# CLI
# ----------------------------------------------------------------------------
FLAG_MAP = {
    "--strict": "strict",
    "--all": "all",
    "--stocks": "stocks",
    "--fno": "fno",
    "--dry-run": "dry_run",
    "--local": "local",
    "--offline": "offline",
    "--debug-tables": "debug_tables",
}



def parse_args(argv):
  opts = {v: False for v in FLAG_MAP.values()}
  opts["from_date"] = None
  dates = []

  i = 0
  while i < len(argv):
    arg = argv[i].strip()
    low = arg.lower()

    if low in ("-h", "--help"):
      print(USAGE)
      sys.exit(0)

    elif low == "--from":
      if i + 1 >= len(argv):
        raise SystemExit("Error: --from requires a date, e.g. --from 20260825")
      try:
        opts["from_date"] = _parse_single_date(argv[i + 1])
      except ValueError:
        raise SystemExit("Error: Invalid date for --from.")
      i += 2
      continue

    elif low in FLAG_MAP:
      opts[FLAG_MAP[low]] = True

    elif low.startswith("--"):
      print(f"Warning: Ignoring unrecognized option '{arg}'")

    else:
      try:
        dates.append(_parse_single_date(arg))
      except ValueError:
        print(f"Warning: Ignoring unrecognized argument '{arg}'")

    i += 1

  return opts, dates



def _dates_from_local_pdfs():
  if not DOWNLOAD_DIR or not os.path.exists(DOWNLOAD_DIR):
    return []
  out = set()
  for filename in os.listdir(DOWNLOAD_DIR):
    if filename.lower().endswith(".pdf") and "_unlocked" not in filename:
      m = re.search(r"(\d{2})-(\d{2})-(\d{4})-contract-notes", filename)
      if m:
        d, mo, y = m.groups()
        out.add(datetime(int(y), int(mo), int(d)).date())
  return sorted(out)




def plan_jobs(opts, explicit_dates, segments, target_end_date):
    """Create independent date schedules for stocks and F&O."""

    jobs = {}

    local_pdf_dates = _dates_from_local_pdfs()
    oldest_pdf = local_pdf_dates[0] if local_pdf_dates else None

    for segment in segments:
        first_status = get_first_status_date(segment)
        last_run = get_last_run_date(segment)
        error_dates = get_error_dates(segment)

        scheduled_dates = set()

        # -----------------------------------------------------
        # Explicit dates
        # -----------------------------------------------------
        if explicit_dates:
            scheduled_dates.update(
                d for d in explicit_dates
                if d <= target_end_date
            )

        # -----------------------------------------------------
        # --from YYYYMMDD
        # -----------------------------------------------------
        elif opts.get("from_date"):
            start_date = opts["from_date"]

            current_date = start_date

            while current_date <= target_end_date:
                scheduled_dates.add(current_date)
                current_date += timedelta(days=1)

        # -----------------------------------------------------
        # --all
        # -----------------------------------------------------
        elif opts.get("all"):
            start_date = oldest_pdf or first_status

            if start_date:
                current_date = start_date

                while current_date <= target_end_date:
                    scheduled_dates.add(current_date)
                    current_date += timedelta(days=1)

        # -----------------------------------------------------
        # --strict
        # -----------------------------------------------------
        elif opts.get("strict"):
            start_date = first_status or oldest_pdf

            if start_date:
                current_date = start_date

                while current_date <= target_end_date:
                    scheduled_dates.add(current_date)
                    current_date += timedelta(days=1)

        # -----------------------------------------------------
        # Normal daily catch-up
        # -----------------------------------------------------
        else:
            if last_run:
                start_date = last_run + timedelta(days=1)
            else:
                start_date = first_status or oldest_pdf

            if start_date:
                current_date = start_date

                while current_date <= target_end_date:
                    scheduled_dates.add(current_date)
                    current_date += timedelta(days=1)

            # Retry previous Error dates.
            for error_date in error_dates:
                if error_date <= target_end_date:
                    scheduled_dates.add(error_date)

        # -----------------------------------------------------
        # Add this segment to each scheduled date.
        # -----------------------------------------------------
        for d in scheduled_dates:
            jobs.setdefault(d, []).append(segment)

    return {
        d: jobs[d]
        for d in sorted(jobs)
    }

def connect_to_mail():
    """Connect and select the Gmail inbox."""

    if not EMAIL_USER:
        raise ValueError("EMAIL_USER is missing.")

    if not EMAIL_PASS:
        raise ValueError("EMAIL_PASS is missing.")

    if not IMAP_SERVER:
        raise ValueError("IMAP_SERVER is missing.")

    mail = imaplib.IMAP4_SSL(IMAP_SERVER.strip())

    try:
        mail.login(EMAIL_USER, EMAIL_PASS)

        status, _ = mail.select("inbox")

        if status != "OK":
            raise RuntimeError("Unable to select Gmail inbox.")

        print("Successfully connected to Gmail.")
        return mail

    except Exception:
        try:
            mail.logout()
        except Exception:
            pass
        raise
def main():
    today = datetime.now(
        ZoneInfo("Asia/Kolkata")
    ).date()

    target_end_date = today - timedelta(days=1)

    # parse_args returns exactly TWO values.
    opts, explicit_dates = parse_args(sys.argv[1:])

    # ---------------------------------------------------------
    # Determine selected segments.
    # ---------------------------------------------------------
    if opts["stocks"] and not opts["fno"]:
        segments = ["stocks"]

    elif opts["fno"] and not opts["stocks"]:
        segments = ["fno"]

    else:
        segments = ["stocks", "fno"]

    strict = opts["strict"]

    print(f"Selected segments: {', '.join(segments)}")
    print(f"Processing through: {target_end_date}")

    mail = None
    cfg = None
    drive_upload = None
    downloaded_from_drive = False

    os.makedirs(DOWNLOAD_DIR, exist_ok=True)

    try:
        # -----------------------------------------------------
        # 1. Google Drive
        # -----------------------------------------------------
        if not opts["local"]:
            drive_upload = handle_google_drive_sync(EXCEL_PATH)
            downloaded_from_drive = True

        # -----------------------------------------------------
        # 2. Determine workbook path
        # -----------------------------------------------------
        if opts["dry_run"]:
            base, extension = os.path.splitext(EXCEL_PATH)

            work_path = (
                f"{base}_dryrun{extension or '.xlsx'}"
            )

            if os.path.exists(EXCEL_PATH):
                shutil.copy2(EXCEL_PATH, work_path)

        else:
            work_path = EXCEL_PATH

        # -----------------------------------------------------
        # 3. Initialize Config and load DataFrame workbook
        # -----------------------------------------------------
        cfg = Config(
            dry_run=opts["dry_run"],
            offline=opts["offline"],
            local=opts["local"],
            debug_tables=opts["debug_tables"],
            work_path=work_path,
        )

        cfg.book = load_book(work_path)

        # -----------------------------------------------------
        # 4. Connect to Gmail
        # -----------------------------------------------------
        if not opts["offline"]:
            mail = connect_to_mail()

        # -----------------------------------------------------
        # 5. Download historical PDFs on --all or first run
        # -----------------------------------------------------
        first_run = any(
            get_first_status_date(segment) is None
            for segment in segments
        )

        should_download_history = (
            opts["all"]
            or (
                first_run
                and not opts["from_date"]
                and not explicit_dates
            )
        )

        if not opts["offline"] and should_download_history:
            print("Downloading historical contract notes...")

            download_all_contract_notes(
                mail,
                end_date=target_end_date,
            )

        # -----------------------------------------------------
        # 6. Plan dates independently for each segment
        # -----------------------------------------------------
        jobs = plan_jobs(
            opts,
            explicit_dates,
            segments,
            target_end_date,
        )

        print(f"Dates scheduled: {len(jobs)}")

        for d, date_segments in jobs.items():
            print(
                f"    {d}: {', '.join(date_segments)}"
            )

        if not jobs:
            print("No dates to process.")
            return

        # -----------------------------------------------------
        # 7. Download PDFs concurrently
        # -----------------------------------------------------
        download_errors = set()

        if not opts["offline"]:
            job_dates = list(jobs.keys())

            with ThreadPoolExecutor(max_workers=5) as executor:
                download_results = list(
                    executor.map(
                        download_one_date,
                        job_dates,
                    )
                )

            for d, result in download_results:

                if isinstance(result, Exception):
                    print(
                        f"!! Download failed for {d}: {result}"
                    )

                    download_errors.add(d)

                    for segment in jobs[d]:
                        update_status(
                            segment,
                            d,
                            "Error",
                            cfg,
                        )

        # -----------------------------------------------------
        # 8. Process dates and only their required segments
        # -----------------------------------------------------
        failures = []

        for d, date_segments in jobs.items():

            if d in download_errors:
                failures.append(d)
                continue

            try:
                process_date(
                    d,
                    None,
                    cfg,
                    date_segments,
                    strict=strict,
                )

            except Exception as exc:
                print(
                    f"!! Processing failed for {d}: {exc}"
                )

                failures.append(d)

        # -----------------------------------------------------
        # 9. Upload workbook if something was saved
        # -----------------------------------------------------
        if (
            cfg.saved_any
            and not opts["dry_run"]
            and drive_upload is not None
        ):
            drive_upload()

        # -----------------------------------------------------
        # 10. Final report
        # -----------------------------------------------------
        if failures:
            print(
                f"Completed with {len(failures)} failed date(s): "
                f"{failures}"
            )
        else:
            print("Processing completed successfully.")

        if opts["dry_run"]:
            print(f"Dry-run workbook: {work_path}")

    finally:
        # -----------------------------------------------------
        # Close Gmail
        # -----------------------------------------------------
        if mail is not None:
            try:
                mail.logout()
            except Exception:
                pass

        # -----------------------------------------------------
        # Clean up PDFs only in normal online execution
        # -----------------------------------------------------
        if not opts["dry_run"] and not opts["offline"]:
            cleanup_downloads()

        # -----------------------------------------------------
        # Remove the temporary Drive-downloaded Excel file.
        # Keep local files and dry-run output.
        # -----------------------------------------------------
        if (
            downloaded_from_drive
            and os.path.exists(EXCEL_PATH)
        ):
            try:
                os.remove(EXCEL_PATH)
                print("Removed temporary local Excel copy.")
            except Exception as exc:
                print(f"Could not remove temporary Excel file: {exc}")

                
if __name__ == "__main__":
  main()
