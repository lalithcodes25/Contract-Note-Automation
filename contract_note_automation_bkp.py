from datetime import datetime, timedelta
import email
from email.header import decode_header
import imaplib
import json
import os
import re
import sys
import camelot
import openpyxl
import io
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
import pandas as pd
from pypdf import PdfReader, PdfWriter
from dotenv import load_dotenv
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload
from zoneinfo import ZoneInfo
os.environ["OPENBLAS_NUM_THREADS"] = "1"
os.environ["OMP_NUM_THREADS"] = "1"

SCOPES = ["https://www.googleapis.com/auth/drive"]

# Load variables from .env file
load_dotenv()

EMAIL_USER = os.getenv("EMAIL_USER")
EMAIL_PASS = os.getenv("EMAIL_PASS")
IMAP_SERVER = os.getenv("IMAP_SERVER")
DOWNLOAD_DIR = os.getenv("DOWNLOAD_DIR")
PDF_PASSWORD = os.getenv("PDF_PASSWORD")
EXCEL_PATH = os.getenv("EXCEL_PATH")
STATUS_FILE = "run_status.json"

def get_last_run_date():
  """Reads and returns the latest completed date ('Success' or 'Not Found') from JSON."""
  if not os.path.exists(STATUS_FILE):
    return None
  try:
    with open(STATUS_FILE, "r") as f:
      data = json.load(f)
      if not data:
        return None
      dates = []
      for d, status in data.items():
        if status in ("Success", "Not Found"):
          clean_d = d.split()[0]
          dates.append(datetime.strptime(clean_d, "%Y-%m-%d").date())
      return max(dates) if dates else None
  except (ValueError, IOError, json.JSONDecodeError):
    return None

def get_error_dates():
  """Returns sorted list of dates marked as 'Error' in run_status.json."""
  if not os.path.exists(STATUS_FILE):
    return []
  try:
    with open(STATUS_FILE, "r") as f:
      data = json.load(f)
    if not data:
      return []
    err_dates = []
    for d, status in data.items():
      if status == "Error":
        clean_d = d.split()[0]
        err_dates.append(datetime.strptime(clean_d, "%Y-%m-%d").date())
    return sorted(set(err_dates))
  except (ValueError, IOError, json.JSONDecodeError):
    return []
  
def update_status(target_date, status="Success"):
  """Updates JSON status file with date, day of the week, and status."""
  data = {}
  if os.path.exists(STATUS_FILE):
    try:
      with open(STATUS_FILE, "r") as f:
        data = json.load(f)
    except (IOError, json.JSONDecodeError):
      data = {}

  date_str = (
      f"{target_date.strftime('%Y-%m-%d')} ({target_date.strftime('%A')})"
  )
  data[date_str] = status

  sorted_data = dict(
      sorted(
          data.items(),
          key=lambda x: datetime.strptime(x[0].split()[0], "%Y-%m-%d"),
      )
  )

  with open(STATUS_FILE, "w") as f:
    json.dump(sorted_data, f, indent=4)

def is_date_already_processed(target_date):
  """Checks run_status.json to see if target_date already succeeded."""
  if not os.path.exists(STATUS_FILE):
    return False
  try:
    with open(STATUS_FILE, "r") as f:
      data = json.load(f)
    date_str = f"{target_date.strftime('%Y-%m-%d')} ({target_date.strftime('%A')})"
    return data.get(date_str) == "Success"
  except (IOError, json.JSONDecodeError):
    return False
  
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

  print(
      f"Cleanup complete. Successfully removed {deleted_count} PDF file(s)."
  )


def process_date(target_date, mail, strict_overwrite=False):
  target_date_str = target_date.strftime("%Y-%m-%d")
  client_suffix = get_client_suffix(DOWNLOAD_DIR)
  date_str_formatted = target_date.strftime("%d-%m-%Y")
  target_filename = f"{date_str_formatted}-contract-notes_{client_suffix}.pdf"
  subject_date_str = (
      f"{target_date.strftime('%B')} {target_date.day}, {target_date.year}"
  )
  target_subject_phrase = (
      f"Combined Equity Contract Note for {client_suffix} - {subject_date_str}"
  )

  print(
      f"==> Processing contract note for {target_date_str}"
      f" ({target_date.strftime('%A')}) | Target file: {target_filename}"
  )

  if not os.path.exists(DOWNLOAD_DIR):
    os.makedirs(DOWNLOAD_DIR)

  # 1. Fetch via IMAP (Filename first, then Subject fallback)
  email_ids = []
  try:
    fallback_query = f"X-GM-RAW filename:{target_filename}"
    status, messages = mail.search(None, fallback_query)
    if status != "OK":
      raise RuntimeError(f"IMAP filename search failed with status: {status}")
    email_ids = messages[0].split() if messages and messages[0] else []

    if not email_ids:
      print("    -> Filename search failed. Trying fallback search by subject...")
      search_query = f'X-GM-RAW "subject:\\"{target_subject_phrase}\\""'
      status, messages = mail.search(None, search_query)
      if status != "OK":
        raise RuntimeError(f"IMAP subject search failed with status: {status}")
      email_ids = messages[0].split() if messages and messages[0] else []

    if email_ids:
      for e_id in email_ids:
        res, msg_data = mail.fetch(e_id, "(RFC822)")
        if res != "OK":
          raise RuntimeError(f"IMAP fetch failed for message {e_id}: {res}")
        for response_part in msg_data:
          if isinstance(response_part, tuple):
            msg = email.message_from_bytes(response_part[1])
            extract_pdf_recursively(msg, target_filename, DOWNLOAD_DIR)
  except Exception as e:
    print(f"    -> Execution error during IMAP search/fetch for {target_date_str}: {e}")
    update_status(target_date, "Error")
    raise

  file_path = os.path.join(DOWNLOAD_DIR, target_filename)
  unlocked_path = os.path.join(
      DOWNLOAD_DIR, target_filename.replace(".pdf", "_unlocked.pdf")
  )

  # Reached ONLY if IMAP search & fetch completed without error
  if not os.path.exists(file_path):
    print(
        f"    -> No contract note found locally or via email for"
        f" {target_date_str}."
    )
    update_status(target_date, "Not Found")
    return False

  try:
    # 2. Unlock PDF & Parse Tables
    reader = PdfReader(file_path)
    if reader.is_encrypted:
      reader.decrypt(PDF_PASSWORD)
    writer = PdfWriter()
    for page in reader.pages:
      writer.add_page(page)
    with open(unlocked_path, "wb") as f:
      writer.write(f)

    tables = camelot.read_pdf(unlocked_path, pages="all", flavor="lattice")
    trade_date = target_date.strftime("%Y%m%d")

    # Parse Stock_Trades
    trade_rows = []
    annexure_df = None
    for t in tables:
      df = t.df
      header_text = " ".join(str(val) for val in df.iloc[0].values)
      if "Security / Contract Description" in header_text or "Order No." in header_text:
        annexure_df = df
        break
    if annexure_df is None and len(tables) >= 6:
      annexure_df = tables[5].df

    if annexure_df is not None:
      header_row_idx = 0
      for r_idx in range(len(annexure_df)):
        row_str = " ".join(str(val) for val in annexure_df.iloc[r_idx].values)
        if "Security / Contract Description" in row_str and "Buy(B)" in row_str:
          header_row_idx = r_idx
          break

      for r_idx in range(header_row_idx + 1, len(annexure_df)):
        row = annexure_df.iloc[r_idx]
        sec_desc_raw = str(row.iloc[4]).strip()
        if (
            not sec_desc_raw
            or "ISIN" in sec_desc_raw.upper()
            or "TOTAL" in sec_desc_raw.upper()
            or "EQUITY" in sec_desc_raw.upper()
        ):
          continue
        stock_name = (
            sec_desc_raw.split("/")[0].replace("-A", "").replace("\n", " ").strip()
        )
        bs = str(row.iloc[5]).strip().upper()
        qty_raw = clean_val(row.iloc[7])
        brokerage_raw = clean_val(row.iloc[8])
        net_rate = clean_val(row.iloc[9])
        if qty_raw == 0:
          continue
        qty = int(qty_raw) if qty_raw.is_integer() else qty_raw
        trade_rows.append({
            "date": trade_date,
            "stock name": stock_name,
            "B/S": "B" if bs.startswith("B") else "S",
            "qty": -qty if bs.startswith("S") else qty,
            "price of share": net_rate,
            "brokerage per share": brokerage_raw,
            "total value": round(abs(qty) * net_rate, 2),
        })

    new_trades_df = pd.DataFrame(trade_rows)

    # Parse Stock_Charges
    brokerage_val, stt_val, other_charges_val = 0.0, 0.0, 0.0
    for t in tables:
      df_t = t.df
      for _, row in df_t.iterrows():
        row_str = " ".join(str(val) for val in row.values).lower()
        if "pay in" in row_str or "net amount" in row_str:
          continue
        if any(
            kw in row_str
            for kw in [
                "taxable value",
                "securities transaction tax",
                "exchange transaction",
                "clearing",
                "cgst",
                "sgst",
                "igst",
                "sebi",
                "stamp",
            ]
        ):
          net_col_idx = 1 if len(df_t.columns) > 1 else len(df_t.columns) - 1
          desc = str(row.iloc[0]).strip().lower()
          val = abs(clean_val(row.iloc[net_col_idx]))
          if "taxable value" in desc or "brokerage" in desc:
            brokerage_val += val
          elif "securities transaction tax" in desc:
            stt_val += val
          elif any(
              kw in desc
              for kw in [
                  "exchange transaction",
                  "clearing",
                  "cgst",
                  "sgst",
                  "igst",
                  "sebi",
                  "stamp",
              ]
          ):
            other_charges_val += val

    new_charges_df = pd.DataFrame([{
        "date": trade_date,
        "brokerage": round(brokerage_val, 2),
        "stt": round(stt_val, 2),
        "other charges (excep brokerage, stt)": round(other_charges_val, 2),
        "total charges": round(
            brokerage_val + stt_val + other_charges_val, 2
        ),
    }])

    # 3. Update Excel
    existing_trades_df, existing_charges_df = pd.DataFrame(), pd.DataFrame()
    if os.path.exists(EXCEL_PATH):
      try:
        existing_trades_df = pd.read_excel(EXCEL_PATH, sheet_name="Stock_Trades")
        existing_trades_df["date"] = existing_trades_df["date"].astype(str)
      except ValueError:
        pass
      try:
        existing_charges_df = pd.read_excel(EXCEL_PATH, sheet_name="Stock_Charges")
        existing_charges_df["date"] = existing_charges_df["date"].astype(str)
      except ValueError:
        pass

    if strict_overwrite:
      final_trades_df, final_charges_df, _ = apply_strict_date_update(
          existing_trades_df,
          existing_charges_df,
          new_trades_df,
          new_charges_df,
          trade_date,
      )
    else:
      final_trades_df = pd.concat(
          [existing_trades_df, new_trades_df], ignore_index=True
      )
      final_charges_df = pd.concat(
          [existing_charges_df, new_charges_df], ignore_index=True
      )

      if not final_trades_df.empty:
        final_trades_df = _normalize_trades_df(final_trades_df)
      if not final_charges_df.empty:
        final_charges_df = _normalize_charges_df(final_charges_df)

    # Skip exact matching rows already present in Excel
    if not final_trades_df.empty:
      final_trades_df["date"] = final_trades_df["date"].astype(str).str.strip()
      final_trades_df["stock name"] = final_trades_df["stock name"].astype(str).str.strip()
      final_trades_df["B/S"] = final_trades_df["B/S"].astype(str).str.strip()
      for col in ["qty", "price of share", "brokerage per share", "total value"]:
        if col in final_trades_df.columns:
          final_trades_df[col] = pd.to_numeric(final_trades_df[col], errors="coerce").round(4)

      before_trades = len(final_trades_df)
      final_trades_df = final_trades_df.drop_duplicates(keep="first").reset_index(drop=True)
      skipped_trades = before_trades - len(final_trades_df)
      if skipped_trades > 0:
        print(f"    -> Skipped {skipped_trades} duplicate trade row(s).")

    if not final_charges_df.empty:
      final_charges_df["date"] = final_charges_df["date"].astype(str).str.strip()
      for col in [
          "brokerage",
          "stt",
          "other charges (excep brokerage, stt)",
          "total charges",
      ]:
        if col in final_charges_df.columns:
          final_charges_df[col] = pd.to_numeric(final_charges_df[col], errors="coerce").round(2)

      before_charges = len(final_charges_df)
      final_charges_df = final_charges_df.drop_duplicates(keep="first").reset_index(drop=True)
      skipped_charges = before_charges - len(final_charges_df)
      if skipped_charges > 0:
        print(f"    -> Skipped {skipped_charges} duplicate charge row(s).")

    # Sort both sheets by 'date' ascending (A-Z) after all merges/dedup/strict updates
    if not final_trades_df.empty and "date" in final_trades_df.columns:
      final_trades_df = final_trades_df.sort_values(
          by="date", ascending=True, kind="mergesort"
      ).reset_index(drop=True)

    if not final_charges_df.empty and "date" in final_charges_df.columns:
      final_charges_df = final_charges_df.sort_values(
          by="date", ascending=True, kind="mergesort"
      ).reset_index(drop=True)

    with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
      final_trades_df.to_excel(writer, sheet_name="Stock_Trades", index=False)
      final_charges_df.to_excel(writer, sheet_name="Stock_Charges", index=False)

    # Format Excel Tables
    wb = openpyxl.load_workbook(EXCEL_PATH)
    if "Stock_Trades" in wb.sheetnames:
      ws = wb["Stock_Trades"]
      if ws.max_row > 1:
        ws.tables.clear()
        tab = Table(
            displayName="StockTradesTable",
            ref=f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}",
        )
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9", showRowStripes=True
        )
        ws.add_table(tab)

    if "Stock_Charges" in wb.sheetnames:
      ws = wb["Stock_Charges"]
      if ws.max_row > 1:
        ws.tables.clear()
        tab = Table(
            displayName="StockChargesTable",
            ref=f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}",
        )
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium3", showRowStripes=True
        )
        tab.showTotalsRow = True
        cols = []
        for i in range(len(ws[1])):
          tc = TableColumn(
              id=i + 1, name=str(ws.cell(row=1, column=i + 1).value)
          )
          tc.totalsRowLabel = "Total" if i == 0 else None
          tc.totalsRowFunction = None if i == 0 else "sum"
          cols.append(tc)
        tab.tableColumns = cols
        ws.add_table(tab)
    wb.save(EXCEL_PATH)

    update_status(target_date, "Success")
    print(f"Successfully processed and updated status for {target_date_str}")
    return True

  except Exception as e:
    print(f"    -> Execution error processing PDF/Excel for {target_date_str}: {e}")
    update_status(target_date, "Error")
    raise

def _normalize_trades_df(df):
  if df is None or df.empty:
    return pd.DataFrame(columns=[
        "date",
        "stock name",
        "B/S",
        "qty",
        "price of share",
        "brokerage per share",
        "total value",
    ])
  out = df.copy()
  for col in ["date", "stock name", "B/S"]:
    if col in out.columns:
      out[col] = out[col].astype(str).str.strip()
  for col in ["qty", "price of share", "brokerage per share", "total value"]:
    if col in out.columns:
      out[col] = pd.to_numeric(out[col], errors="coerce").round(4)
  return out.drop_duplicates().reset_index(drop=True)


def _normalize_charges_df(df):
  if df is None or df.empty:
    return pd.DataFrame(columns=[
        "date",
        "brokerage",
        "stt",
        "other charges (excep brokerage, stt)",
        "total charges",
    ])
  out = df.copy()
  if "date" in out.columns:
    out["date"] = out["date"].astype(str).str.strip()
  for col in [
      "brokerage",
      "stt",
      "other charges (excep brokerage, stt)",
      "total charges",
  ]:
    if col in out.columns:
      out[col] = pd.to_numeric(out[col], errors="coerce").round(2)
  return out.drop_duplicates().reset_index(drop=True)


def _rows_match_identically(existing_for_date, extracted_for_date, is_trades=True):
  norm_existing = (
      _normalize_trades_df(existing_for_date)
      if is_trades
      else _normalize_charges_df(existing_for_date)
  )
  norm_extracted = (
      _normalize_trades_df(extracted_for_date)
      if is_trades
      else _normalize_charges_df(extracted_for_date)
  )

  if len(norm_existing) != len(norm_extracted):
    return False
  if norm_existing.empty and norm_extracted.empty:
    return True

  sort_cols = list(norm_extracted.columns)
  left = norm_existing.sort_values(by=sort_cols).reset_index(drop=True)
  right = norm_extracted.sort_values(by=sort_cols).reset_index(drop=True)
  return left.equals(right)


def apply_strict_date_update(
    existing_trades_df,
    existing_charges_df,
    new_trades_df,
    new_charges_df,
    trade_date_str,
):
  """
    Compares existing rows for `trade_date_str` against newly extracted rows.
    - If both Stock_Trades and Stock_Charges match identically: skips changes for that date.
    - Otherwise: replaces all rows for `trade_date_str` in both sheets.
    Returns: (updated_trades_df, updated_charges_df, did_overwrite)
    """
  date_key = str(trade_date_str).strip()

  ex_trades = _normalize_trades_df(existing_trades_df)
  ex_charges = _normalize_charges_df(existing_charges_df)
  ext_trades = _normalize_trades_df(new_trades_df)
  ext_charges = _normalize_charges_df(new_charges_df)

  cur_date_trades = (
      ex_trades[ex_trades["date"] == date_key]
      if not ex_trades.empty
      else _normalize_trades_df(None)
  )
  cur_date_charges = (
      ex_charges[ex_charges["date"] == date_key]
      if not ex_charges.empty
      else _normalize_charges_df(None)
  )

  trades_same = _rows_match_identically(cur_date_trades, ext_trades, is_trades=True)
  charges_same = _rows_match_identically(cur_date_charges, ext_charges, is_trades=False)

  if trades_same and charges_same:
    print(f"    -> Strict check matched identically for {date_key}. Skipping.")
    return ex_trades, ex_charges, False

  # Mismatch found: remove all existing rows for this date and write newly extracted rows
  kept_trades = (
      ex_trades[ex_trades["date"] != date_key]
      if not ex_trades.empty
      else _normalize_trades_df(None)
  )
  kept_charges = (
      ex_charges[ex_charges["date"] != date_key]
      if not ex_charges.empty
      else _normalize_charges_df(None)
  )

  updated_trades = pd.concat([kept_trades, ext_trades], ignore_index=True)
  updated_charges = pd.concat([kept_charges, ext_charges], ignore_index=True)
  print(f"    -> Strict check mismatch for {date_key}. Overwrote rows for this date.")
  return updated_trades, updated_charges, True

def download_all_contract_notes(mail):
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
          if filename and "contract-notes" in filename.lower() and not filename.endswith("_unlocked.pdf"):
            filepath = os.path.join(DOWNLOAD_DIR, filename)
            if not os.path.exists(filepath):
              payload_data = part.get_payload(decode=True)
              if payload_data:
                with open(filepath, "wb") as f:
                  f.write(payload_data)
                print(f"Downloaded: {filename}")

def _get_drive_service():
  """Authenticates with Google Drive using a Service Account (via env var or local file)."""
  creds_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON")
  
  if creds_json:
    # Used in GitHub Actions (reads from the injected secret)
    creds_dict = json.loads(creds_json)
    creds = service_account.Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
  else:
    # Used when running locally on your laptop
    creds_path = "service_account.json"
    if not os.path.exists(creds_path):
      raise FileNotFoundError(
          f"'{creds_path}' not found locally and GDRIVE_SERVICE_ACCOUNT_JSON is not set."
      )
    creds = service_account.Credentials.from_service_account_file(creds_path, scopes=SCOPES)

  return build("drive", "v3", credentials=creds)

def handle_google_drive_sync(local_excel_path="./trade_book.xlsx"):
  """Handles Google Drive synchronization directly using a hardcoded DRIVE_FILE_ID."""
  service = _get_drive_service()
  file_name = os.path.basename(local_excel_path)
  file_id = os.getenv("DRIVE_FILE_ID")

  if not file_id:
    raise ValueError("DRIVE_FILE_ID is missing in your .env file or environment variables.")

  # --- STEP A: DOWNLOAD FROM DRIVE ---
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

  # --- STEP B: UPLOAD CALLBACK ---
  def upload_back_to_drive():
    try:
      media = MediaFileUpload(
          local_excel_path,
          mimetype=(
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          ),
      )
      service.files().update(fileId=file_id, media_body=media).execute()
      print(f"Successfully updated '{file_name}' on Google Drive.")
    except Exception as e:
      print(f"Drive upload failed: {e}")
      raise

  return upload_back_to_drive

def main():

  # 1. Pull latest trade book from Drive before processing emails
  upload_callback = handle_google_drive_sync(EXCEL_PATH)

  print("Starting contract note processing...")
  today = datetime.now(ZoneInfo("Asia/Kolkata")).date()
  target_end_date = today - timedelta(days=1)

  strict_check = False
  is_all_flag = False
  explicit_dates = []

  for raw_arg in sys.argv[1:]:
    arg = raw_arg.strip()
    low = arg.lower()
    if low in ("--strict"):
      strict_check = True
    elif low in ("--all"):
      is_all_flag = True
    else:
      try:
        explicit_dates.append(_parse_single_date(arg))
      except ValueError:
        print(f"Warning: Ignoring unrecognized argument '{arg}'")

  mail = imaplib.IMAP4_SSL(IMAP_SERVER)
  try:
    mail.login(EMAIL_USER, EMAIL_PASS)
    mail.select("inbox")
    if strict_check:
      print("==> Strict-check mode active (ignoring run_status.json skip checks).")
      if is_all_flag:
        download_all_contract_notes(mail)
        pdf_files = [
            f
            for f in os.listdir(DOWNLOAD_DIR)
            if f.lower().endswith(".pdf") and "_unlocked" not in f
        ]
        pdf_files.sort(
            key=lambda x: datetime.strptime(
                re.search(r"(\d{2})-(\d{2})-(\d{4})", x).group(0), "%d-%m-%Y"
            )
            if re.search(r"(\d{2})-(\d{2})-(\d{4})", x)
            else datetime.min
        )
        dates_to_run = []
        for filename in pdf_files:
          match = re.search(r"(\d{2})-(\d{2})-(\d{4})-contract-notes", filename)
          if match:
            d, m, y = match.groups()
            dates_to_run.append(datetime(int(y), int(m), int(d)).date())
      elif explicit_dates:
        dates_to_run = sorted(set(explicit_dates))
      else:
        # No extra date or -all provided -> default to target_end_date
        dates_to_run = [target_end_date]

      for d in dates_to_run:
        process_date(d, mail, strict_overwrite=True)

      upload_callback()
      return

    if is_all_flag:
      print("==> Full historical sync active (--all).")
      download_all_contract_notes(mail)

      # Get all downloaded contract note PDFs and sort them chronologically
      pdf_files = [
          f
          for f in os.listdir(DOWNLOAD_DIR)
          if f.lower().endswith(".pdf") and "_unlocked" not in f
      ]
      pdf_files.sort(
          key=lambda x: datetime.strptime(
              re.search(r"(\d{2})-(\d{2})-(\d{4})", x).group(0), "%d-%m-%Y"
          )
          if re.search(r"(\d{2})-(\d{2})-(\d{4})", x)
          else datetime.min
      )

      for filename in pdf_files:
        match = re.search(r"(\d{2})-(\d{2})-(\d{4})-contract-notes", filename)
        if match:
          d, m, y = match.groups()
          target_date = datetime(int(y), int(m), int(d)).date()

          if is_date_already_processed(target_date):
            print(
                f"==> Date {target_date} is already marked as 'Success' in"
                f" {STATUS_FILE}. Skipping."
            )
            continue

          process_date(target_date, mail)

      print("Full historical processing complete. Uploading to Google Drive...")
      upload_callback()  # <--- ADDED: Pushes all historical updates to Drive
      return

    if explicit_dates:
      for d in sorted(set(explicit_dates)):
        print(
            f"==> Manual override active. Processing single date:"
            f" {d} ({d.strftime('%A')})"
        )
        if is_date_already_processed(d):
          print(
              f"==> Date {d} is already marked as 'Success' in"
              f" {STATUS_FILE}. Skipping."
          )
          continue
        process_date(d, mail)
      upload_callback()
      return
    else:
      # Retry any historical/earlier dates still marked as 'Error' first
      for err_date in get_error_dates():
        if err_date <= target_end_date:
          print(
              f"Retrying previously failed date marked 'Error': {err_date}"
              f" ({err_date.strftime('%A')})"
          )
          process_date(err_date, mail)

      last_run = get_last_run_date()
      if last_run is None:
        print(
            "No previous run record found. Initializing for yesterday:"
            f" {target_end_date}"
        )
        process_date(target_end_date, mail)
      elif last_run >= target_end_date:
        print(f"Fetch already up to date. Last run was on {last_run}.")
      else:
        current_date = last_run + timedelta(days=1)
        print(f"Catching up from {current_date} to {target_end_date}...")
        while current_date <= target_end_date:
          process_date(current_date, mail)
          current_date += timedelta(days=1)

    print("Processing complete.")

    # 3. Push the updated trade book back up to Google Drive
    upload_callback()

  finally:
    try:
      mail.logout()
    except Exception:
      pass
    cleanup_downloads()
    # REMOVE LOCAL FILE SO IT ONLY LIVES IN GDRIVER
    if os.path.exists(EXCEL_PATH):
        os.remove(EXCEL_PATH)
    
if __name__ == "__main__":
  main()