import os
import re
import time
import json
import logging
import threading
import csv
import requests
import urllib3

from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.cell.cell import MergedCell

# ============================================================
# BBMP ALL-WARDS COMPLETE AUTOMATED SCRAPER WITH CSV SUMMARY
# ============================================================

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

BASE_URL = "https://account.bbmpgov.in/PublicView/?l=1"
API_URL = "https://account.bbmpgov.in/PublicView/vss00CvStatusData.php"
OUTPUT_FOLDER = r"D:\Python__\BBMP_DEVELOPMENT_INFO"

PAGE_SIZE = 100
DETAIL_WORKERS = 4
APPROVAL_WORKERS = 4
REQUEST_TIMEOUT = 60
PAGE_DELAY = 0.5
DETAIL_RETRY_DELAY = 2
APPROVAL_RETRY_DELAY = 2
MAX_DETAIL_ATTEMPTS = 4
MAX_APPROVAL_ATTEMPTS = 4

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/151.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": BASE_URL,
    "Origin": "https://account.bbmpgov.in",
}

thread_local = threading.local()

def get_session():
    if not hasattr(thread_local, "session"):
        session = requests.Session()
        session.headers.update(HEADERS)
        session.verify = False

        retry = Retry(
            total=6, connect=6, read=6, status=6,
            backoff_factor=2,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=frozenset(["GET", "POST"]),
            raise_on_status=False,
        )

        adapter = HTTPAdapter(max_retries=retry, pool_connections=20, pool_maxsize=20)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        thread_local.session = session

    return thread_local.session

os.makedirs(OUTPUT_FOLDER, exist_ok=True)
LOG_FILE = os.path.join(OUTPUT_FOLDER, "scrapper log.txt")

# Clear existing handlers to prevent duplicate logging streams
for handler in logging.root.handlers[:]:
    logging.root.removeHandler(handler)

# Configure logger to capture WARNING, ERROR, and CRITICAL state issues
logging.basicConfig(
    filename=LOG_FILE,
    level=logging.WARNING,
    format="%(asctime)s.%(msecs)03d | %(levelname)-8s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)

def fetch_all_wards_config():
    """Dynamically fetches all active wards from the BBMP combo endpoint."""
    params = {
        "pAction": "LoadCombo",
        "pTableName": "vssmasters.vss20toward",
        "_": str(int(time.time() * 1000))
    }
    try:
        response = get_session().get(API_URL, params=params, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
        data = response.json()
        
        wards_config = []
        items = data if isinstance(data, list) else data.get("rows", data.get("data", []))
        
        for item in items:
            if isinstance(item, dict):
                ward_id = str(item.get("rid", "")).strip()
                ward_name = str(item.get("rname", "")).strip()
                if ward_id and ward_name:
                    safe_ward_name = re.sub(r'[\\/*?:"<>|]', "", ward_name)
                    wards_config.append({
                        "WARD_ID": ward_id,
                        "WARD_NAME": ward_name,
                        "FILE_NAME": f"{safe_ward_name}.xlsx"
                    })
        return wards_config
    except Exception as exc:
        logging.error(f"[Component: WardConfigLoader] Failed to fetch dynamic ward list from server: {exc}")
        return []

def clean_html(text):
    if text is None:
        return ""
    text = str(text)
    text = text.replace("\\/", "/").replace("\\'", "'").replace('\\"', '"')
    text = (
        text.replace("&nbsp;", " ")
        .replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&#39;", "'")
    )
    text = re.sub(r"<br\s*/?>", " ", text, flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    return " ".join(text.split()).strip()

def sanitize_excel_value(val):
    if val is None:
        return ""
    s = str(val)
    if s.startswith("="):
        s = "'" + s
    s = ''.join(c for c in s if ord(c) == 9 or ord(c) == 10 or ord(c) == 13 or ord(c) >= 32)
    return s

def parse_date_object(date_text):
    if not date_text:
        return None
    text = clean_html(date_text).strip()
    formats = [
        "%d-%b-%Y", "%d-%B-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y",
        "%d-%b-%Y %H:%M:%S", "%d-%B-%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
        "%d/%m/%Y %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d-%b-%Y %H:%M", "%Y-%m-%d %H:%M"
    ]
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    return None

def convert_bbmp_date(date_text):
    if not date_text:
        return ""
    dt = parse_date_object(date_text)
    if dt:
        return dt.strftime("%d/%m/%Y")
    return clean_html(date_text)

def convert_approval_datetime(date_text):
    if not date_text:
        return ""
    dt = parse_date_object(date_text)
    if dt:
        return dt.strftime("%d/%m/%Y %H:%M:%S")
    return clean_html(date_text)

def financial_year_from_date(date_text):
    dt = parse_date_object(date_text)
    if not dt:
        return ""
    year = dt.year
    if dt.month >= 4:
        return f"{year}-{year + 1}"
    return f"{year - 1}-{year}"

def extract_start_end(jobcode):
    if not jobcode:
        return "", ""
    text = clean_html(jobcode)
    match = re.search(
        r"Start\s*:\s*([0-9]{1,2}-[A-Za-z]{3}-[0-9]{4}).*?End\s*:\s*([0-9]{1,2}-[A-Za-z]{3}-[0-9]{4})",
        text, flags=re.I,
    )
    if match:
        return convert_bbmp_date(match.group(1)), convert_bbmp_date(match.group(2))
    return "", ""

def extract_embedded_field(text, field_name):
    if not text:
        return ""
    clean_text = str(text).replace("<br/>", " | ").replace("<br>", " | ").replace("\n", " | ")
    clean_text = re.sub(r"<[^>]+>", "", clean_text)
    pattern = rf"{re.escape(field_name)}\s*[:\-]\s*([^|]+)"
    match = re.search(pattern, clean_text, re.I)
    if match:
        return match.group(1).strip().strip("|").strip()
    return ""

def get_row_value(row, *keys):
    if not isinstance(row, dict):
        return ""
    for key in keys:
        if key in row:
            value = row.get(key)
            if value is not None:
                value = str(value).strip()
                if value and value != "-1":
                    return value
    return ""

def parse_grid_record(row, ward_id):
    if not isinstance(row, dict):
        row = {}

    jobcode = get_row_value(row, "jobcode", "job_code", "workdetails")
    start_date, end_date = extract_start_end(jobcode)

    division = extract_embedded_field(jobcode, "Division")
    budget = extract_embedded_field(jobcode, "Budget")
    contractor = extract_embedded_field(jobcode, "Contractor")

    if not division:
        division = get_row_value(row, "division", "ddoname", "divisionname")
    if not budget:
        budget = get_row_value(row, "budget", "budgethead", "budgetname")
    if not contractor:
        contractor = get_row_value(row, "contractorname", "contractor")

    raw_fy = get_row_value(row, "financialyear", "finyear", "FinancialYear", "financial_year", "fy")
    if raw_fy and raw_fy != "-1":
        financial_year = clean_html(raw_fy)
    else:
        financial_year = financial_year_from_date(start_date)

    return {
        "Ward_Query_ID/RID": ward_id,
        "Financial_Year": financial_year,
        "Start_Date": start_date,
        "End_Date": end_date,
        "Main_Serial_No": get_row_value(row, "slno", "serialno", "srno", "serial"),
        "Work_Code_Name": clean_html(get_row_value(row, "wcname", "workcode", "work_code", "code")),
        "Work_Bill_ID": get_row_value(row, "wbid", "workbillid", "billid"),
        "Name_of_Work": clean_html(get_row_value(row, "nameofwork", "workname", "name_of_work", "title")),
        "Total_Amount": get_row_value(row, "amount", "totalamount", "totamount", "estimatedamount"),
        "Budget_Head": clean_html(budget),
        "Division": clean_html(division),
        "Contractor_Name": clean_html(contractor),
        "Mobile": get_row_value(row, "mobileno", "contractormobile1", "mobile", "contractor_mobile"),
        "Bill_Type": get_row_value(row, "billtype", "type", "bill_type"),
        "Gross_Amount": get_row_value(row, "gross", "grossamount", "gross_amount"),
        "Deductions": get_row_value(row, "deduction", "deductions"),
        "Net_Amount": get_row_value(row, "nett", "netamount", "net", "net_amount"),
        "Current_Level": get_row_value(row, "currentlevelname", "currentlevel", "approvallevel", "levelname"),
        "Detail_Row_ID": get_row_value(row, "detailrowid", "rid", "detail_row_id"),
        "Approval_Stage_Name": "",
        "Milestone_Date": "",
        "Approval_Remarks": "",
    }

def request_grid_page(page, page_size, ward_id):
    params = {
        "pAction": "LoadPaymentGridData",
        "pCriteria": "",
        "pDateFrom": "01-Jan-1900",
        "pDateTo": "01-Jan-1900",
        "pDateType": "pDF",
        "pOrderBy": "-1",
        "pFinancialYearID": "-1",
        "pBudgetHeadID": "-1",
        "pDDOIDs": "",
        "pWardIDs": "",
        "pDateFilterYN": "false",
        "pWardID": ward_id,
        "filterscount": "0",
        "groupscount": "0",
        "pagenum": str(page),
        "pagesize": str(page_size),
        "recordstartindex": str(page * page_size),
        "recordendindex": str((page + 1) * page_size),
        "_": str(int(time.time() * 1000)),
    }
    try:
        response = get_session().get(API_URL, params=params, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
        text = response.text.strip()
        if not text or text.startswith("Failed:"):
            return []
        try:
            data = response.json()
        except json.JSONDecodeError as jde:
            logging.error(f"[Component: GridParser] Ward ID {ward_id}, Page {page} returned non-JSON format: {jde}")
            return []
            
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            for key in ("rows", "data", "records"):
                if isinstance(data.get(key), list):
                    return data[key]
        return []
    except Exception as exc:
        logging.error(f"[Component: GridRequest] Network failure for Ward ID {ward_id} on Page {page}: {exc}")
        return []

def collect_all_records(ward_id):
    all_records = []
    seen_ids = set()
    page = 0
    while True:
        data = request_grid_page(page, PAGE_SIZE, ward_id)
        count = len(data)
        if count == 0:
            break

        new_records = 0
        for row in data:
            if not isinstance(row, dict):
                continue
            wbid = get_row_value(row, "wbid", "workbillid", "billid")
            identifier = wbid if wbid else json.dumps(row, sort_keys=True, ensure_ascii=False)
            
            if identifier not in seen_ids:
                seen_ids.add(identifier)
                all_records.append(row)
                new_records += 1

        if count < PAGE_SIZE or new_records == 0:
            break

        page += 1
        time.sleep(PAGE_DELAY)
    return all_records

def get_workbill_details(wbid, attempt=1):
    if not wbid:
        return {}
    params = {"pAction": "LoadWorksbillDetails", "pWorkBillID": str(wbid)}
    try:
        response = get_session().post(API_URL, params=params, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
        text = response.text.strip()
        if not text:
            return {}
        try:
            data = json.loads(text)
        except json.JSONDecodeError:
            return {}
            
        if isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
            return data[0]
        elif isinstance(data, dict):
            for k in ("rows", "data", "details", "record"):
                if isinstance(data.get(k), list) and len(data[k]) > 0 and isinstance(data[k][0], dict):
                    return data[k][0]
            return data
        return {}
    except Exception as exc:
        if attempt < MAX_DETAIL_ATTEMPTS:
            time.sleep(DETAIL_RETRY_DELAY * attempt)
            return get_workbill_details(wbid, attempt + 1)
        logging.warning(f"[Component: WorkbillDetail] Max attempts reached for WBID {wbid}. Error: {exc}")
        return {}

def merge_details(row, detail):
    if not detail or not isinstance(detail, dict):
        if not row.get("Detail_Row_ID"):
            row["Detail_Row_ID"] = row.get("Work_Bill_ID", "")
        return row

    def get_detail_val(*keys):
        for key in keys:
            for d_key, d_val in detail.items():
                if d_key.lower() == key.lower() and d_val is not None:
                    val = str(d_val).strip()
                    if val and val != "-1":
                        return val
        return ""

    if contractor := get_detail_val("contractorname", "contractor", "agencyname"):
        row["Contractor_Name"] = clean_html(contractor)
    if mobile := get_detail_val("contractormobile1", "mobileno", "mobile", "contractormobile", "phone"):
        row["Mobile"] = clean_html(mobile)
    if bill_type := get_detail_val("billtype", "type", "bill_typename"):
        row["Bill_Type"] = clean_html(bill_type)
    if gross := get_detail_val("gross", "grossamount", "gross_amount", "totalgross"):
        row["Gross_Amount"] = clean_html(gross)
    if deduction := get_detail_val("deduction", "deductions", "totaldeduction", "deductionamount"):
        row["Deductions"] = clean_html(deduction)
    if net := get_detail_val("nett", "netamount", "net", "net_amount", "netamt"):
        row["Net_Amount"] = clean_html(net)
    if current_level := get_detail_val("currentlevelname", "currentlevel", "approvallevel", "levelname", "statuslevel"):
        row["Current_Level"] = clean_html(current_level)
    
    detail_row_id = get_detail_val("detailrowid", "rid", "id", "workbilldetailid") or row.get("Work_Bill_ID", "")
    row["Detail_Row_ID"] = clean_html(detail_row_id)

    if budget := get_detail_val("budget", "budgethead", "budgetname"):
        if not row["Budget_Head"]:
            row["Budget_Head"] = clean_html(budget)
    if division := get_detail_val("division", "ddoname", "divisionname"):
        if not row["Division"]:
            row["Division"] = clean_html(division)
    return row

def process_detail_task(index, original_row):
    wbid = original_row.get("Work_Bill_ID", "")
    detail = get_workbill_details(wbid)
    return index, merge_details(original_row, detail)

def collect_details(rows):
    with ThreadPoolExecutor(max_workers=DETAIL_WORKERS) as executor:
        futures = [executor.submit(process_detail_task, i, row) for i, row in enumerate(rows)]
        for future in as_completed(futures):
            try:
                index, result = future.result()
                rows[index] = result
            except Exception as exc:
                logging.error(f"[Component: ThreadPoolDetails] Thread execution failure: {exc}")
    return rows

def request_approval_page(wbid, page, page_size):
    params = {
        "pAction": "LoadGridApprovalLevels",
        "pWorkBillID": str(wbid),
        "filterscount": "0", "groupscount": "0",
        "pagenum": str(page), "pagesize": str(page_size),
        "recordstartindex": str(page * page_size),
        "recordendindex": str((page + 1) * page_size),
        "_": str(int(time.time() * 1000)),
    }
    try:
        response = get_session().get(API_URL, params=params, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
        text = response.text.strip()
        if not text or text.startswith("Failed:"):
            return []
        try:
            data = response.json()
        except json.JSONDecodeError:
            return []
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            for key in ("rows", "data", "records"):
                if isinstance(data.get(key), list):
                    return data[key]
        return []
    except Exception as exc:
        logging.warning(f"[Component: ApprovalLevels] Request failure for WBID {wbid}: {exc}")
        return []

def get_approval_history(wbid, attempt=1):
    if not wbid:
        return []
    all_approvals, page = [], 0
    try:
        while True:
            data = request_approval_page(wbid, page, 100)
            if not data:
                break
            all_approvals.extend(data)
            if len(data) < 100:
                break
            page += 1
        return all_approvals
    except Exception as exc:
        if attempt < MAX_APPROVAL_ATTEMPTS:
            time.sleep(APPROVAL_RETRY_DELAY * attempt)
            return get_approval_history(wbid, attempt + 1)
        logging.warning(f"[Component: ApprovalHistory] Max attempts reached for WBID {wbid}. Error: {exc}")
        return []

def process_approval_task(original_row):
    wbid = original_row.get("Work_Bill_ID", "")
    approvals = get_approval_history(wbid)
    if not approvals:
        return [original_row]

    expanded_rows = []
    for approval in approvals:
        row_copy = original_row.copy()
        raw_date = get_row_value(approval, "date", "approvaldate", "milestonedate", "createddate", "datetime")
        dt = parse_date_object(raw_date)
        row_copy["Milestone_Date"] = dt.strftime("%d/%m/%Y %H:%M:%S") if dt else convert_approval_datetime(raw_date)
        row_copy["Approval_Stage_Name"] = clean_html(get_row_value(approval, "firstname") or get_row_value(approval, "name") or get_row_value(approval, "systemtype"))
        row_copy["Approval_Remarks"] = clean_html(get_row_value(approval, "remarks", "approvalremarks", "remark"))
        if step_id := get_row_value(approval, "id"):
            row_copy["Detail_Row_ID"] = step_id
        expanded_rows.append(row_copy)
    return expanded_rows

def collect_approval_history(rows):
    fully_expanded_rows = []
    with ThreadPoolExecutor(max_workers=APPROVAL_WORKERS) as executor:
        futures = [executor.submit(process_approval_task, row) for row in rows]
        for future in as_completed(futures):
            try:
                fully_expanded_rows.extend(future.result())
            except Exception as exc:
                logging.error(f"[Component: ThreadPoolApprovals] Thread execution failure: {exc}")
    return fully_expanded_rows

def serial_number(value):
    try:
        return int(str(value).strip())
    except Exception:
        return 999999999

def sort_records(rows):
    rows.sort(key=lambda row: (str(row.get("Ward_Query_ID/RID", "")), serial_number(row.get("Main_Serial_No", "")), str(row.get("Work_Bill_ID", ""))))
    return rows

FIELDNAMES = [
    "Ward_Query_ID/RID", "Financial_Year", "Start_Date", "End_Date",
    "Main_Serial_No", "Work_Code_Name", "Work_Bill_ID", "Name_of_Work",
    "Total_Amount", "Budget_Head", "Division", "Contractor_Name",
    "Mobile", "Bill_Type", "Gross_Amount", "Deductions", "Net_Amount",
    "Current_Level", "Detail_Row_ID", "Approval_Stage_Name",
    "Milestone_Date", "Approval_Remarks",
]

def write_ward_excel(rows, filename):
    path = os.path.join(OUTPUT_FOLDER, filename)

    if os.path.exists(path):
        try:
            os.remove(path)
        except PermissionError as pe:
            logging.error(f"[Component: FileIO] Permission denied when trying to overwrite open Excel file {filename}: {pe}")
            raise RuntimeError(f"Cannot overwrite existing Excel file because it is open:\n{path}\nClose Excel and rerun.")

    wb = Workbook()
    ws = wb.active
    ws.title = "Ward Data"
    ws.freeze_panes = "A2"

    ws.append(FIELDNAMES)
    ws.row_dimensions[1].height = 32

    for row in rows:
        sanitized_values = [sanitize_excel_value(row.get(field, "")) for field in FIELDNAMES]
        ws.append(sanitized_values)

    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    header_map = {cell.value: cell.column for cell in ws[1]}
    for col_name in ["Total_Amount", "Gross_Amount", "Deductions", "Net_Amount"]:
        if col := header_map.get(col_name):
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(row=r, column=col)
                try:
                    cell.value = float(cell.value)
                    cell.number_format = '#,##0.00'
                except Exception:
                    pass

    border = Border(
        left=Side(style="thin", color="000000"), right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"), bottom=Side(style="thin", color="000000")
    )

    merge_col_indices = [
        FIELDNAMES.index(col) + 1 for col in [
            "Ward_Query_ID/RID", "Financial_Year", "Start_Date", "End_Date",
            "Main_Serial_No", "Work_Code_Name", "Work_Bill_ID", "Name_of_Work",
            "Total_Amount", "Budget_Head", "Division", "Contractor_Name",
            "Mobile", "Bill_Type", "Gross_Amount", "Deductions", "Net_Amount",
            "Current_Level"
        ]
    ]

    start_row = 2
    max_row = ws.max_row
    while start_row <= max_row:
        end_row = start_row
        while end_row + 1 <= max_row:
            current_wbid = ws.cell(row=start_row, column=FIELDNAMES.index("Work_Bill_ID") + 1).value
            next_wbid = ws.cell(row=end_row + 1, column=FIELDNAMES.index("Work_Bill_ID") + 1).value
            if current_wbid and current_wbid == next_wbid:
                end_row += 1
            else:
                break

        if end_row > start_row:
            for col_idx in merge_col_indices:
                try:
                    ws.merge_cells(start_row=start_row, start_column=col_idx, end_row=end_row, end_column=col_idx)
                except Exception:
                    pass
        start_row = end_row + 1

    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell, MergedCell):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

    width_overrides = {
        "A": 18, "B": 18, "C": 16, "D": 16, "E": 14, "F": 18,
        "G": 16, "H": 70, "I": 18, "J": 60, "K": 45, "L": 35,
        "M": 16, "N": 18, "O": 18, "P": 18, "Q": 18, "R": 22,
        "S": 18, "T": 25, "U": 24, "V": 70,
    }

    for col, width in width_overrides.items():
        ws.column_dimensions[col].width = width

    wb.save(path)
    return path

def write_summary_report(summary_data):
    """Generates the concise summary report as a CSV file with Serial Number, Ward Name, and Status."""
    summary_path = os.path.join(OUTPUT_FOLDER, "Scrapping_Summary.csv")
    
    try:
        with open(summary_path, mode="w", newline="", encoding="utf-8-sig") as csv_file:
            writer = csv.writer(csv_file)
            # Write header row
            writer.writerow(["Serial Number", "Ward Name", "Status"])
            
            # Write data rows with auto-incremented serial numbers
            for idx, item in enumerate(summary_data, start=1):
                writer.writerow([idx, item["ward_name"], item["status"]])
                
        print(f"\nSummary CSV Report generated successfully:\n{summary_path}")
    except Exception as exc:
        logging.error(f"[Component: FileIO] Failed to write summary CSV file: {exc}")

def main():
    start_time = time.time()
    summary_data = []
    
    try:
        response = get_session().get(BASE_URL, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()

        wards_config = fetch_all_wards_config()
        if not wards_config:
            err_msg = "CRITICAL: Could not retrieve the ward list from the BBMP server."
            print(err_msg)
            logging.critical(err_msg)
            return

        print(f"Successfully loaded {len(wards_config)} active wards from BBMP database.")

        for ward in wards_config:
            ward_id = ward["WARD_ID"]
            ward_name = ward["WARD_NAME"]
            file_name = ward["FILE_NAME"]

            print(f"\n{'='*50}\nProcessing Ward: {ward_name} (ID: {ward_id})\n{'='*50}")

            try:
                raw_rows = collect_all_records(ward_id)
                if not raw_rows:
                    warning_reason = "Failure: No records found on server"
                    print(f"No records found for {ward_name}.")
                    summary_data.append({
                        "ward_name": ward_name,
                        "status": warning_reason
                    })
                    continue

                rows = [parse_grid_record(raw, ward_id) for raw in raw_rows]
                rows = sort_records(rows)

                print(f"Fetching details for {len(rows)} records...")
                rows = collect_details(rows)
                rows = sort_records(rows)

                print(f"Fetching approval histories...")
                rows = collect_approval_history(rows)
                rows = sort_records(rows)

                if rows:
                    write_ward_excel(rows, file_name)
                    print(f"Successfully processed and saved '{file_name}' ({len(rows)} rows compiled).")
                    summary_data.append({
                        "ward_name": ward_name,
                        "status": "Success"
                    })
                else:
                    fail_reason = "Failure: Zero rows compiled after processing"
                    logging.warning(f"[Component: WardProcessor] Ward {ward_name} (ID: {ward_id}) resulted in zero rows.")
                    summary_data.append({
                        "ward_name": ward_name,
                        "status": fail_reason
                    })

            except Exception as ward_exc:
                fail_reason = f"Failure: {str(ward_exc)}"
                logging.error(f"[Component: WardProcessor] Exception encountered while processing ward {ward_name} (ID: {ward_id}): {ward_exc}")
                summary_data.append({
                    "ward_name": ward_name,
                    "status": fail_reason
                })

        # Generate Master Summary Report CSV File
        if summary_data:
            write_summary_report(summary_data)

        elapsed = time.time() - start_time
        print(f"\nAll Wards Processed! Summary CSV file and error logs saved in folder:\n{OUTPUT_FOLDER}\nTotal Time: {elapsed / 60:.2f} minutes")

    except Exception as exc:
        err_msg = f"CRITICAL ERROR in main script execution: {exc}"
        print(f"\n{err_msg}")
        logging.critical(err_msg)

if __name__ == "__main__":
    main()
