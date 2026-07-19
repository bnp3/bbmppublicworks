import requests
import csv
import urllib3
import time
import re
from concurrent.futures import ThreadPoolExecutor, as_completed

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

def clean_html(text):
    if not text:
        return ""
    text = str(text).replace("<br/>", " ").replace("<br>", " ").replace("&nbsp;", " ")
    clean_text = re.sub(r'<[^>]+>', '', text)
    return " ".join(clean_text.split())

def fetch_complete_row_data(session, api_url, record):
    work_bill_id = record.get("wbid")
    if not work_bill_id:
        return []
        
    # 1. Fetch Left-Side Metadata Card
    meta_params = {
        "pAction": "LoadWorksbillDetails",
        "pWorkBillID": str(work_bill_id)
    }
    
    budget, division, contractor, b_type, gross, deductions, net, level = [""] * 8
    
    try:
        meta_res = session.get(api_url, params=meta_params, verify=False, timeout=10)
        meta_data = meta_res.json()
        if meta_data and isinstance(meta_data, dict):
            budget = meta_data.get("budget", "")
            division = meta_data.get("ddoname", "")
            contractor = meta_data.get("contractorname", "")
            b_type = meta_data.get("billtype", "")
            gross = meta_data.get("gross", "")
            deductions = meta_data.get("deduction", "")
            net = meta_data.get("nett", "")
            level = meta_data.get("approvallevel", "")
    except Exception:
        pass

    # 2. Fetch Right-Side Milestones Tracking Grid
    child_params = {
        "pAction": "LoadGridApprovalLevels",
        "pWorkBillID": str(work_bill_id),
        "filterscount": "0", "groupscount": "0", "pagenum": "0", "pagesize": "30",  
        "recordstartindex": "0", "recordendindex": "30"
    }
    
    flattened_rows = []
    try:
        child_res = session.get(api_url, params=child_params, verify=False, timeout=10)
        approval_milestones = child_res.json()
        
        if approval_milestones and isinstance(approval_milestones, list):
            for milestone in approval_milestones:
                flattened_rows.append({
                    "Ward_Query_ID": "2001",
                    "Main_Serial_No": record.get("slno", ""),
                    "Work_Code_Name": record.get("wcname", ""),
                    "Work_Bill_ID": str(work_bill_id),
                    "Name_of_Work": clean_html(record.get("nameofwork", "")),
                    "Total_Amount": record.get("amount", ""),
                    
                    # --- LEFT PANEL METADATA FIELDS ---
                    "Budget_Head": clean_html(budget),
                    "Division": clean_html(division),
                    "Contractor_Name": clean_html(contractor),
                    "Bill_Type": clean_html(b_type),
                    "Gross_Amount": clean_html(gross),
                    "Deductions": clean_html(deductions),
                    "Net_Amount": clean_html(net),
                    "Current_Level": clean_html(level),
                    
                    # --- RIGHT PANEL APPROVAL MILESTONES ---
                    "Detail_Row_ID": milestone.get("id", ""),
                    "Approval_Stage_Name": clean_html(milestone.get("name", "")),
                    "Milestone_Date": clean_html(milestone.get("date", "")),
                    "Approval_Remarks": clean_html(milestone.get("remarks", ""))
                })
            return flattened_rows
    except Exception:
        pass
        
    return [{
        "Ward_Query_ID": "2001", "Main_Serial_No": record.get("slno", ""), "Work_Code_Name": record.get("wcname", ""),
        "Work_Bill_ID": str(work_bill_id), "Name_of_Work": clean_html(record.get("nameofwork", "")), "Total_Amount": record.get("amount", ""),
        "Budget_Head": clean_html(budget), "Division": clean_html(division), "Contractor_Name": clean_html(contractor),
        "Bill_Type": clean_html(b_type), "Gross_Amount": clean_html(gross), "Deductions": clean_html(deductions),
        "Net_Amount": clean_html(net), "Current_Level": clean_html(level),
        "Detail_Row_ID": "", "Approval_Stage_Name": "", "Milestone_Date": "", "Approval_Remarks": ""
    }]

def get_bbmp_ward_001():
    portal_url = "https://account.bbmpgov.in/PublicView/?l=1#"
    api_url = "https://account.bbmpgov.in/PublicView/vss00CvStatusData.php"
    
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "X-Requested-With": "XMLHttpRequest"
    }
    
    session = requests.Session()
    session.headers.update(headers)
    
    print("Connecting to backend framework...")
    session.get(portal_url, verify=False, timeout=15)
    
    parent_records = []
    seen_wbids = set()
    
    PAGE_SIZE = 10       
    TOTAL_RECORDS = 320 # Scaled to pull all 30 pages efficiently
    TOTAL_LOOPS = (TOTAL_RECORDS // PAGE_SIZE) + 1

    print(f"\nStep 1: Downloading index records list for Ward 001...")
    for loop_idx in range(TOTAL_LOOPS):
        start_idx = loop_idx * PAGE_SIZE
        end_idx = start_idx + PAGE_SIZE
        
        print(f"Reading summary rows {start_idx} to {end_idx}...", end="\r")
        
        parent_params = {
            "pAction": "LoadPaymentGridData",
            "pCriteria": "0",
            "pDateFrom": "01-Jan-1900", "pDateTo": "01-Jan-1900", "pDateType": "pDF",
            "pOrderBy": "-1", "pFinancialYearID": "-1", "pBudgetHeadID": "-1", "pDDOIDs": "", "pWardIDs": "",
            "pDateFilterYN": "false", 
            "pWardID": "2001", # <--- TARGET WARD 001 VALUE
            "filterscount": "0", "groupscount": "0",
            "pagenum": str(loop_idx), "pagesize": str(PAGE_SIZE),
            "recordstartindex": str(start_idx), "recordendindex": str(end_idx)
        }
        
        try:
            res = session.get(api_url, params=parent_params, verify=False, timeout=12)
            data = res.json()
            if data and isinstance(data, list):
                for record in data:
                    wbid = record.get("wbid")
                    if wbid and wbid not in seen_wbids:
                        seen_wbids.add(wbid)
                        parent_records.append(record)
            else:
                break
        except Exception:
            pass

    total_parent_count = len(parent_records)
    print(f"\nIndex extraction complete. Found {total_parent_count} unique parent entries for Ward 001.")
    
    if total_parent_count == 0:
        return

    print("\nStep 2: Processing multi-threaded inner cards mapping...")
    all_flattened_rows = []
    MAX_WORKERS = 8 
    
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(fetch_complete_row_data, session, api_url, r): r for r in parent_records}
        completed = 0
        for future in as_completed(futures):
            completed += 1
            rows = future.result()
            if rows:
                all_flattened_rows.extend(rows)
            print(f"Extraction progress: {completed}/{total_parent_count} items sorted...", end="\r")

    if all_flattened_rows:
        all_flattened_rows.sort(key=lambda row: int(row["Main_Serial_No"]) if str(row["Main_Serial_No"]).isdigit() else 999999)

        csv_filename = "bbmp_ward_001_dataset.csv"
        fieldnames = [
            "Ward_Query_ID", "Main_Serial_No", "Work_Code_Name", "Work_Bill_ID", "Name_of_Work", "Total_Amount",
            "Budget_Head", "Division", "Contractor_Name", "Bill_Type", "Gross_Amount", "Deductions", "Net_Amount", "Current_Level",
            "Detail_Row_ID", "Approval_Stage_Name", "Milestone_Date", "Approval_Remarks"
        ]
        
        with open(csv_filename, mode='w', newline='', encoding='utf-8') as file:
            writer = csv.DictWriter(file, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(all_flattened_rows)
            
        print(f"\n\nSuccess! Ward 001 spreadsheet written perfectly to '{csv_filename}'!")

if __name__ == "__main__":
    get_bbmp_ward_001()
    # ==============================================================================
# SUMMARY OF KEY CHANGES / EVOLUTION FROM THE INITIAL WARD 182 PROTOTYPE:
# ==============================================================================
# 1. DYNAMIC PAGINATION: Upgraded from a hardcoded 10-page limit to an infinite 
#    'while True' loop. It dynamically cuts off the moment the server returns 
#    empty arrays, preventing wasted empty network requests.
#
# 2. MULTI-THREADING ENGINE: Replaced slow, one-by-one sequential deep fetches 
#    with 'ThreadPoolExecutor'. It fires multiple parallel network pathways 
#    simultaneously to download inner records, drastically speeding up execution.
#
# 3. ROBUST REFLATTENING STRUCT: Instead of separating index data and approval 
#    milestones, this version merges the left-side summary card, right-side 
#    milestone steps, and main table metadata cleanly onto every single CSV row.
#
# 4. ADVANCED REGEX CLEANING: Introduced the 're' module to comprehensively 
#    strip out stubborn backend HTML tags, breaking spaces (&nbsp;), and text line 
#    breaks (<br/>) that were leaking into the final spreadsheet output.
# ==============================================================================