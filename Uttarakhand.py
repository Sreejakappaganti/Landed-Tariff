import os
import json
import re
from openpyxl import load_workbook

# Constants
EXCEL_PATH = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Uttarakhand.xlsx"
EXTRACTION_DIR = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Extraction\Uttarakhand"
TARGET_FY = "2025-26"

def normalize(text):
    """Remove spaces and special characters for comparison"""
    if not text: return ""
    return re.sub(r'[\s\-\/]', '', str(text)).lower()

def extract_loss_data():
    """
    Search JSONL files for both InSTS and Wheeling/Distribution Loss keywords.
    Returns a dict with found values and page numbers.
    """
    results_found = {
        "insts": {"val": None, "page": None},
        "wheeling": {"val": None, "page": None}
    }
    
    insts_keywords = ["PTCUL Loss", "InSTS Loss", "Transmission Loss", "STU Loss"]
    wheeling_keywords = ["Distribution Loss", "Wheeling Loss", "DISCOM Loss", "Overall Distribution Loss"]

    if not os.path.exists(EXTRACTION_DIR):
        print(f"Directory not found: {EXTRACTION_DIR}")
        return results_found

    files = [f for f in os.listdir(EXTRACTION_DIR) if f.endswith(".jsonl")]
    
    for filename in files:
        file_path = os.path.join(EXTRACTION_DIR, filename)
        with open(file_path, "r", encoding="utf-8") as f:
            for line in f:
                try:
                    data = json.loads(line)
                    rows = data.get("rows", [])
                    page_number = data.get("page_number")
                    table_heading = str(data.get("table_heading", "")).lower()
                    
                    for row in rows:
                        row_text = str(row).lower()
                        
                        # Check InSTS Loss
                        if any(kw.lower() in row_text for kw in insts_keywords):
                            for key, val in row.items():
                                if TARGET_FY in str(key) and val and str(val).strip() not in ["", "-"]:
                                    if "proposed" not in str(key).lower() and "claimed" not in str(key).lower():
                                        try:
                                            num = float(str(val).replace("%", "").strip())
                                            if 0 < num < 5:
                                                results_found["insts"] = {"val": str(val).strip(), "page": page_number}
                                        except: pass

                        # Check Wheeling Loss
                        if any(kw.lower() in row_text for kw in wheeling_keywords):
                            # Looking for Approved values in tables like 3.15 or 3.16
                            # We check for 'Approved' in the key or heading
                            is_approved_table = "approved" in table_heading or "control period" in table_heading
                            
                            for key, val in row.items():
                                if TARGET_FY in str(key) and val and str(val).strip() not in ["", "-"]:
                                    if "proposed" not in str(key).lower() and "claimed" not in str(key).lower() or "approved" in str(key).lower():
                                        try:
                                            num = float(str(val).replace("%", "").strip())
                                            if 5 < num < 25:
                                                results_found["wheeling"] = {"val": str(val).strip(), "page": page_number}
                                                if "approved" in str(key).lower():
                                                    break # Found explicit approved
                                        except: pass
                except: continue
                    
    return results_found

def update_excel():
    print("Starting Loss extraction for Uttarakhand...")
    data = extract_loss_data()
    
    if not os.path.exists(EXCEL_PATH):
        print(f"Excel file not found: {EXCEL_PATH}")
        return

    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    
    # Header mapping
    header_row = [cell.value for cell in ws[1]]
    col_map = {}
    for i, h in enumerate(header_row, 1):
        if not h: continue
        h_norm = normalize(h)
        if "instsloss" in h_norm:
            col_map["insts"] = i
        elif "wheelingloss" in h_norm:
            for v in ["11kv", "33kv", "66kv", "132kv"]:
                if v in h_norm:
                    col_map[v] = i

    target_row = 3
    
    # 1. Update InSTS Loss
    if data["insts"]["val"]:
        inst_str = f"{data['insts']['val']}(Pg:{data['insts']['page']})"
        if "insts" in col_map:
            ws.cell(row=target_row, column=col_map["insts"], value=inst_str)
            print(f"Updated InSTS Loss: {inst_str}")

    # 2. Update Wheeling Loss
    wheel_val = data["wheeling"]["val"]
    wheel_page = data["wheeling"]["page"]
    if wheel_val:
        wheel_str = f"{wheel_val}(Pg:{wheel_page})"
        for v in ["11kv", "33kv", "66kv", "132kv"]:
            if v in col_map:
                if "11" in v or "33" in v: # Apply distribution loss to 11 and 33
                    ws.cell(row=target_row, column=col_map[v], value=wheel_str)
                    print(f"Updated Wheeling Loss {v}: {wheel_str}")
                else:
                    ws.cell(row=target_row, column=col_map[v], value="NA")
                    print(f"Updated Wheeling Loss {v}: NA")
    else:
        for v in ["11kv", "33kv", "66kv", "132kv"]:
            if v in col_map:
                ws.cell(row=target_row, column=col_map[v], value="NA")

    wb.save(EXCEL_PATH)
    print("Excel saved successfully.")

if __name__ == "__main__":
    update_excel()
