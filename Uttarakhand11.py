import os
import json
import re
from openpyxl import load_workbook

# Constants
EXCEL_PATH = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Uttarakhand.xlsx"
EXTRACTION_DIR = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Extraction\Uttarakhand"
VOLTAGES = ["11kV", "33kV", "66kV", "132kV", "220kV"]

def format_with_page(value, page_number):
    """Format value as value(Pg:page_number)"""
    if value is None or str(value).strip().lower() in ["na", "none", "", "-"]:
        return "NA"
    val = str(value).strip()
    # Remove any existing page info if present to avoid duplication
    val = re.sub(r'\(Pg:\d+\)', '', val).strip()
    if page_number:
        return f"{val}(Pg:{page_number})"
    return val

def normalize(text):
    """Remove spaces and special characters for comparison"""
    if not text: return ""
    return re.sub(r'[\s\-\/]', '', str(text)).lower()

def extract_value_from_text(text):
    """Extract float value from text"""
    try:
        # Match number at start or inside text
        match = re.search(r'(\d+\.?\d*)', str(text).replace(",", ""))
        if match:
            return float(match.group(1))
    except:
        pass
    return None

def find_extracted_data():
    """
    Search JSONL files for InSTS Loss, Wheeling Loss, InSTS Charges, Wheeling Charges, and Cross Subsidy Surcharge.
    Returns a dictionary with extracted values and page numbers.
    """
    data_found = {
        "InSTS Loss": {"val": None, "page": None},
        "Wheeling Loss": {"val": None, "page": None},
        "InSTS Charges": {"val": None, "page": None},
        "Cross Subsidy Surcharge": {"val": None, "page": None},
    }
    
    # Initialize voltage dependent keys
    for v in VOLTAGES:
        data_found[f"Wheeling Charges {v}"] = {"val": None, "page": None}
        data_found[f"Cross Subsidy Surcharge {v}"] = {"val": None, "page": None}
        data_found[f"Additional Surcharge {v}"] = {"val": None, "page": None}
    
    # Keywords to search for Wheeling Charges
    wheeling_keywords = ["Wheeling Charge", "Discom Charge", "Distribution Charge", "Voltage Wise Charge"]
    
    if not os.path.exists(EXTRACTION_DIR):
        print(f"Directory not found: {EXTRACTION_DIR}")
        return data_found

    files = [f for f in os.listdir(EXTRACTION_DIR) if f.endswith(".jsonl")]
    
    for filename in files:
        file_path = os.path.join(EXTRACTION_DIR, filename)
        with open(file_path, "r", encoding="utf-8") as f:
            for line in f:
                try:
                    data = json.loads(line)
                    rows = data.get("rows", [])
                    page_number = data.get("page_number")
                    headers = data.get("headers", [])
                    table_heading = str(data.get("table_heading", "")).strip()
                    
                    header_text = " ".join([str(h) for h in headers if h])
                    
                    # ---------------------------------------------------------
                    # Cross Subsidy Surcharge Calculation
                    # ---------------------------------------------------------
                    if "cross subsidy" in table_heading.lower() or "cross subsidy" in header_text.lower():
                        pass 
                        # Calculation Logic Removed as per user request ("don't do any calculations")
                        # The document provides ABR and ACoS, but no explicit CSS INR rate table.
                        # Existing Tables (e.g. 6.17, 6.18) provide % values or implied calculated values.
                        # Explicit CSS rates (e.g. "Rs. 0.58/kWh") are not found in the text.
                        # Therefore, we yield NA.

                    # ---------------------------------------------------------
                    # Additional Surcharge Extraction
                    # ---------------------------------------------------------
                    if "additional surcharge" in table_heading.lower() or "additional surcharge" in header_text.lower():
                        # Explicitly check for rate units to avoid Revenue tables
                        if any(u in header_text.lower() for u in ["rs./kwh", "rs/kwh", "paise/unit", "rate"]):
                            for row in rows:
                                for key, val in row.items():
                                    if val and str(val).strip() not in ["", "-"]:
                                        val_float = extract_value_from_text(val)
                                        # Sanity check: Surcharge usually < 5 Rs/unit
                                        if val_float is not None and 0 < val_float < 5:
                                             val_str = str(val).strip()
                                             # Apply to all voltages as AS is usually uniform unless specified
                                             for v in VOLTAGES:
                                                 if data_found[f"Additional Surcharge {v}"]["val"] is None:
                                                     data_found[f"Additional Surcharge {v}"] = {"val": val_str, "page": page_number}

                    # ---------------------------------------------------------
                    # General Extraction
                    # ---------------------------------------------------------
                    for row in rows:
                        row_text = " ".join([str(v) for v in row.values() if v is not None])
                        
                        # InSTS Loss (PTCUL Loss)
                        if "PTCUL Loss" in row_text or "Transmission Loss" in row_text:
                            for key, val in row.items():
                                if "2025-26" in str(key) and val and str(val).strip() not in ["", "-"]:
                                    try:
                                        num = float(str(val).replace("%", "").strip())
                                        if num < 5:
                                            data_found["InSTS Loss"] = {"val": str(val).strip(), "page": page_number}
                                    except: pass
                        
                        # Wheeling Loss (Distribution Loss)
                        if "Overall Distribution Loss" in row_text or "Distribution Loss" in row_text:
                            if "AT&C" not in row_text and "Commercial" not in row_text:
                                for key, val in row.items():
                                    if "2025-26" in str(key) and val and str(val).strip() not in ["", "-"]:
                                        try:
                                            num = float(str(val).replace("%", "").strip())
                                            if 5 < num < 20:
                                                data_found["Wheeling Loss"] = {"val": str(val).strip(), "page": page_number}
                                        except: pass

                        # InSTS Charges
                        if ("Intra-State Transmission" in row_text or "InSTS Charge" in row_text or "STU Charge" in row_text):
                            if "Rs./kWh" in header_text or "Rs/kWh" in header_text or "paise" in header_text or "Rs./unit" in header_text:
                                for key, val in row.items():
                                    if val and str(val).strip() not in ["", "-"]:
                                        try:
                                            val_str = str(val).strip()
                                            num = float(val_str.replace(",", "").replace("Rs.", "").replace("/kWh", "").strip())
                                            if 0 < num < 10:
                                                data_found["InSTS Charges"] = {"val": val_str, "page": page_number}
                                        except: pass

                        # Wheeling Charges
                        has_wheeling_keyword = any(kw.lower() in table_heading.lower() or kw.lower() in row_text.lower() for kw in wheeling_keywords)
                        
                        if has_wheeling_keyword:
                            if "Rs./kWh" in header_text or "Rs/kWh" in header_text or "Rs./kVAh" in header_text or "INR/kWh" in header_text:
                                for voltage_kv in VOLTAGES:
                                    # check "11" in "11kV" -> "11"
                                    v_num = voltage_kv.lower().replace("kv", "")
                                    if v_num in row_text:
                                        for key, val in row.items():
                                            if val and str(val).strip() not in ["", "-"]:
                                                try:
                                                    val_str = str(val).strip()
                                                    match = re.search(r'(\d+\.?\d*)', val_str)
                                                    if match:
                                                        num = float(match.group(1))
                                                        if 0 < num < 20:
                                                            data_found[f"Wheeling Charges {voltage_kv}"] = {"val": val_str, "page": page_number}
                                                except: pass

                        # Fallback: Look for Industry voltage-wise tariffs if wheeling charges not found
                        if "HT Industry" in row_text or "LT Industry" in row_text:
                            if "Rs./kVAh" in header_text or "Rs./kWh" in header_text or "Rs/kVAh" in header_text:
                                for key, val in row.items():
                                    if val and str(val).strip() not in ["", "-"]:
                                        try:
                                            val_str = str(val).strip()
                                            match = re.search(r'(\d+\.?\d*)', val_str)
                                            if match:
                                                num = float(match.group(1))
                                                if 0 < num < 20:
                                                    # Use HT Industry rate as fallback for higher voltages
                                                    if "HT" in row_text:
                                                         for v in ["33kV", "66kV", "132kV", "220kV"]:
                                                             if data_found[f"Wheeling Charges {v}"]["val"] is None:
                                                                 data_found[f"Wheeling Charges {v}"] = {"val": val_str, "page": page_number}
                                                    # Use LT Industry rate as fallback for 11kV
                                                    if "LT" in row_text and data_found["Wheeling Charges 11kV"]["val"] is None:
                                                        data_found["Wheeling Charges 11kV"] = {"val": val_str, "page": page_number}
                                        except: pass
                except:
                    continue

    return data_found

def update_excel():
    print("Starting Excel update for Uttarakhand...")
    extracted = find_extracted_data()
    print(f"Extracted Data: {extracted}")
    
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    
    headers_row1 = [cell.value for cell in ws[1]]
    
    col_map = {}
    for i, h1 in enumerate(headers_row1, 1):
        h1_norm = normalize(h1)
        if "instsloss" in h1_norm:
            col_map["InSTS Loss"] = i
        elif "instscharges" in h1_norm or "transmissioncharge" in h1_norm or "stucharge" in h1_norm:
            col_map["InSTS Charges"] = i
        elif "wheelingloss" in h1_norm:
            for v in VOLTAGES:
                if normalize(v) in h1_norm:
                    col_map[f"Wheeling Loss {v}"] = i
        elif "wheelingcharges" in h1_norm or "wheelingcharge" in h1_norm:
            for v in VOLTAGES:
                if normalize(v) in h1_norm:
                    col_map[f"Wheeling Charges {v}"] = i
        elif any(k in h1_norm for k in ["crosssubsidy", "surchargecss", "crosssubsidysurcharge"]):
            for v in VOLTAGES:
                 if normalize(v) in h1_norm:
                     col_map[f"Cross Subsidy Surcharge {v}"] = i
        elif "electricityduty" in h1_norm:
             col_map["Electricity Duty"] = i
        elif "additionalsurcharge" in h1_norm:
             col_map["Additional Surcharge"] = i

    print(f"Column Mapping Found: {col_map}")
    
    # Values to write
    wheeling_loss_val = format_with_page(extracted["Wheeling Loss"]["val"], extracted["Wheeling Loss"]["page"])
    as_val = "NA"
    # Find any AS value found (assuming same for all voltages or just first found)
    for v in VOLTAGES:
        as_key = f"Additional Surcharge {v}"
        if as_key in extracted and extracted[as_key]["val"]:
             as_val = format_with_page(extracted[as_key]["val"], extracted[as_key]["page"])
             break
    
    results = {
        "InSTS Loss": format_with_page(extracted["InSTS Loss"]["val"], extracted["InSTS Loss"]["page"]),
        "InSTS Charges": format_with_page(extracted["InSTS Charges"]["val"], extracted["InSTS Charges"]["page"]),
        "Additional Surcharge": as_val
    }
    
    # Add Voltages specific entries
    for v in VOLTAGES:
        # Wheeling Loss - assuming same for all
        results[f"Wheeling Loss {v}"] = wheeling_loss_val
        
        # Wheeling Charges
        wc_key = f"Wheeling Charges {v}"
        if wc_key in extracted and extracted[wc_key]["val"]:
             results[f"Wheeling Charges {v}"] = format_with_page(extracted[wc_key]["val"], extracted[wc_key]["page"])
        else:
             results[f"Wheeling Charges {v}"] = "NA"
             
        # Cross Subsidy Surcharge
        css_key = f"Cross Subsidy Surcharge {v}"
        if css_key in extracted and extracted[css_key]["val"]:
            results[f"Cross Subsidy Surcharge {v}"] = format_with_page(extracted[css_key]["val"], extracted[css_key]["page"])
        else:
            results[f"Cross Subsidy Surcharge {v}"] = "NA"

        # Additional Surcharge (Handled globally above as single column)
        # as_key = f"Additional Surcharge {v}"
        # if as_key in extracted and extracted[as_key]["val"]:
        #    results[f"Additional Surcharge {v}"] = format_with_page(extracted[as_key]["val"], extracted[as_key]["page"])
        # else:
        #    results[f"Additional Surcharge {v}"] = "NA"

    target_row = 3
    if ws.max_row < 3:
        ws.append([])
        
    # Set default values for State/DISCOM
    if not ws.cell(row=target_row, column=1).value:
        ws.cell(row=target_row, column=1, value="Uttarakhand")
    if not ws.cell(row=target_row, column=3).value:
        ws.cell(row=target_row, column=3, value="UPCL")

    for key, value in results.items():
        if key in col_map:
            ws.cell(row=target_row, column=col_map[key], value=value)
            print(f"Updated {key} at column {col_map[key]} with value {value}")
            
    wb.save(EXCEL_PATH)
    print("Excel saved successfully.")

if __name__ == "__main__":
    update_excel()
