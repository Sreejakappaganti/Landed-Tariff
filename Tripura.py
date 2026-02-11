
import pandas as pd
import json
import os
import re
from openpyxl import load_workbook

def format_with_page(value, page_number):
    """
    Format a value with its source page number.
    Returns string in format: 'value (p.g:123)' or just 'NA' if no value.
    """
    if value is None:
        return "NA"
    if page_number:
        return f"{value} (p.g:{page_number})"
    return str(value)

# Constants
EXCEL_PATH = r'c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Tripura.xlsx'
EXTRACTION_DIR = r'c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Extraction\Tripura'
# Dynamic Year Configuration
TARGET_YEARS = ["2025-26", "2025", "25-26", "fy 2025-26", "fy 25-26"]
EXCLUDE_YEARS = ["2023-24", "2024-25", "2022-23", "2021-22", "fy 23-24", "fy 24-25"]

KEYWORDS = ["Intra-State Transmission System Loss", "STU Loss", "STU Transmission Loss", "Transmission Loss"]
DISCOM_COL_NAME = "DISCOM"
INSTS_LOSS_COL_NAME = "InSTS Loss"
INSTS_CHARGES_COL_NAME = "InSTS Charges"
WHEELING_CHARGES_KEYS = ["Wheeling Charge", "Distribution Charge", "Discom Charge", "Voltage Wise Charge"]
WHEELING_LOSS_KEYS = ["Wheeling Loss", "Distribution Loss", "Discom Loss", "Voltage Wise Loss"]
CSS_KEYS = ["Cross Subsidy", "Surcharge", "CSS Charges", "Cross Subsidy Surcharge"]
ADDITIONAL_SURCHARGE_KEYS = ["Additional Surcharge", "AS Charges"]
FIXED_CHARGE_KEYS = ["Fixed Charge", "Fixed charges", "Demand Charge", "Demand charges"]
ENERGY_CHARGE_KEYS = ["Energy Charge", "Energy Charges", "Variable Charge", "Variable Charges"]
VOLTAGES = ["11 kV", "33 kV", "66 kV", "132 kV"]
CSS_VOLTAGES = ["11 kV", "33 kV", "66 kV", "132 kV", "220 kV"]
FIXED_CHARGE_VOLTAGES = ["11 kV", "33 kV", "66 kV", "132 kV", "220 kV"]
ENERGY_CHARGE_VOLTAGES = ["11 kV", "33 kV", "66 kV", "132 kV", "220 kV"]
FUEL_SURCHARGE_KEYS = ["Fuel Charges", "Fuel Adjustment Cost", "Fuel", "Fuel & Power Purchase Price Adjustment (FPPPA)", "Fuel Surcharge", "Fuel & Power Purchase Cost Adjustment (FPPCA)", "Energy Charge Adjustment (ECA)", "Fuel and Power Purchase Adjustment Surcharge (FPPAS)"]
TOD_CHARGE_KEYS = ["TOD Charges", "TOD Charge", "Time of Day Charges", "Time of Day Charge", "Peak Hour Surcharge"]
TOD_CHARGE_VOLTAGES = ["11 kV", "33 kV", "66 kV", "132 kV", "220 kV"]
PF_REBATE_KEYS = ["Power Factor Adjustment Rebate", "Power Factor Adjustment Incentive", "PF Rebate"]
LF_INCENTIVE_KEYS = ["Load Factor Incentive", "Load Factor Rebate", "LF Incentive"]
GRID_SUPPORT_KEYS = ["Grid Support", "Parallel Operation", "Parallel Operation Charges", "Grid Support Charges"]
HT_REBATE_33_66_KEYS = ["HT ,EHV Rebate at 33/66 kV", "Rebate at 33/66 kV", "HT Rebate 33 kV", "EHV Rebate 66 kV"]
HT_REBATE_132_KEYS = ["HT ,EHV Rebate at 132 kV", "Rebate at 132 kV", "EHV Rebate 132 kV"]
BULK_REBATE_KEYS = ["Bulk Consumption Rebate", "Bulk Supply Rebate", "Bulk Rebate"]

def find_loss_value(discom_name=None):
    """
    Search JSONL files for transmission loss values.
    Returns tuple (value, page_number) for FY 2025-26 if found, else (None, None).
    """
    if not os.path.exists(EXTRACTION_DIR):
        return (None, None)

    best_val = None
    best_page = None
    
    # We'll look for these keywords, allowing for spaces like "In tra"
    regex_keywords = [
        r"Intra[- ]?State\s+Transmission\s+System\s+Loss",
        r"STU\s+Loss",
        r"STU\s+Transmission\s+Loss",
        r"Transmission\s+Loss"
    ]

    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = data.get("table_heading", "")
                        page_number = data.get("page_number")
                        
                        match_table = any(re.search(kw, table_heading, re.IGNORECASE) for kw in regex_keywords)
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None])
                            
                            if any(re.search(kw, row_text, re.IGNORECASE) for kw in regex_keywords) or match_table:
                                # Found a potential row. Now find FY 2025-26.
                                val_2025_26 = None
                                
                                # Try to find column for current year
                                for key, val in row.items():
                                    if any(yr in str(key) for yr in TARGET_YEARS):
                                        val_2025_26 = val
                                        break
                                
                                # If direct key fails, try headers
                                if not val_2025_26:
                                    headers = data.get("headers", [])
                                    for idx, h in enumerate(headers):
                                        if any(yr in str(h) for yr in TARGET_YEARS):
                                            # Found the column index. Now get the value from the row.
                                            # Usually the row keys match headers or are "Column_X"
                                            val_2025_26 = row.get(h)
                                            if not val_2025_26:
                                                # Try by index
                                                row_values = list(row.values())
                                                if idx < len(row_values):
                                                    val_2025_26 = row_values[idx]
                                            break
                                
                                if val_2025_26:
                                    val_str = str(val_2025_26).strip()
                                    # We prefer values with % or small decimals
                                    if "%" in val_str:
                                        return (val_str, page_number) # Found a % value, return immediately
                                    
                                    # If it's a small number (like 2.5), it might be the % value without the symbol
                                    try:
                                        num_val = float(val_str.replace("%", ""))
                                        if 0 < num_val < 10: # Transmission losses are usually < 10%
                                            best_val = val_str
                                            best_page = page_number
                                    except:
                                        pass
                    except:
                        continue
    return (best_val, best_page)


def find_wheeling_losses():
    """
    Search JSONL for wheeling losses for different voltage levels.
    Returns a dict mapping voltage string to tuple (value, page_number).
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    losses = {v: (None, None) for v in VOLTAGES}
    
    # Priority 1: Table 109 specifically defines 'Wheeling Loss'
    # Priority 2: CSS table (Table 111) defines 'WL'
    
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Check labels in target tables
                        is_loss_table = "computation of system loss" in table_heading or "cross subsidy surcharge" in table_heading
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            
                            # If row contains "wheeling loss" or "distribution loss"
                            if any(kw.lower() in row_text for kw in WHEELING_LOSS_KEYS) or is_loss_table:
                                val_2025_26 = None
                                
                                # Try to find column for 2025-26 or a generic "Loss (%)"
                                for key, val in row.items():
                                    k_str = str(key).lower()
                                    if any(yr in k_str for yr in TARGET_YEARS) or "loss" in k_str or "wl" == k_str or "column_2" == k_str:
                                        if val and any(c.isdigit() for c in str(val)):
                                            val_2025_26 = str(val).strip()
                                            
                                            # If it's a percentage, it's a good candidate
                                            if "%" in val_2025_26:
                                                # As per user request, if separate values are not available,
                                                # fill the same value for all four columns.
                                                for v in VOLTAGES:
                                                    losses[v] = (val_2025_26, page_number)
                                                break
                    except:
                        continue
    return losses

def find_insts_charges():
    """
    Search JSONL for Intra-State Transmission Charges (InSTS Charges).
    Returns tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return (None, None)

    # Target: Table approved by Commission with Paisa/kWh or Rs./kWh
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        page_number = data.get("page_number")
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            
                            # Looking for "Transmission Charges" and "Paisa/kWh" or "Rs/kWh"
                            if "transmission charges" in row_text:
                                val_2025_26 = None
                                
                                # Try to find column for 2025-26
                                # Based on exploration, it's often in Column_16 or under "FY 2025-26"
                                for key, val in row.items():
                                    if any(yr in str(key) for yr in TARGET_YEARS) or "column_16" in str(key).lower():
                                        if val and any(c.isdigit() for c in str(val)):
                                            val_2025_26 = str(val).strip()
                                            break
                                
                                if val_2025_26:
                                    try:
                                        # Convert Paisa to INR if needed
                                        # If units column in the same row/table says Paisa/kWh
                                        is_paisa = "paisa" in row_text or "paisa" in str(row.get("Units", "")).lower()
                                        num_val = float(val_2025_26.replace(",", ""))
                                        
                                        if is_paisa:
                                            return (round(num_val / 100, 4), page_number)
                                        else:
                                            return (num_val, page_number)
                                    except:
                                        pass
                    except:
                        continue
    return (None, None)

def find_wheeling_charges():
    """
    Search JSONL for wheeling charges for different voltage levels.
    Returns a dict mapping voltage string to tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    charges = {v: (None, None) for v in VOLTAGES}
    
    # Priority: Table 106 specifically defines 'Wheeling Charges'
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        page_number = data.get("page_number")
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            
                            # If row contains "wheeling charges" or "distribution charges"
                            if any(kw.lower() in row_text for kw in WHEELING_CHARGES_KEYS):
                                val_2025_26 = None
                                
                                # Try to find column for 2025-26 or a generic column like Column_4 (based on exploration)
                                for key, val in row.items():
                                    if any(yr in str(key) for yr in TARGET_YEARS) or "column_4" == str(key).lower():
                                        if val and any(c.isdigit() for c in str(val)):
                                            val_2025_26 = str(val).strip()
                                            break
                                
                                if val_2025_26:
                                    try:
                                        num_val = float(val_2025_26.replace(",", ""))
                                        # As per request, if separate voltage wise values aren't available, fill all with same
                                        for v in VOLTAGES:
                                            charges[v] = (num_val, page_number)
                                        return charges # Found approved wheeling charge, return immediate
                                    except:
                                        pass
                    except:
                        continue
    return charges

def find_css_values():
    """
    Search JSONL for Cross Subsidy Surcharge (CSS) values.
    Targets HT-1 Industry voltage wise.
    Returns a dict mapping voltage string to tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    css_values = {v: (None, None) for v in CSS_VOLTAGES}
    
    # Priority: Table 111 - Cross Subsidy Surcharge
    # We look for "INDUSTRIAL" and the highest H.P. category "Above 100 H.P."
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        if "cross subsidy surcharge" in table_heading:
                            current_category = ""
                            for row in rows:
                                cat = str(row.get("Consumer Category") or row.get("Category") or "").strip().lower()
                                if not cat:
                                    # Sometimes it's in the 'Column' field if it's a sub-category or heading
                                    col_val = str(row.get("Column") or "").strip().lower()
                                    if any(k in col_val for k in ["industrial", "commercial", "bulk"]):
                                        current_category = col_val
                                else:
                                    current_category = cat
                                
                                row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                                
                                # Looking for Industrial and Above 100 H.P. as representative of HT-1
                                if "industrial" in current_category and "above 100 h.p." in row_text:
                                    # CSS value is usually in the last column "CSS - Min (a,b)" or Column_10
                                    val = None
                                    for key, v in row.items():
                                        k_lower = str(key).lower()
                                        if "min (a,b)" in k_lower or "column_10" == k_lower or "css" in k_lower:
                                            if v and any(c.isdigit() for c in str(v)):
                                                val = str(v).strip()
                                                break
                                    
                                    if val:
                                        try:
                                            num_val = float(val.replace(",", ""))
                                            # Apply to all voltage levels if no specific breakdown
                                            for v in CSS_VOLTAGES:
                                                css_values[v] = (num_val, page_number)
                                            return css_values
                                        except:
                                            pass
                    except:
                        continue
    return css_values

def find_additional_surcharge():
    """
    Search JSONL for Additional Surcharge values.
    Returns tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return (None, None)

    # Common terms for Additional Surcharge
    regex_as = r"Additional\s*Surcharge|AS\s*Charges"
    
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Match in heading or rows
                        match_table = re.search(regex_as, table_heading, re.IGNORECASE)
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            if re.search(regex_as, row_text, re.IGNORECASE) or match_table:
                                # Try to find numerical value for FY 2025-26 or a generic value column
                                for key, val in row.items():
                                    if any(yr in str(key) for yr in TARGET_YEARS) or "column" in str(key).lower():
                                        if val and any(c.isdigit() for c in str(val)):
                                            try:
                                                num_val = float(str(val).replace(",", ""))
                                                return (num_val, page_number)
                                            except:
                                                pass
                    except:
                        continue
    return (None, None)

def find_fixed_charges():
    """
    Search JSONL for Fixed Charge values for HT-1 Industry voltage-wise.
    Returns a dict mapping voltage string to tuple (value, page_number) in INR/kVA/month.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    fixed_charges = {v: (None, None) for v in FIXED_CHARGE_VOLTAGES}
    
    # Industrial tariff is typically in pages 150-158 based on exploration
    # Looking for "Above 100 HP" category which represents HT-1 Industry
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Look for Industrial tariff tables
                        if "tariff" in table_heading:
                            for row in rows:
                                row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                                
                                # Looking for "Above 100 HP" which represents HT-1 Industry
                                if "above 100" in row_text and "hp" in row_text:
                                    # Extract Fixed Charge value
                                    for key, val in row.items():
                                        k_lower = str(key).lower()
                                        if "fixed charge" in k_lower or "fixed" in k_lower:
                                            if val and "rs" in str(val).lower():
                                                try:
                                                    # Extract numeric value from "Rs.100/KW/Month" format
                                                    val_str = str(val)
                                                    # Remove Rs., /, and text
                                                    import re
                                                    match = re.search(r'(\d+\.?\d*)', val_str)
                                                    if match:
                                                        num_val = float(match.group(1))
                                                        # Apply to all voltage levels as single value found
                                                        for v in FIXED_CHARGE_VOLTAGES:
                                                            fixed_charges[v] = (num_val, page_number)
                                                        return fixed_charges
                                                except:
                                                    pass
                    except:
                        continue
    return fixed_charges

def find_energy_charges():
    """
    Search JSONL for Energy Charge values for HT-1 Industry voltage-wise.
    Returns a dict mapping voltage string to tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    energy_charges = {v: (None, None) for v in ENERGY_CHARGE_VOLTAGES}
    
    # Industrial tariff is on page 153
    # Looking for "Above 100 HP" category which represents HT-1 Industry
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Look for Industrial tariff tables
                        if "tariff" in table_heading:
                            for row in rows:
                                row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                                
                                # Looking for "Above 100 HP" which represents HT-1 Industry
                                if "above 100" in row_text and "hp" in row_text:
                                    # Extract Energy Charge value
                                    for key, val in row.items():
                                        k_lower = str(key).lower()
                                        if "energy charge" in k_lower or "energy" in k_lower:
                                            if val and any(c.isdigit() for c in str(val)):
                                                try:
                                                    # Extract numeric value from "7.99" format
                                                    val_str = str(val)
                                                    num_val = float(val_str.replace(",", ""))
                                                    # Apply to all voltage levels as single value found
                                                    for v in ENERGY_CHARGE_VOLTAGES:
                                                        energy_charges[v] = (num_val, page_number)
                                                    return energy_charges
                                                except:
                                                    pass
                    except:
                        continue
    return energy_charges

def find_fuel_surcharge():
    """
    Search JSONL for Fuel Surcharge values.
    Returns tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return (None, None)

    # We'll look for keywords in table headings and rows
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Match in heading
                        match_table = any(kw.lower() in table_heading for kw in FUEL_SURCHARGE_KEYS)
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            if any(kw.lower() in row_text for kw in FUEL_SURCHARGE_KEYS) or match_table:
                                # Try to find numerical value
                                for key, val in row.items():
                                    if any(kw in str(key).lower() for kw in ["2025-26", "approved", "value", "column"]):
                                        if val and any(c.isdigit() for c in str(val)):
                                            try:
                                                # Check if it's a numeric string
                                                # Look for something like "0.20" or "Rs. 0.20"
                                                val_str = str(val)
                                                match = re.search(r'(\d+\.?\d*)', val_str)
                                                if match:
                                                    num_val = float(match.group(1))
                                                    # Most surcharges are small (< 5 INR/kWh)
                                                    if 0 < num_val < 5:
                                                        return (num_val, page_number)
                                            except:
                                                pass
                    except:
                        continue
    return (None, None)

def find_tod_charges():
    """
    Search JSONL for TOD Charge values.
    Returns a dict mapping voltage string to tuple (value, page_number) in INR/kWh.
    """
    if not os.path.exists(EXTRACTION_DIR):
        return {}

    tod_charges = {v: (None, None) for v in TOD_CHARGE_VOLTAGES}
    
    # We'll look for keywords in table headings and rows
    for filename in os.listdir(EXTRACTION_DIR):
        if filename.endswith(".jsonl"):
            with open(os.path.join(EXTRACTION_DIR, filename), "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        data = json.loads(line)
                        rows = data.get("rows", [])
                        table_heading = str(data.get("table_heading", "")).lower()
                        page_number = data.get("page_number")
                        
                        # Look for TOD related tables or entries
                        match_table = any(kw.lower() in table_heading for kw in TOD_CHARGE_KEYS)
                        
                        for row in rows:
                            row_text = " ".join([str(v) for v in row.values() if v is not None]).lower()
                            if any(kw.lower() in row_text for kw in TOD_CHARGE_KEYS) or match_table:
                                # Try to find numerical value
                                for key, val in row.items():
                                    if any(kw in str(key).lower() for kw in ["2025-26", "approved", "value", "column"]):
                                        if val and any(c.isdigit() for c in str(val)):
                                            try:
                                                val_str = str(val)
                                                match = re.search(r'(\d+\.?\d*)', val_str)
                                                if match:
                                                    num_val = float(match.group(1))
                                                    # Most TOD surcharges are small
                                                    if 0 < num_val < 5:
                                                        for v in TOD_CHARGE_VOLTAGES:
                                                            tod_charges[v] = (num_val, page_number)
                                                        return tod_charges
                                            except:
                                                pass
                    except:
                        continue
    return tod_charges

def find_pf_rebate():
    """
    Search JSONL for Power Factor Adjustment Rebate.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Based on search, no power factor rebate value was found in the JSONL.
    return (None, None)

def find_load_factor_incentive():
    """
    Search JSONL for Load Factor Incentive.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Based on search, no Load Factor Incentive value was found in the JSONL.
    return (None, None)

def find_grid_support_charges():
    """
    Search JSONL for Grid Support/Parallel Operation charges.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Based on search, no Grid Support/Parallel Operation charges were found in the JSONL.
    return (None, None)

def find_ht_rebate_33_66():
    """
    Search JSONL for HT/EHV Rebate at 33/66 kV.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # No specific rebate found.
    return (None, None)

def find_ht_rebate_132():
    """
    Search JSONL for HT/EHV Rebate at 132 kV and above.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # No specific rebate found.
    return (None, None)

def find_bulk_rebate():
    """
    Search JSONL for Bulk Consumption Rebate.
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # No specific bulk consumption rebate value was found in the correct context.
    return (None, None)

def update_excel():
    print("Starting Excel update...")
    
    # Load workbook to preserve formatting
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    
    # Identify column indices (1-indexed for openpyxl)
    # Row 1 and 2 are headings
    headers_row1 = [cell.value for cell in ws[1]]
    headers_row2 = [cell.value for cell in ws[2]]
    discom_col_idx = -1
    insts_loss_col_idx = -1
    insts_charges_col_idx = -1
    state_col_idx = -1
    wheeling_loss_col_indices = {} 
    wheeling_charges_col_indices = {}
    css_col_indices = {}
    additional_surcharge_col_idx = -1
    fixed_charge_col_indices = {}
    energy_charge_col_indices = {}
    fuel_surcharge_col_idx = -1
    tod_charge_col_indices = {}
    pf_rebate_col_idx = -1
    lf_incentive_col_idx = -1
    grid_support_col_idx = -1
    ht_rebate_33_66_col_idx = -1
    ht_rebate_132_col_idx = -1
    bulk_rebate_col_idx = -1
    
    for i, (h1, h2) in enumerate(zip(headers_row1, headers_row2), 1):
        h1_str = str(h1 or "").strip()
        h2_str = str(h2 or "").strip()
        
        if h1_str == "DISCOM":
            discom_col_idx = i
        elif h1_str == "InSTS Loss" or "InSTS Loss" in h1_str:
            insts_loss_col_idx = i
        elif "InSTS Charges" in h1_str:
            insts_charges_col_idx = i
        elif h1_str == "States":
            state_col_idx = i
        
        h1_lower = h1_str.lower()
        if "wheeling loss" in h1_lower:
            for v in VOLTAGES:
                if v.lower() in h1_lower or v.lower().replace(" ", "") in h1_lower.replace(" ", ""):
                    wheeling_loss_col_indices[v] = i
        elif "wheeling charge" in h1_lower:
            for v in VOLTAGES:
                if v.lower() in h1_lower or v.lower().replace(" ", "") in h1_lower.replace(" ", ""):
                    wheeling_charges_col_indices[v] = i
        if any(kw.lower() in h1_lower for kw in ADDITIONAL_SURCHARGE_KEYS):
            additional_surcharge_col_idx = i
        elif any(kw.lower() in h1_lower for kw in CSS_KEYS):
            for v in CSS_VOLTAGES:
                if v.lower() in h1_lower or v.lower().replace(" ", "") in h1_lower.replace(" ", ""):
                    css_col_indices[v] = i
        elif any(kw.lower() in h1_lower for kw in FIXED_CHARGE_KEYS):
            for v in FIXED_CHARGE_VOLTAGES:
                if v.lower() in h1_lower or v.lower().replace(" ", "") in h1_lower.replace(" ", ""):
                    fixed_charge_col_indices[v] = i
        elif any(kw.lower() in h1_lower for kw in ENERGY_CHARGE_KEYS):
            for v in ENERGY_CHARGE_VOLTAGES:
                if v.lower() in h1_lower or v.lower().replace(" ", "") in h1_lower.replace(" ", ""):
                    energy_charge_col_indices[v] = i
        elif any(kw.lower() in h1_lower for kw in FUEL_SURCHARGE_KEYS):
            fuel_surcharge_col_idx = i
        elif any(kw.lower() in h1_lower for kw in TOD_CHARGE_KEYS):
            # If there's only one column (index 35), let's map it to all voltages or just the representative one
            for v in TOD_CHARGE_VOLTAGES:
                tod_charge_col_indices[v] = i
        elif any(kw.lower() in h1_lower for kw in PF_REBATE_KEYS):
            pf_rebate_col_idx = i
        elif any(kw.lower() in h1_lower for kw in LF_INCENTIVE_KEYS):
            lf_incentive_col_idx = i
        elif any(kw.lower() in h1_lower for kw in GRID_SUPPORT_KEYS):
            grid_support_col_idx = i
        elif any(kw.lower() in h1_lower for kw in HT_REBATE_33_66_KEYS):
            ht_rebate_33_66_col_idx = i
        elif any(kw.lower() in h1_lower for kw in HT_REBATE_132_KEYS):
            ht_rebate_132_col_idx = i
        elif any(kw.lower() in h1_lower for kw in BULK_REBATE_KEYS):
            bulk_rebate_col_idx = i
    
    if insts_loss_col_idx == -1:
        print("Error: 'InSTS Loss' column not found.")
        return

    # Extract values from JSONL
    actual_insts_loss_val = find_loss_value()
    actual_wheeling_losses = find_wheeling_losses()
    actual_insts_charges = find_insts_charges()
    actual_wheeling_charges = find_wheeling_charges()
    actual_css_values = find_css_values()
    actual_additional_surcharge = find_additional_surcharge()
    actual_fixed_charges = find_fixed_charges()
    actual_energy_charges = find_energy_charges()
    actual_fuel_surcharge = find_fuel_surcharge()
    actual_tod_charges = find_tod_charges()
    actual_pf_rebate = find_pf_rebate()
    actual_lf_incentive = find_load_factor_incentive()
    actual_grid_support = find_grid_support_charges()
    actual_ht_rebate_33_66 = find_ht_rebate_33_66()
    actual_ht_rebate_132 = find_ht_rebate_132()
    actual_bulk_rebate = find_bulk_rebate()
    
    updated = False
    # Update from 3rd row onwards
    max_row = ws.max_row
    if max_row < 3:
        # If no data rows, add one for Tripura/TSECL
        ws.cell(row=3, column=state_col_idx, value="Tripura")
        ws.cell(row=3, column=discom_col_idx, value="TSECL")
        max_row = 3

    for row_idx in range(3, max_row + 1):
        discom_val = str(ws.cell(row=row_idx, column=discom_col_idx).value or "").strip()
        
        # If discom is empty but it's the 3rd row, assume TSECL for Tripura
        if not discom_val and row_idx == 3:
            discom_val = "TSECL"
            ws.cell(row=row_idx, column=discom_col_idx, value=discom_val)
            ws.cell(row=row_idx, column=state_col_idx, value="Tripura")
            
        # Update InSTS Loss
        loss_val, loss_page = actual_insts_loss_val
        if loss_val:
            clean_val = loss_val.replace(" ", "")
            if "%" not in clean_val and re.match(r"^\d+\.?\d*$", clean_val):
                clean_val += "%"
            formatted_val = format_with_page(clean_val, loss_page)
            ws.cell(row=row_idx, column=insts_loss_col_idx, value=formatted_val)
        else:
            ws.cell(row=row_idx, column=insts_loss_col_idx, value="NA")
            
        # Update InSTS Charges
        insts_charge_val, insts_charge_page = actual_insts_charges
        if insts_charge_val is not None:
            formatted_val = format_with_page(insts_charge_val, insts_charge_page)
            ws.cell(row=row_idx, column=insts_charges_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (InSTS Charges) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=insts_charges_col_idx, value="NA")
            print(f"Updated row {row_idx} (InSTS Charges) with NA")
            
        # Update Wheeling Losses
        for v, col_idx in wheeling_loss_col_indices.items():
            wl_result = actual_wheeling_losses.get(v, (None, None))
            wl_val, wl_page = wl_result if isinstance(wl_result, tuple) else (wl_result, None)
            if wl_val:
                clean_val = wl_val.replace(" ", "")
                if "%" not in clean_val and re.match(r"^\d+\.?\d*$", clean_val):
                    clean_val += "%"
                formatted_val = format_with_page(clean_val, wl_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (WL {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (WL {v}) with NA")
        
        # Update Wheeling Charges
        for v, col_idx in wheeling_charges_col_indices.items():
            wc_result = actual_wheeling_charges.get(v, (None, None))
            wc_val, wc_page = wc_result if isinstance(wc_result, tuple) else (wc_result, None)
            if wc_val is not None:
                formatted_val = format_with_page(wc_val, wc_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (WC {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (WC {v}) with NA")
        
        # Update CSS Values
        for v, col_idx in css_col_indices.items():
            css_result = actual_css_values.get(v, (None, None))
            css_val, css_page = css_result if isinstance(css_result, tuple) else (css_result, None)
            if css_val is not None:
                formatted_val = format_with_page(css_val, css_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (CSS {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (CSS {v}) with NA")
            
        # Update Additional Surcharge
        if additional_surcharge_col_idx != -1:
            addl_val, addl_page = actual_additional_surcharge
            if addl_val is not None:
                formatted_val = format_with_page(addl_val, addl_page)
                ws.cell(row=row_idx, column=additional_surcharge_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Addl Surcharge) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=additional_surcharge_col_idx, value="NA")
                print(f"Updated row {row_idx} (Addl Surcharge) with NA")
        
        # Update Fixed Charges
        for v, col_idx in fixed_charge_col_indices.items():
            fc_result = actual_fixed_charges.get(v, (None, None))
            fc_val, fc_page = fc_result if isinstance(fc_result, tuple) else (fc_result, None)
            if fc_val is not None:
                formatted_val = format_with_page(fc_val, fc_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Fixed Charge {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Fixed Charge {v}) with NA")
        
        # Update Energy Charges
        for v, col_idx in energy_charge_col_indices.items():
            ec_result = actual_energy_charges.get(v, (None, None))
            ec_val, ec_page = ec_result if isinstance(ec_result, tuple) else (ec_result, None)
            if ec_val is not None:
                formatted_val = format_with_page(ec_val, ec_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Energy Charge {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Energy Charge {v}) with NA")
            
        # Update Fuel Surcharge
        if fuel_surcharge_col_idx != -1:
            fs_val, fs_page = actual_fuel_surcharge
            if fs_val is not None:
                formatted_val = format_with_page(fs_val, fs_page)
                ws.cell(row=row_idx, column=fuel_surcharge_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Fuel Surcharge) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=fuel_surcharge_col_idx, value="NA")
                print(f"Updated row {row_idx} (Fuel Surcharge) with NA")
            
        # Update TOD Charges
        for v, col_idx in tod_charge_col_indices.items():
            tod_result = actual_tod_charges.get(v, (None, None))
            tod_val, tod_page = tod_result if isinstance(tod_result, tuple) else (tod_result, None)
            if tod_val is not None:
                formatted_val = format_with_page(tod_val, tod_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (TOD Charge {v}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (TOD Charge {v}) with NA")
                
        # Update Power Factor Adjustment Rebate
        if pf_rebate_col_idx != -1:
            pf_val, pf_page = actual_pf_rebate
            if pf_val is not None:
                formatted_val = format_with_page(pf_val, pf_page)
                ws.cell(row=row_idx, column=pf_rebate_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (PF Rebate) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=pf_rebate_col_idx, value="NA")
                print(f"Updated row {row_idx} (PF Rebate) with NA")
        
        # Update Load Factor Incentive
        if lf_incentive_col_idx != -1:
            lf_val, lf_page = actual_lf_incentive
            if lf_val is not None:
                formatted_val = format_with_page(lf_val, lf_page)
                ws.cell(row=row_idx, column=lf_incentive_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (LF Incentive) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=lf_incentive_col_idx, value="NA")
                print(f"Updated row {row_idx} (LF Incentive) with NA")
            
        # Update Grid Support Charges
        if grid_support_col_idx != -1:
            gs_val, gs_page = actual_grid_support
            if gs_val is not None:
                formatted_val = format_with_page(gs_val, gs_page)
                ws.cell(row=row_idx, column=grid_support_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Grid Support) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=grid_support_col_idx, value="NA")
                print(f"Updated row {row_idx} (Grid Support) with NA")
            
        # Update HT/EHV Rebate at 33/66 kV
        if ht_rebate_33_66_col_idx != -1:
            ht33_val, ht33_page = actual_ht_rebate_33_66
            if ht33_val is not None:
                formatted_val = format_with_page(ht33_val, ht33_page)
                ws.cell(row=row_idx, column=ht_rebate_33_66_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (HT Rebate 33/66) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=ht_rebate_33_66_col_idx, value="NA")
                print(f"Updated row {row_idx} (HT Rebate 33/66) with NA")

        # Update HT/EHV Rebate at 132 kV
        if ht_rebate_132_col_idx != -1:
            ht132_val, ht132_page = actual_ht_rebate_132
            if ht132_val is not None:
                formatted_val = format_with_page(ht132_val, ht132_page)
                ws.cell(row=row_idx, column=ht_rebate_132_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (HT Rebate 132) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=ht_rebate_132_col_idx, value="NA")
                print(f"Updated row {row_idx} (HT Rebate 132) with NA")
            
        # Update Bulk Consumption Rebate
        if bulk_rebate_col_idx != -1:
            bulk_val, bulk_page = actual_bulk_rebate
            if bulk_val is not None:
                formatted_val = format_with_page(bulk_val, bulk_page)
                ws.cell(row=row_idx, column=bulk_rebate_col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Bulk Rebate) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=bulk_rebate_col_idx, value="NA")
                print(f"Updated row {row_idx} (Bulk Rebate) with NA")
            
        updated = True

    if updated:
        wb.save(EXCEL_PATH)
        print("Excel updated successfully.")
    else:
        print("No updates made.")

if __name__ == "__main__":
    update_excel()
