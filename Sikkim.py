"""
Sikkim Tariff Data Extraction Script
Extracts InSTS Loss and Wheeling Loss values from JSONL data and updates Sikkim.xlsx
"""

import json
import os
import re
from openpyxl import load_workbook

# Paths configuration
EXTRACTION_PATH = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Extraction\Sikkim"
EXCEL_PATH = r"c:\Users\sreej\OneDrive\Desktop\Landed tariff\project\Sikkim.xlsx"

# Voltage levels for Wheeling Loss
VOLTAGE_LEVELS = ['11 kV', '33 kV', '66 kV', '132 kV']

# Keywords for Wheeling Loss columns
WHEELING_LOSS_KEYWORDS = [
    'wheeling loss',
    'discom loss',
    'distribution loss',
    'voltage wise loss'
]

# Dynamic Year Configuration
TARGET_YEARS = ["2025-26", "2025", "25-26", "fy 2025-26", "fy 25-26"]
EXCLUDE_YEARS = ["2023-24", "2024-25", "2022-23", "2021-22", "fy 23-24", "fy 24-25"]

def check_year_validity(text):
    """
    Returns True if text appears to be for the current target year,
    or at least doesn't explicitly belong to an excluded year.
    """
    text = text.lower()
    if any(ex in text for ex in EXCLUDE_YEARS):
        if not any(tg in text for tg in TARGET_YEARS):
             return False
    return True

def format_with_page(value, page_number):
    """Format value with page number in the format: value (Pg:XXX)"""
    if page_number is not None:
        return f"{value} (Pg:{page_number})"
    return str(value)

def load_jsonl_data():
    """Load all JSONL files from the Sikkim extraction folder"""
    data = []
    for filename in os.listdir(EXTRACTION_PATH):
        if filename.endswith('.jsonl'):
            filepath = os.path.join(EXTRACTION_PATH, filename)
            with open(filepath, 'r', encoding='utf-8') as f:
                for line in f:
                    try:
                        data.append(json.loads(line.strip()))
                    except json.JSONDecodeError:
                        continue
    return data


def find_insts_loss(data):
    """
    Find Intra-State Transmission / T&D Loss (InSTS).
    Keywords: Intra-State Transmission System Loss, STU Loss, STU Transmission Loss, Transmission Loss
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search
    loss_keywords = [
        'intra-state transmission system loss', 
        'stu loss', 
        'stu transmission loss', 
        'transmission loss'
    ]

    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        table_heading = table.get('table_heading', '').lower()
        
        if not check_year_validity(table_heading):
            continue
        
        # Search using keywords
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in loss_keywords):
                # Identify potential value columns
                for key, value in row.items():
                    if value and isinstance(value, str):
                        # Clean value (remove % and whitespace)
                        val_str = str(value).strip().replace('%', '')
                        # Simple check for percentage-like number
                        if re.match(r'^\d+\.?\d*$', val_str):
                             # Additional check to ensure it's likely a percentage loss (0-30%)
                            if 0 < float(val_str) < 30:
                                 # Verify column context if possible (e.g., 'Approved', '2025-26')
                                 # Or if the row text itself is very strong evidence
                                if 'approved' in str(key).lower() or any(yr in str(key).lower() for yr in TARGET_YEARS):
                                    print(f"Found InSTS Loss: {val_str}% from page {page_number}")
                                    return (val_str + '%', page_number)

    return (None, None)






def find_wheeling_losses(data):
    """
    Search for Wheeling Loss values for different voltage levels (11kV, 33kV, 66kV, 132kV).
    Keywords: Wheeling Loss, Discom Loss, Distribution Loss, Voltage Wise Loss
    
    Returns a dict mapping voltage string to tuple (value, page_number).
    Only looks for HT-1 Industry Voltage wise data.
    
    Note: Sikkim's tariff order only has overall T&D losses, no voltage-wise breakdown.
    """
    # Initialize results for all voltage levels
    wheeling_losses = {
        '11 kV': (None, None),
        '33 kV': (None, None),
        '66 kV': (None, None),
        '132 kV': (None, None)
    }
    
    # Keywords to identify wheeling/distribution loss tables (STRICT matching)
    loss_keywords = [
        'wheeling loss', 
        'discom loss', 
        'distribution loss', 
        'voltage wise loss', 
        'voltage-wise loss',
        'css',
        'cost of supply',
        'cross subsidy'
    ]
    
    # Look for tables that EXPLICITLY contain wheeling/distribution loss keywords
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        if not check_year_validity(table_heading):
            continue
            
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading contains relevant loss keywords
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = table_heading + ' ' + header_text
        
        # STRICT: Only process tables that explicitly mention loss-related keywords
        has_loss_keyword = any(kw in table_text for kw in loss_keywords)
        
        # Skip infrastructure/line tables (like "EHT Lines, HT Lines and LT Lines")
        is_infrastructure = any(term in table_text for term in ['lines', 'ckt', 'circuit', 'transformer', 'substation'])
        
        if has_loss_keyword and not is_infrastructure:
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Row must also contain 'loss' keyword to be considered
                if 'loss' not in row_text and 'wl' not in row_text:
                    continue
                
                # Check each voltage level
                for voltage in ['11', '33', '66', '132']:
                    voltage_key = f'{voltage} kV'
                    
                    # Look for voltage patterns like "11 kV", "11kV", "11 KV"
                    voltage_patterns = [
                        f'{voltage} kv', f'{voltage}kv', f'at {voltage} kv',
                        f'{voltage} kv level', f'ht at {voltage}'
                    ]
                    
                    if any(vp in row_text for vp in voltage_patterns):
                        # Check if row has Units column with %
                        units = row.get('Units', '')
                        if units != '%':
                            continue
                        
                        # Found a row with this voltage and % unit, look for percentage value
                        for key, value in row.items():
                            if value and isinstance(value, str):
                                val_str = str(value).strip()
                                # Match percentage patterns
                                percent_match = re.search(r'^(\d+\.?\d*)\s*%?$', val_str)
                                if percent_match:
                                    val = percent_match.group(1)
                                    # Reasonable loss percentage (between 0.1 and 25%)
                                    try:
                                        val_float = float(val)
                                        if 0.1 < val_float < 25 and val not in ['0', '0.0', '0.00']:
                                            wheeling_losses[voltage_key] = (val + '%', page_number)
                                            print(f"Found Wheeling Loss for {voltage_key}: {val}% from page {page_number}")
                                            break
                                    except ValueError:
                                        continue
    
    return wheeling_losses


def find_insts_charges(data):
    """
    Find InSTS Charges / Intra-State Transmission System Charges value from the extracted data.
    Keywords: InSTS Charges, Intra-State Transmission System Charges, STU Charges, 
              STU Transmission Charges, Transmission Charges, Open Access Transmission Charges
    
    Units: INR/kWh (direct values only)
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search
    charge_keywords = [
        'insts charges',
        'intra-state transmission system charges',
        'stu charges',
        'stu transmission charges',
        'transmission charges',
        'open access transmission charges',
        'transmission'
    ]
    
    # Priority 1: Look for tables with transmission charges in Rs/kWh or INR/kWh format
    for table in data:
        table_heading = table.get('table_heading', '')
        if not check_year_validity(table_heading):
            continue
            
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check table heading and headers
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Look for tables with transmission/STU charges AND per-unit indicators
        has_transmission = any(kw in table_text for kw in charge_keywords)
        has_per_unit = any(unit in table_text for unit in ['rs/kwh', 'inr/kwh', '/kwh', 'per kwh', 'paise/kwh'])
        
        if has_transmission:
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # If specifically looking for charges
                if 'charge' in row_text or 'rate' in row_text:
                     # Check each value
                    for key, value in row.items():
                        # Skip serial number columns
                        if any(term in str(key).lower() for term in ['sl', 'no.', 'serial', 's.no']):
                            continue

                        if value and isinstance(value, str):
                            val_str = str(value).strip()
                            
                            # Check if it looks like a rate (decimal)
                            if re.match(r'^[\d.]+$', val_str):
                                try:
                                    val_float = float(val_str)
                                    # Reasonable per-unit charge range (0.01 to 10 Rs/kWh)
                                    if 0.01 < val_float < 10:
                                        # Avoid simple integers 1, 2, 3 unless they are clearly rates (unlikely for exactly 1.0)
                                        if float(val_str).is_integer() and float(val_str) < 5:
                                            continue

                                        # Double check if row mentions "Transmission" or "STU"
                                        if any(kw in row_text for kw in ['transmission', 'stu', 'open access']):
                                            print(f"Found InSTS Charge: {val_str} Rs/kWh from page {page_number}")
                                            return (val_str, page_number)
                                except ValueError:
                                    continue
    
    print("No direct InSTS Charges (INR/kWh) value found in the document")
    return (None, None)



def find_wheeling_charges(data):
    """
    Find Wheeling Charges for different voltage levels (11kV, 33kV, 66kV, 132kV).
    Keywords: Wheeling Charges, Discom Charges, Distribution Charges, Voltage Wise Charges
    
    Units: INR/kWh (direct values only, no calculations)
    
    Falls back to Industry Voltage wise if wheeling charges not found.
    Returns a dict mapping voltage string to tuple (value, page_number).
    """
    # Initialize results for all voltage levels
    wheeling_charges = {
        '11 kV': (None, None),
        '33 kV': (None, None),
        '66 kV': (None, None),
        '132 kV': (None, None)
    }
    
    # Keywords to identify wheeling/distribution charge tables
    charge_keywords = [
        'wheeling charge',
        'discom charge',
        'distribution charge',
        'voltage wise charge',
        'voltage-wise charge'
    ]
    
    # Priority 1: Look for voltage-wise wheeling charges tables
    for table in data:
        table_heading = table.get('table_heading', '')
        if not check_year_validity(table_heading):
            continue
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Check for wheeling charge keywords
        has_charge_keyword = any(kw in table_text for kw in charge_keywords)
        
        # Also check for per-unit indicators
        has_per_unit = any(unit in table_text for unit in ['rs/kwh', 'inr/kwh', '/kwh', 'per kwh'])
        
        if has_charge_keyword or (has_per_unit and 'wheeling' in table_text):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Check each voltage level
                for voltage in ['11', '33', '66', '132']:
                    voltage_key = f'{voltage} kV'
                    
                    voltage_patterns = [
                        f'{voltage} kv', f'{voltage}kv', f'at {voltage} kv',
                        f'{voltage} kv level', f'ht at {voltage}', f'{voltage}kv level'
                    ]
                    
                    if any(vp in row_text for vp in voltage_patterns):
                        for key, value in row.items():
                            if value and isinstance(value, str):
                                val_str = str(value).strip()
                                # Match per-unit values
                                if re.match(r'^[\d.]+$', val_str):
                                    try:
                                        val_float = float(val_str)
                                        # Reasonable wheeling charge range (0.01 to 5 Rs/kWh)
                                        if 0.01 < val_float < 5:
                                            wheeling_charges[voltage_key] = (val_str, page_number)
                                            print(f"Found Wheeling Charge for {voltage_key}: {val_str} Rs/kWh from page {page_number}")
                                            break
                                    except ValueError:
                                        continue
    
    # Priority 2: Look for single wheeling charge (not voltage-wise)
    # If no voltage-wise charges found, use single value for all
    single_wheeling_charge = None
    single_page = None
    
    for table in data:
        table_heading = table.get('table_heading', '')
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Look for wheeling charges table
        if 'wheeling charge' in table_text:
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Look for Rs/kWh values
                if 'rs/kwh' in row_text or 'wheeling' in row_text:
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            val_str = str(value).strip()
                            if re.match(r'^[\d.]+$', val_str):
                                try:
                                    val_float = float(val_str)
                                    if 0.01 < val_float < 5:
                                        single_wheeling_charge = val_str
                                        single_page = page_number
                                        print(f"Found single Wheeling Charge: {val_str} Rs/kWh from page {page_number}")
                                        break
                                except ValueError:
                                    continue
    
    # If no voltage-wise charges found but single charge exists, apply to all voltages
    if single_wheeling_charge:
        all_empty = all(v[0] is None for v in wheeling_charges.values())
        if all_empty:
            print(f"Applying single wheeling charge {single_wheeling_charge} to all voltage levels")
            for voltage_key in wheeling_charges.keys():
                wheeling_charges[voltage_key] = (single_wheeling_charge, single_page)
    
    return wheeling_charges


def find_cross_subsidy_charges(data):
    """
    Find Cross Subsidy Surcharge for different voltage levels (11kV, 33kV, 66kV, 132kV, 220kV).
    Keywords: Cross Subsidy, Surcharge, CSS Charges, Cross Subsidy Surcharge
    
    Units: INR/kWh (direct values only, no calculations)
    
    Falls back to Industry Voltage wise if cross subsidy surcharge not found.
    Returns a dict mapping voltage string to tuple (value, page_number).
    """
    # Initialize results for all voltage levels
    cross_subsidy_charges = {
        '11 kV': (None, None),
        '33 kV': (None, None),
        '66 kV': (None, None),
        '132 kV': (None, None),
        '220 kV': (None, None)
    }
    
    # Keywords to identify cross subsidy surcharge tables
    css_keywords = [
        'cross subsidy',
        'surcharge',
        'css charge',
        'cross subsidy surcharge'
    ]
    
    # Priority 1: Look for voltage-wise cross subsidy surcharge tables
    for table in data:
        table_heading = table.get('table_heading', '')
        if not check_year_validity(table_heading):
            continue
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Check for cross subsidy keywords
        has_css_keyword = any(kw in table_text for kw in css_keywords)
        
        if has_css_keyword:
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Check each voltage level
                for voltage in ['11', '33', '66', '132', '220']:
                    voltage_key = f'{voltage} kV'
                    
                    voltage_patterns = [
                        f'{voltage} kv', f'{voltage}kv', f'at {voltage} kv',
                        f'{voltage} kv level', f'ht at {voltage}', f'{voltage}kv level'
                    ]
                    
                    if any(vp in row_text for vp in voltage_patterns):
                        for key, value in row.items():
                            if value and isinstance(value, str):
                                val_str = str(value).strip()
                                # Match per-unit values
                                if re.match(r'^[\d.]+$', val_str):
                                    try:
                                        val_float = float(val_str)
                                        # Reasonable CSS range (0.01 to 10 Rs/kWh)
                                        if 0.01 < val_float < 10:
                                            cross_subsidy_charges[voltage_key] = (val_str, page_number)
                                            print(f"Found Cross Subsidy Surcharge for {voltage_key}: {val_str} Rs/Unit from page {page_number}")
                                            break
                                    except ValueError:
                                        continue
    
    # Priority 2: Look for single cross subsidy surcharge (not voltage-wise)
    # If no voltage-wise charges found, use single value for all
    single_css = None
    single_page = None
    
    for table in data:
        table_heading = table.get('table_heading', '')
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Look for cross subsidy surcharge table
        if 'cross subsidy' in table_text:
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Look for cross subsidy surcharge to be levied or Rs/Unit values
                # Check for "Cross Subsidy Surcharge to be Levied" column
                css_levied = row.get('Cross Subsidy Surcharge to be Levied', '')
                if css_levied and str(css_levied).strip():
                    val_str = str(css_levied).strip()
                    if re.match(r'^[\d.]+$', val_str):
                        try:
                            val_float = float(val_str)
                            if 0.01 < val_float < 10:
                                single_css = val_str
                                single_page = page_number
                                print(f"Found single Cross Subsidy Surcharge: {val_str} Rs/Unit from page {page_number}")
                                break
                        except ValueError:
                            pass
                
                # Also check Column_1 which often has the CSS value
                if 'rs' in row_text and '/unit' in row_text:
                    for key, value in row.items():
                        if value and isinstance(value, str) and key != 'FY 2025-26':
                            val_str = str(value).strip()
                            if re.match(r'^[\d.]+$', val_str):
                                try:
                                    val_float = float(val_str)
                                    if 0.01 < val_float < 10:
                                        single_css = val_str
                                        single_page = page_number
                                        print(f"Found single Cross Subsidy Surcharge: {val_str} Rs/Unit from page {page_number}")
                                        break
                                except ValueError:
                                    continue
                
                # Check for HT category rows with CSS value
                if 'ht' in row_text and ('1 mw' in row_text or 'mw' in row_text):
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            val_str = str(value).strip()
                            if re.match(r'^[\d.]+$', val_str):
                                try:
                                    val_float = float(val_str)
                                    if 0.5 < val_float < 5:  # Reasonable CSS range
                                        single_css = val_str
                                        single_page = page_number
                                        print(f"Found Cross Subsidy Surcharge for HT: {val_str} Rs/Unit from page {page_number}")
                                except ValueError:
                                    continue
    
    # If no voltage-wise CSS found but single CSS exists, apply to all voltages
    if single_css:
        all_empty = all(v[0] is None for v in cross_subsidy_charges.values())
        if all_empty:
            print(f"Applying single Cross Subsidy Surcharge {single_css} to all voltage levels")
            for voltage_key in cross_subsidy_charges.keys():
                cross_subsidy_charges[voltage_key] = (single_css, single_page)
    
    return cross_subsidy_charges


def find_additional_surcharge(data):
    """
    Find Additional Surcharge value from the extracted data.
    Keywords: Additional Surcharge
    
    Units: INR/kWh (direct values only, no calculations)
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search for Additional Surcharge
    as_keywords = [
        'additional surcharge',
        'addl surcharge',
        'addl. surcharge'
    ]
    
    # Search for Additional Surcharge in tables
    for table in data:
        table_heading = table.get('table_heading', '')
        if not check_year_validity(table_heading):
            continue
        headers = table.get('headers', [])
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        header_text = ' '.join(str(h).lower() for h in headers if h)
        table_text = (table_heading + ' ' + header_text).lower()
        
        # Check for additional surcharge keywords
        if any(kw in table_text for kw in as_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                if any(kw in row_text for kw in as_keywords):
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            val_str = str(value).strip()
                            if re.match(r'^[\d.]+$', val_str):
                                try:
                                    val_float = float(val_str)
                                    if 0.01 < val_float < 5:
                                        print(f"Found Additional Surcharge: {val_str} Rs/kWh from page {page_number}")
                                        return (val_str, page_number)
                                except ValueError:
                                    continue
                                    
    # Also check if it's listed in Open Access tables without explicit "Additional Surcharge" in name
    # but maybe as a row item
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in as_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        val_str = str(value).strip()
                        if re.match(r'^[\d.]+$', val_str):
                            try:
                                val_float = float(val_str)
                                if 0.01 < val_float < 5:
                                    print(f"Found Additional Surcharge: {val_str} Rs/kWh from page {page_number}")
                                    return (val_str, page_number)
                            except ValueError:
                                continue

    print("No direct Additional Surcharge (INR/kWh) value found in the document")
    return (None, None)


def find_fixed_charges(data):
    """
    Find Fixed Charges / Demand Charges for different voltage levels (11kV, 33kV, 66kV, 132kV, 220kV).
    Keywords: Fixed Charges, Demand Charges
    
    Units: INR/kVA/month
    
    Returns a dict mapping voltage string to tuple (value, page_number).
    """
    # Initialize results for all voltage levels
    fixed_charges = {
        '11 kV': (None, None),
        '33 kV': (None, None),
        '66 kV': (None, None),
        '132 kV': (None, None),
        '220 kV': (None, None)
    }
    
    # Priority: HT Industrial Consumers (most relevant for voltage-wise)
    # Tiers found: Upto 250 kVA: 250, 250-500 kVA: 290, 500 kVA and above: 560
    
    ht_industrial_found = False
    
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        if not check_year_validity(table_heading):
            continue
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Look for Table 9.2 or HT Industrial tariff sections
        # Sikkim uses "Table 9.2" or "Tariff approved" etc.
        if any(kw in table_heading for kw in ['tariff', 'rate', 'approved']):
            in_ht_section = False
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Start of HT section
                if 'ht' in row_text and ('3.3 kv' in row_text or 'industrial' in row_text):
                    in_ht_section = True
                    print(f"DEBUG: Found HT Industrial section in page {page_number}")
                    continue
                
                # Stop if we hit LT sections (B or C usually) or Bulk Supply
                if in_ht_section:
                    # If the row starts with a new category like 'B', 'C', 'Bulk'
                    # Or contains keywords that clearly indicate end of HT Industrial
                    if any(kw in row_text for kw in ['bulk supply', 'domestic', 'commercial']):
                        in_ht_section = False
                    # Check if it's the specific LT section marker
                    if re.match(r'^\s*[b-z]\s*$', row_text.strip()):
                        in_ht_section = False

                if in_ht_section:
                    # Look for demand charges in this row
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            # Pattern: Rs 560/KVA/Month or 560/KVA/Month
                            val_match = re.search(r'(?:rs|₹|\$)?\s*(\d+)\s*/\s*kva\s*/\s*month', str(value).lower())
                            if val_match:
                                val = val_match.group(1)
                                print(f"DEBUG: Found demand charge {val} in page {page_number}")
                                
                                # We want the highest tier if multiple, or the one for "above 500"
                                if '500' in row_text and 'above' in row_text:
                                    for v_key in ['11 kV', '33 kV', '66 kV', '132 kV', '220 kV']:
                                        fixed_charges[v_key] = (val, page_number)
                                    ht_industrial_found = True
                                elif not fixed_charges['11 kV'][0] or int(val) > int(fixed_charges['11 kV'][0]):
                                    # Take the higher value found so far in HT section
                                    for v_key in ['11 kV', '33 kV', '66 kV', '132 kV', '220 kV']:
                                        fixed_charges[v_key] = (val, page_number)
                                    ht_industrial_found = True




    # Fallback: specific search for "Industrial" and "Demand Charge" if HT section logic failed
    if not ht_industrial_found:
        print("DEBUG: HT Industrial section logic failed, trying fallback search")
        for table in data:
            rows = table.get('rows', [])
            page_number = table.get('page_number')
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                if 'industrial' in row_text and ('demand' in row_text or 'fixed' in row_text):
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            # Try to find a number followed by /kva or /month or just a likely demand charge
                            val_match = re.search(r'(\d+)\s*/\s*kva', str(value).lower())
                            if not val_match:
                                val_match = re.search(r'^₹?\s*(\d+)$', str(value).strip())
                            
                            if val_match:
                                val = val_match.group(1)
                                try:
                                    val_float = float(val)
                                    if 100 < val_float < 1000:
                                        for v_key in ['11 kV', '33 kV', '66 kV']:
                                            fixed_charges[v_key] = (val, page_number)
                                        ht_industrial_found = True
                                except ValueError:
                                    continue

    # Bulk Supply fallback for 11kV/66kV if still not found
    if not fixed_charges['11 kV'][0] or not fixed_charges['66 kV'][0]:
        for table in data:
            rows = table.get('rows', [])
            page_number = table.get('page_number')
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                if 'bulk' in row_text and 'ht' in row_text:
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            val_match = re.search(r'₹?\s*(\d+)\s*/\s*kva', str(value).lower())
                            if val_match:
                                val = val_match.group(1)
                                if not fixed_charges['11 kV'][0]: fixed_charges['11 kV'] = (val, page_number)
                                if not fixed_charges['66 kV'][0]: fixed_charges['66 kV'] = (val, page_number)
                                # For 33kV, we can assume same as 11/66 if not found
                                if not fixed_charges['33 kV'][0]: fixed_charges['33 kV'] = (val, page_number)

    return fixed_charges


def find_energy_charges(data):
    """
    Find Energy Charges / Variable Charges for different voltage levels (11kV, 33kV, 66kV, 132kV, 220kV).
    Keywords: Energy Charges, Variable Charges
    
    Units: INR/kVAh
    
    Returns a dict mapping voltage string to tuple (value, page_number).
    """
    # Initialize results for all voltage levels
    energy_charges = {
        '11 kV': (None, None),
        '33 kV': (None, None),
        '66 kV': (None, None),
        '132 kV': (None, None),
        '220 kV': (None, None)
    }
    
    # Priority: HT Industrial Consumers (most relevant for voltage-wise)
    # Tiers found: Upto 250 kVA: 690 Paisa, 250-500 kVA: 740 Paisa, 500 kVA and above: 790 Paisa
    
    ht_industrial_found = False
    
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        if not check_year_validity(table_heading):
            continue
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Look for Table 9.2 or HT Industrial tariff sections
        if any(kw in table_heading for kw in ['tariff', 'rate', 'approved']):
            in_ht_section = False
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Start of HT section
                if 'ht' in row_text and ('3.3 kv' in row_text or 'industrial' in row_text):
                    in_ht_section = True
                    continue
                
                # Stop if we hit LT sections
                if in_ht_section:
                    if any(kw in row_text for kw in ['bulk supply', 'domestic', 'commercial']):
                        in_ht_section = False
                    if re.match(r'^\s*[b-z]\s*$', row_text.strip()):
                        in_ht_section = False

                if in_ht_section:
                    # Look for energy charges in this row
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            # Pattern: 790 Paisa/KVAh or 790 Paisa/Unit
                            val_match = re.search(r'(\d+)\s*paisa\s*/\s*(?:kvah|unit|kwh)', str(value).lower())
                            
                            # Fallback: if in HT section and we see a likely Paisa value (e.g. 400-900)
                            if not val_match and re.match(r'^\d+$', str(value).strip()):
                                temp_val = int(str(value).strip())
                                if 400 < temp_val < 1000: # Typical energy charges in Paisa
                                    val_paisa = str(temp_val)
                                    val_match = True # Dummy truth for the next block
                            
                            if val_match:
                                if not isinstance(val_match, bool):
                                    val_paisa = val_match.group(1)
                                
                                try:
                                    val_inr = f"{float(val_paisa) / 100:.2f}".rstrip('0').rstrip('.')
                                    
                                    # We want the highest tier
                                    if '500' in row_text and 'above' in row_text:
                                        for v_key in ['11 kV', '33 kV', '66 kV', '132 kV', '220 kV']:
                                            energy_charges[v_key] = (val_inr, page_number)
                                        ht_industrial_found = True
                                    elif not energy_charges['11 kV'][0] or float(val_inr) > float(energy_charges['11 kV'][0]):
                                        for v_key in ['11 kV', '33 kV', '66 kV', '132 kV', '220 kV']:
                                            energy_charges[v_key] = (val_inr, page_number)
                                        ht_industrial_found = True
                                except ValueError:
                                    continue


    # Fallback to Bulk HT if needed
    if not energy_charges['11 kV'][0]:
        for table in data:
            rows = table.get('rows', [])
            page_number = table.get('page_number')
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                if 'bulk' in row_text and 'ht' in row_text:
                    for key, value in row.items():
                        if value and isinstance(value, str):
                            val_match = re.search(r'(\d+)\s*paisa\s*/\s*(?:unit|kvah|kwh)', str(value).lower())
                            if val_match:
                                val_paisa = val_match.group(1)
                                val_inr = f"{float(val_paisa) / 100:.2f}".rstrip('0').rstrip('.')
                                for v_key in ['11 kV', '33 kV', '66 kV', '132 kV', '220 kV']:
                                    energy_charges[v_key] = (val_inr, page_number)
                                break

    return energy_charges


def find_fuel_surcharge(data):
    """
    Find Fuel Surcharge / FPPPA / FPPCA value.
    Keywords: Fuel Charges, Fuel Adjustment Cost, Fuel Surcharge, FPPPA, FPPCA, ECA, FPPAS
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search for Fuel Surcharge
    fs_keywords = [
        'fuel surcharge', 'fuel adjustment', 'fpppa', 'fppca', 
        'eca', 'fppas', 'fuel and power purchase', 'fuel charges'
    ]
    
    # Search in tables
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading has keywords
        if any(kw in table_heading for kw in fs_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                # Look for a numeric value in the row
                for key, value in row.items():
                    if value and isinstance(value, str):
                        # Pattern for INR/kWh (usually small decimals or zero)
                        val_match = re.search(r'(\d+\.\d+)', str(value))
                        if val_match:
                            val = val_match.group(1)
                            # Reasonable fuel surcharge range
                            if 0 <= float(val) < 5:
                                print(f"Found potential Fuel Surcharge: {val} From page {page_number}")
                                return (val, page_number)

    # Search specifically for "Cost of Fuel" or similar in ARR tables as fallback
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in fs_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        if any(kw in str(key).lower() for kw in fs_keywords) or any(kw in str(value).lower() for kw in fs_keywords):
                            val_match = re.search(r'(\d+\.\d+)', str(value))
                            if val_match:
                                val = val_match.group(1)
                                if 0 <= float(val) < 5:
                                    return (val, page_number)

    print("No direct Fuel Surcharge (INR/kWh) value found in the document")
    return (None, None)


def find_tod_charges(data):
    """
    Find TOD Charges / Time of Day charges.
    Keywords: TOD, Time of Day charges
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search for TOD
    tod_keywords = ['tod', 'time of day']
    
    # Search in tables
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading or headers have keywords
        if any(kw in table_heading for kw in tod_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                
                # Check for peak surcharge or off-peak rebate
                # Peak: look for + % or + rs
                # Off-peak: look for less or rebate or -
                
                # In Sikkim: "₹ 0.40 per KVAh less than normal tariff"
                if 'less' in row_text or 'rebate' in row_text or 'off-peak' in row_text:
                    val_match = re.search(r'(?:rs|₹)?\s*(\d+\.\d+)', row_text)
                    if val_match:
                        val = val_match.group(1)
                        print(f"Found TOD Off-Peak Rebate: {val} From page {page_number}")
                        # If only rebate is found, we might report it as a negative or special string
                        # But user wants a value. I'll report the rebate value.
                        return (f"Rebate: {val}", page_number)

    # Search for peak surcharge specifically
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if 'tod' in row_text or 'time of day' in row_text:
                if 'peak' in row_text and not ('off' in row_text):
                    val_match = re.search(r'(\d+)%', row_text)
                    if val_match:
                        return (f"+{val_match.group(1)}%", page_number)
                    val_match = re.search(r'(?:rs|₹)\s*(\d+\.\d+)', row_text)
                    if val_match:
                        return (val_match.group(1), page_number)

    print("No direct TOD Charges value found in the document")
    return (None, None)


def find_pf_rebate(data):
    """
    Find Power Factor Adjustment Rebate.
    Keywords: Power Factor, PF Rebate, PF Adjustment, P.F. Rebate
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search for Power Factor
    pf_keywords = ['power factor', 'pf rebate', 'pf adjustment', 'p.f. rebate', 'p.f. adjustment']
    
    # Search in tables
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading has keywords
        if any(kw in table_heading for kw in pf_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                # Look for a numeric value in the row
                for key, value in row.items():
                    if value and isinstance(value, str):
                        # Pattern for INR/kWh (usually small decimals or percentages)
                        val_match = re.search(r'(\d+\.\d+)', str(value))
                        if val_match:
                            val = val_match.group(1)
                            print(f"Found potential Power Factor Rebate: {val} From page {page_number}")
                            return (val, page_number)

    # Search specifically for PF in rows
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in pf_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        if any(kw in str(key).lower() for kw in pf_keywords) or any(kw in str(value).lower() for kw in pf_keywords):
                            val_match = re.search(r'(\d+\.\d+)', str(value))
                            if val_match:
                                val = val_match.group(1)
                                return (val, page_number)

    print("No direct Power Factor Adjustment Rebate value found in the document")
    return (None, None)


def find_load_factor_incentive(data):
    """
    Find Load Factor Incentive.
    Keywords: Load Factor, Load Factor Incentive
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search for Load Factor
    lf_keywords = ['load factor', 'load factor incentive', 'load factor rebate']
    
    # Search in tables
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading has keywords
        if any(kw in table_heading for kw in lf_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                # Look for a numeric value in the row
                for key, value in row.items():
                    if value and isinstance(value, str):
                        # Pattern for INR/kWh (usually small decimals or percentages)
                        val_match = re.search(r'(\d+\.\d+)', str(value))
                        if val_match:
                            val = val_match.group(1)
                            print(f"Found potential Load Factor Incentive: {val} From page {page_number}")
                            return (val, page_number)

    # Search specifically for LF in rows
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in lf_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        if any(kw in str(key).lower() for kw in lf_keywords) or any(kw in str(value).lower() for kw in lf_keywords):
                            val_match = re.search(r'(\d+\.\d+)', str(value))
                            if val_match:
                                val = val_match.group(1)
                                return (val, page_number)

    print("No direct Load Factor Incentive value found in the document")
    return (None, None)


def find_grid_support_charges(data):
    """
    Find Grid Support / Parallel Operation Charges.
    Keywords: Grid Support, Parallel Operation
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search
    gs_keywords = ['grid support', 'parallel operation']
    
    # Search in tables
    for table in data:
        table_heading = table.get('table_heading', '').lower()
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        
        # Check if table heading has keywords
        if any(kw in table_heading for kw in gs_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                # Look for a numeric value in the row
                for key, value in row.items():
                    if value and isinstance(value, str):
                        # Pattern for INR/kWh
                        val_match = re.search(r'(\d+\.\d+)', str(value))
                        if val_match:
                            val = val_match.group(1)
                            print(f"Found potential Grid Support Charge: {val} From page {page_number}")
                            return (val, page_number)

    # Search specifically in rows
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in gs_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        if any(kw in str(key).lower() for kw in gs_keywords) or any(kw in str(value).lower() for kw in gs_keywords):
                            val_match = re.search(r'(\d+\.\d+)', str(value))
                            if val_match:
                                val = val_match.group(1)
                                return (val, page_number)

    print("No direct Grid Support / Parallel Operation Charge value found in the document")
    return (None, None)


def find_voltage_rebates(data):
    """
    Find Voltage specific rebates (33/66 kV and 132 kV+).
    Keywords: Voltage Rebate, 33 kV, 66 kV, 132 kV, EHT rebate, High Tension rebate
    
    Units: INR/kWh
    
    Returns dict {voltage_level: (value, page_number)}
    """
    rebates = {
        '33/66 kV': (None, None),
        '132 kV and above': (None, None)
    }
    
    # Keywords to search
    voltage_keywords = ['voltage rebate', 'supply at', 'kV rebate', 'EHT rebate', 'higher voltage']
    
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        table_heading = table.get('table_heading', '').lower()
        
        # Check if table heading or row matches voltage levels and rebate
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text.lower() or kw in table_heading for kw in voltage_keywords):
                # Search for 33/66 kV
                if '33' in row_text or '66' in row_text:
                    val_match = re.search(r'(\d+\.\d+)', row_text)
                    if val_match:
                        rebates['33/66 kV'] = (val_match.group(1), page_number)
                
                # Search for 132 kV
                if '132' in row_text:
                    val_match = re.search(r'(\d+\.\d+)', row_text)
                    if val_match:
                        rebates['132 kV and above'] = (val_match.group(1), page_number)

    return rebates


def find_bulk_consumption_rebate(data):
    """
    Find Bulk Consumption Rebate.
    Keywords: Bulk Consumption, Bulk Rebate
    
    Units: INR/kWh
    
    Returns tuple (value, page_number) if found, else (None, None).
    """
    # Keywords to search
    bulk_keywords = ['bulk consumption', 'bulk rebate', 'bulk supply rebate']
    
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        table_heading = table.get('table_heading', '').lower()
        
        # Check if table heading has keywords
        if any(kw in table_heading for kw in bulk_keywords):
            for row in rows:
                row_text = ' '.join(str(v).lower() for v in row.values() if v)
                val_match = re.search(r'(\d+\.\d+)', row_text)
                if val_match:
                    val = val_match.group(1)
                    print(f"Found potential Bulk Consumption Rebate: {val} From page {page_number}")
                    return (val, page_number)

    # Search specifically in rows
    for table in data:
        rows = table.get('rows', [])
        page_number = table.get('page_number')
        for row in rows:
            row_text = ' '.join(str(v).lower() for v in row.values() if v)
            if any(kw in row_text for kw in bulk_keywords):
                for key, value in row.items():
                    if value and isinstance(value, str):
                        if any(kw in str(key).lower() for kw in bulk_keywords) or any(kw in str(value).lower() for kw in bulk_keywords):
                            val_match = re.search(r'(\d+\.\d+)', str(value))
                            if val_match:
                                val = val_match.group(1)
                                return (val, page_number)

    print("No direct Bulk Consumption Rebate value found in the document")
    return (None, None)


def update_excel():










    """Update the Excel file with extracted data"""
    print("Starting Excel update for Sikkim...")

    
    # Load JSONL data
    data = load_jsonl_data()
    if not data:
        print("No data found in extraction folder!")
        return
    
    print(f"Loaded {len(data)} tables from JSONL files")
    
    # Find InSTS Loss value
    insts_loss_value, insts_loss_page = find_insts_loss(data)
    print(f"Found InSTS Loss: {insts_loss_value} from page {insts_loss_page}")
    
    # Find Wheeling Loss values for each voltage level
    wheeling_losses = find_wheeling_losses(data)
    print(f"Wheeling Losses found: {wheeling_losses}")
    
    # Load the Excel workbook
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    
    # Find column indices based on headers
    insts_loss_col_idx = 5  # Default
    discom_col_idx = 3  # Default
    state_col_idx = 1  # Default
    
    # Wheeling Loss column indices
    wheeling_loss_cols = {
        '11 kV': -1,
        '33 kV': -1,
        '66 kV': -1,
        '132 kV': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            
            # Find InSTS Loss column
            # Keywords: Intra-State Transmission System Loss, STU Loss, STU Transmission Loss, Transmission Loss
            if any(kw in header_lower for kw in ['intra-state transmission system loss', 'stu loss', 'stu transmission loss', 'transmission loss', 'insts loss']):
                if 'charges' not in header_lower and 'wheeling' not in header_lower:
                    insts_loss_col_idx = col
            
            # Find DISCOM column
            if 'discom' in header_lower:
                discom_col_idx = col
            
            # Find State column
            if 'state' in header_lower:
                state_col_idx = col
            
            # Find Wheeling Loss columns for each voltage
            if 'wheeling loss' in header_lower or 'wl' in header_lower:
                if '11' in header_lower:
                    wheeling_loss_cols['11 kV'] = col
                elif '33' in header_lower:
                    wheeling_loss_cols['33 kV'] = col
                elif '66' in header_lower:
                    wheeling_loss_cols['66 kV'] = col
                elif '132' in header_lower:
                    wheeling_loss_cols['132 kV'] = col
    
    print(f"Column indices - State: {state_col_idx}, DISCOM: {discom_col_idx}, InSTS Loss: {insts_loss_col_idx}")
    print(f"Wheeling Loss columns: {wheeling_loss_cols}")
    
    # Row 3 is where data starts (rows 1-2 are headers)
    row_idx = 3
    
    # Set the State name
    ws.cell(row=row_idx, column=state_col_idx, value="Sikkim")
    
    # Set the DISCOM name (Sikkim has a single utility - Energy & Power Department)
    ws.cell(row=row_idx, column=discom_col_idx, value="E&PDS")
    
    # Update InSTS Loss
    if insts_loss_value:
        formatted_val = format_with_page(insts_loss_value, insts_loss_page)
        ws.cell(row=row_idx, column=insts_loss_col_idx, value=formatted_val)
        print(f"Updated row {row_idx} (InSTS Loss) with {formatted_val}")
    else:
        ws.cell(row=row_idx, column=insts_loss_col_idx, value="NA")
        print(f"Updated row {row_idx} (InSTS Loss) with NA")


    
    # Update Wheeling Loss for each voltage level
    for voltage, col_idx in wheeling_loss_cols.items():
        if col_idx != -1:
            wl_value, wl_page = wheeling_losses.get(voltage, (None, None))
            if wl_value:
                formatted_val = format_with_page(wl_value, wl_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Wheeling Loss {voltage}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Wheeling Loss {voltage}) with NA")
    
    # Find and update InSTS Charges
    insts_charges_value, insts_charges_page = find_insts_charges(data)
    print(f"Found InSTS Charges: {insts_charges_value} from page {insts_charges_page}")
    
    # Find InSTS Charges column
    insts_charges_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: InSTS Charges, Intra-State Transmission System Charges, STU Charges
            if any(kw in header_lower for kw in ['insts charge', 'in sts charge', 'stu charge', 'transmission charge']):
                if 'wheeling' not in header_lower:  # Exclude wheeling charges
                    insts_charges_col_idx = col
                    break
    
    print(f"InSTS Charges column index: {insts_charges_col_idx}")
    
    if insts_charges_col_idx != -1:
        if insts_charges_value:
            formatted_val = format_with_page(insts_charges_value, insts_charges_page)
            ws.cell(row=row_idx, column=insts_charges_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (InSTS Charges) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=insts_charges_col_idx, value="NA")
            print(f"Updated row {row_idx} (InSTS Charges) with NA")
    
    # Find and update Wheeling Charges for each voltage level
    wheeling_charges = find_wheeling_charges(data)
    print(f"Wheeling Charges found: {wheeling_charges}")
    
    # Find Wheeling Charges columns for each voltage
    wheeling_charges_cols = {
        '11 kV': -1,
        '33 kV': -1,
        '66 kV': -1,
        '132 kV': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Wheeling Charges, Discom Charges, Distribution Charges, Voltage Wise Charges
            if any(kw in header_lower for kw in ['wheeling charge', 'discom charge', 'distribution charge', 'voltage wise charge']):
                if '11' in header_lower:
                    wheeling_charges_cols['11 kV'] = col
                elif '33' in header_lower:
                    wheeling_charges_cols['33 kV'] = col
                elif '66' in header_lower:
                    wheeling_charges_cols['66 kV'] = col
                elif '132' in header_lower:
                    wheeling_charges_cols['132 kV'] = col
    
    print(f"Wheeling Charges columns: {wheeling_charges_cols}")
    
    # Update Wheeling Charges for each voltage level
    for voltage, col_idx in wheeling_charges_cols.items():
        if col_idx != -1:
            wc_value, wc_page = wheeling_charges.get(voltage, (None, None))
            if wc_value:
                formatted_val = format_with_page(wc_value, wc_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Wheeling Charges {voltage}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Wheeling Charges {voltage}) with NA")
    
    # Find and update Cross Subsidy Surcharge for each voltage level
    cross_subsidy_charges = find_cross_subsidy_charges(data)
    print(f"Cross Subsidy Surcharges found: {cross_subsidy_charges}")
    
    # Find Cross Subsidy Surcharge columns for each voltage
    css_cols = {
        '11 kV': -1,
        '33 kV': -1,
        '66 kV': -1,
        '132 kV': -1,
        '220 kV': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Cross Subsidy, Surcharge, CSS Charges, Cross Subsidy Surcharge
            if any(kw in header_lower for kw in ['cross subsidy', 'surcharge', 'css']):
                if '11' in header_lower:
                    css_cols['11 kV'] = col
                elif '33' in header_lower:
                    css_cols['33 kV'] = col
                elif '66' in header_lower:
                    css_cols['66 kV'] = col
                elif '132' in header_lower:
                    css_cols['132 kV'] = col
                elif '220' in header_lower:
                    css_cols['220 kV'] = col
    
    print(f"Cross Subsidy Surcharge columns: {css_cols}")
    
    # Update Cross Subsidy Surcharge for each voltage level
    for voltage, col_idx in css_cols.items():
        if col_idx != -1:
            css_value, css_page = cross_subsidy_charges.get(voltage, (None, None))
            if css_value:
                formatted_val = format_with_page(css_value, css_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Cross Subsidy Surcharge {voltage}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Cross Subsidy Surcharge {voltage}) with NA")
    
    # Find and update Additional Surcharge
    as_value, as_page = find_additional_surcharge(data)
    print(f"Found Additional Surcharge: {as_value} from page {as_page}")
    
    # Find Additional Surcharge column
    as_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            if 'additional surcharge' in header_lower:
                as_col_idx = col
                break
    
    print(f"Additional Surcharge column index: {as_col_idx}")
    
    if as_col_idx != -1:
        if as_value:
            formatted_val = format_with_page(as_value, as_page)
            ws.cell(row=row_idx, column=as_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (Additional Surcharge) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=as_col_idx, value="NA")
            print(f"Updated row {row_idx} (Additional Surcharge) with NA")

    
    # Find and update Fixed Charges for each voltage level
    fixed_charges = find_fixed_charges(data)
    print(f"Fixed Charges found: {fixed_charges}")
    
    # Find Fixed Charge columns for each voltage
    fc_cols = {
        '11 kV': -1,
        '33 kV': -1,
        '66 kV': -1,
        '132 kV': -1,
        '220 kV': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Fixed Charges, Demand Charges
            if any(kw in header_lower for kw in ['fixed charge', 'demand charge']):
                if '11' in header_lower:
                    fc_cols['11 kV'] = col
                elif '33' in header_lower:
                    fc_cols['33 kV'] = col
                elif '66' in header_lower:
                    fc_cols['66 kV'] = col
                elif '132' in header_lower:
                    fc_cols['132 kV'] = col
                elif '220' in header_lower:
                    fc_cols['220 kV'] = col
    
    print(f"Fixed Charge columns: {fc_cols}")
    
    # Update Fixed Charges for each voltage level
    for voltage, col_idx in fc_cols.items():
        if col_idx != -1:
            fc_value, fc_page = fixed_charges.get(voltage, (None, None))
            if fc_value:
                formatted_val = format_with_page(fc_value, fc_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Fixed Charge {voltage}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Fixed Charge {voltage}) with NA")
    
    # Find and update Energy Charges for each voltage level
    energy_charges = find_energy_charges(data)
    print(f"Energy Charges found: {energy_charges}")
    
    # Find Energy Charge columns for each voltage
    ec_cols = {
        '11 kV': -1,
        '33 kV': -1,
        '66 kV': -1,
        '132 kV': -1,
        '220 kV': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Energy Charges, Variable Charges
            if any(kw in header_lower for kw in ['energy charge', 'variable charge']):
                if '11' in header_lower:
                    ec_cols['11 kV'] = col
                elif '33' in header_lower:
                    ec_cols['33 kV'] = col
                elif '66' in header_lower:
                    ec_cols['66 kV'] = col
                elif '132' in header_lower:
                    ec_cols['132 kV'] = col
                elif '220' in header_lower:
                    ec_cols['220 kV'] = col
    
    print(f"Energy Charge columns: {ec_cols}")
    
    # Update Energy Charges for each voltage level
    for voltage, col_idx in ec_cols.items():
        if col_idx != -1:
            ec_value, ec_page = energy_charges.get(voltage, (None, None))
            if ec_value:
                formatted_val = format_with_page(ec_value, ec_page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} (Energy Charge {voltage}) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} (Energy Charge {voltage}) with NA")
    
    # Find and update Fuel Surcharge
    fs_value, fs_page = find_fuel_surcharge(data)
    print(f"Found Fuel Surcharge: {fs_value} from page {fs_page}")
    
    # Find Fuel Surcharge column
    fs_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Fuel Charges, Fuel Adjustment Cost, Fuel Surcharge, FPPPA, FPPCA, ECA, FPPAS
            if any(kw in header_lower for kw in ['fuel surcharge', 'fuel adjustment', 'fpppa', 'fppca', 'eca', 'fppas', 'fuel charges']):
                fs_col_idx = col
                break
    
    print(f"Fuel Surcharge column index: {fs_col_idx}")
    
    if fs_col_idx != -1:
        if fs_value:
            formatted_val = format_with_page(fs_value, fs_page)
            ws.cell(row=row_idx, column=fs_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (Fuel Surcharge) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=fs_col_idx, value="NA")
            print(f"Updated row {row_idx} (Fuel Surcharge) with NA")

    
    # Find and update TOD Charges
    tod_value, tod_page = find_tod_charges(data)
    print(f"Found TOD Charges: {tod_value} from page {tod_page}")
    
    # Find TOD Charges column
    tod_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: TOD, Time of Day charges
            if any(kw in header_lower for kw in ['tod', 'time of day']):
                tod_col_idx = col
                break
    
    print(f"TOD Charges column index: {tod_col_idx}")
    
    if tod_col_idx != -1:
        if tod_value:
            formatted_val = format_with_page(tod_value, tod_page)
            ws.cell(row=row_idx, column=tod_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (TOD Charges) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=tod_col_idx, value="NA")
            print(f"Updated row {row_idx} (TOD Charges) with NA")
    
    # Find and update Power Factor Adjustment Rebate
    pf_value, pf_page = find_pf_rebate(data)
    print(f"Found PF Rebate: {pf_value} from page {pf_page}")
    
    # Find PF Rebate column
    pf_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Power Factor, PF Rebate, PF Adjustment
            if any(kw in header_lower for kw in ['power factor', 'pf rebate', 'pf adjustment', 'p.f. rebate']):
                pf_col_idx = col
                break
    
    print(f"PF Rebate column index: {pf_col_idx}")
    
    if pf_col_idx != -1:
        if pf_value:
            formatted_val = format_with_page(pf_value, pf_page)
            ws.cell(row=row_idx, column=pf_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (PF Rebate) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=pf_col_idx, value="NA")
            print(f"Updated row {row_idx} (PF Rebate) with NA")
    
    # Find and update Load Factor Incentive
    lf_value, lf_page = find_load_factor_incentive(data)
    print(f"Found Load Factor Incentive: {lf_value} from page {lf_page}")
    
    # Find Load Factor Incentive column
    lf_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Load Factor, Load Factor Incentive
            if any(kw in header_lower for kw in ['load factor']):
                lf_col_idx = col
                break
    
    print(f"Load Factor Incentive column index: {lf_col_idx}")
    
    if lf_col_idx != -1:
        if lf_value:
            formatted_val = format_with_page(lf_value, lf_page)
            ws.cell(row=row_idx, column=lf_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (Load Factor Incentive) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=lf_col_idx, value="NA")
            print(f"Updated row {row_idx} (Load Factor Incentive) with NA")
    
    # Find and update Grid Support / Parallel Operation Charges
    gs_value, gs_page = find_grid_support_charges(data)
    print(f"Found Grid Support Charge: {gs_value} from page {gs_page}")
    
    # Find Grid Support column
    gs_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Grid Support, Parallel Operation
            if any(kw in header_lower for kw in ['grid support', 'parallel operation']):
                gs_col_idx = col
                break
    
    print(f"Grid Support column index: {gs_col_idx}")
    
    if gs_col_idx != -1:
        if gs_value:
            formatted_val = format_with_page(gs_value, gs_page)
            ws.cell(row=row_idx, column=gs_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (Grid Support Charge) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=gs_col_idx, value="NA")
            print(f"Updated row {row_idx} (Grid Support Charge) with NA")
    
    # Find and update HT,EHV Rebates

    voltage_rebates = find_voltage_rebates(data)
    print(f"Voltage Rebates found: {voltage_rebates}")
    
    # Find HT,EHV Rebate columns
    v_rebate_cols = {
        '33/66 kV': -1,
        '132 kV and above': -1
    }
    
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: HT,EHV Rebate, 33/66, 132
            if 'ht' in header_lower and 'ehv' in header_lower and 'rebate' in header_lower:
                if '33' in header_lower or '66' in header_lower:
                    v_rebate_cols['33/66 kV'] = col
                elif '132' in header_lower:
                    v_rebate_cols['132 kV and above'] = col
    
    print(f"Voltage Rebate columns: {v_rebate_cols}")
    
    # Update Voltage Rebates
    for level, col_idx in v_rebate_cols.items():
        if col_idx != -1:
            val, page = voltage_rebates.get(level, (None, None))
            if val:
                formatted_val = format_with_page(val, page)
                ws.cell(row=row_idx, column=col_idx, value=formatted_val)
                print(f"Updated row {row_idx} ({level} Rebate) with {formatted_val}")
            else:
                ws.cell(row=row_idx, column=col_idx, value="NA")
                print(f"Updated row {row_idx} ({level} Rebate) with NA")
    
    # Find and update Bulk Consumption Rebate
    bulk_rebate_value, bulk_rebate_page = find_bulk_consumption_rebate(data)
    print(f"Found Bulk Consumption Rebate: {bulk_rebate_value} from page {bulk_rebate_page}")
    
    # Find Bulk Consumption Rebate column
    bulk_rebate_col_idx = -1
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header:
            header_lower = str(header).lower().strip()
            # Keywords: Bulk Consumption Rebate
            if any(kw in header_lower for kw in ['bulk consumption rebate']):
                bulk_rebate_col_idx = col
                break
    
    print(f"Bulk Consumption Rebate column index: {bulk_rebate_col_idx}")
    
    if bulk_rebate_col_idx != -1:
        if bulk_rebate_value:
            formatted_val = format_with_page(bulk_rebate_value, bulk_rebate_page)
            ws.cell(row=row_idx, column=bulk_rebate_col_idx, value=formatted_val)
            print(f"Updated row {row_idx} (Bulk Consumption Rebate) with {formatted_val}")
        else:
            ws.cell(row=row_idx, column=bulk_rebate_col_idx, value="NA")
            print(f"Updated row {row_idx} (Bulk Consumption Rebate) with NA")
    
    wb.save(EXCEL_PATH)










    print("Excel updated successfully!")

if __name__ == "__main__":
    update_excel()

