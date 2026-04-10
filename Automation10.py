import os
import time
import requests
import urllib3
import glob
import shutil
import hashlib
import tempfile
import re
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from dotenv import load_dotenv

try:
    import fitz
except ImportError:
    fitz = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

load_dotenv()

# Disable SSL warnings globally for this automation
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---------- CONFIGURATION ----------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOADS_ROOT = os.path.join(BASE_DIR, "Downloads")


def get_state_download_path(state_name):
    """Creates and returns a specific path for the state in the Download folder"""
    path = os.path.join(DOWNLOADS_ROOT, state_name)
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)
    return path

def clean_garbage_files(folder):
    """Deletes all non-PDF files from the folder to keep it clean"""
    print(f"Cleaning up non-PDF files in {folder}...")
    for file_path in glob.glob(os.path.join(folder, "*")):
        # Keep everything that IS a PDF. Delete everything else.
        if not file_path.lower().endswith(".pdf"):
            try:
                os.remove(file_path)
                print(f"Deleted garbage file: {os.path.basename(file_path)}")
            except Exception as e:
                print(f"Could not delete {file_path}: {e}")

def setup_driver(view_browser=True, download_path=None):
    """Initialize Chrome driver with optional visibility and download handling"""
    options = Options()
    if not view_browser:
        options.add_argument("--headless=new") 
    
    options.add_argument("--start-maximized")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--log-level=3")
    options.add_argument("--ignore-certificate-errors")
    options.add_argument("--ignore-ssl-errors")
    
    # Preferences for handling downloads and PDFs
    prefs = {
        "profile.default_content_settings.popups": 0,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
        "plugins.always_open_pdf_externally": True  # Force PDF download instead of browser view
    }
    if download_path:
        prefs["download.default_directory"] = download_path
        
    options.add_experimental_option("prefs", prefs)
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    
    # Enable download behavior in headless mode
    if not view_browser and download_path:
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {
            "behavior": "allow",
            "downloadPath": download_path
        })
        
    return driver

def is_pdf(url):
    """Check if the URL likely points to a PDF by inspecting headers without downloading the body"""
    try:
        response = requests.head(url, verify=False, allow_redirects=True, timeout=10)
        content_type = response.headers.get('Content-Type', '').lower()
        if 'application/pdf' in content_type:
            return True
        # Sometimes HEAD is not supported or returns wrong info, try a partial GET
        if response.status_code != 200:
             response = requests.get(url, stream=True, verify=False, timeout=10)
             content_type = response.headers.get('Content-Type', '').lower()
             return 'application/pdf' in content_type
    except:
        pass
    return url.lower().endswith('.pdf') or ".pdf" in url.lower()

def get_file_hash(filepath):
    """Calculate MD5 hash of a file to compare content"""
    hash_md5 = hashlib.md5()
    try:
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    except Exception as e:
        print(f"Error calculating hash for {filepath}: {e}")
        return None

def download_file(url, folder, filename=None):
    """Download file using requests and return True if successful.
    If the file already exists and has the same content, skip the download."""
    if not filename:
        filename = url.split("/")[-1]
        if '?' in filename: filename = filename.split('?')[0]
    
    # Ensure filename ends with .pdf
    if not filename.lower().endswith(".pdf"):
        filename += ".pdf"
        
    filepath = os.path.join(folder, filename)
    existing_hash = None
    
    # Check if file already exists and get its hash
    if os.path.exists(filepath):
        existing_hash = get_file_hash(filepath)
        print(f"Existing file found: {filename} (hash: {existing_hash[:8]}...)")
    
    print(f"Downloading {filename} via requests...")
    
    try:
        response = requests.get(url, stream=True, verify=False, timeout=60)
        if response.status_code == 200:
            content_type = response.headers.get('Content-Type', '').lower()
            if 'application/pdf' not in content_type and not filename.lower().endswith(".pdf"):
                print(f"Aborting: Content-Type is {content_type}, not a PDF.")
                return False
            
            # Download to a temporary file first to compare
            temp_fd, temp_path = tempfile.mkstemp(suffix='.pdf')
            try:
                with os.fdopen(temp_fd, 'wb') as f:
                    for chunk in response.iter_content(chunk_size=8192):
                        f.write(chunk)
                
                new_hash = get_file_hash(temp_path)
                
                # Compare hashes if existing file exists
                if existing_hash and existing_hash == new_hash:
                    print(f"PDF unchanged - keeping existing file: {filename}")
                    os.remove(temp_path)  # Clean up temp file
                    return True  # Return True since the file exists and is correct
                
                # If different or new, move temp file to final location
                if existing_hash:
                    print(f"PDF changed - replacing with new version (new hash: {new_hash[:8]}...)")
                    os.remove(filepath)  # Remove old file
                else:
                    print(f"New PDF downloaded (hash: {new_hash[:8]}...)")
                
                shutil.move(temp_path, filepath)
                print(f"File saved to {filepath}")
                return True
                
            except Exception as e:
                # Clean up temp file on error
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                raise e
        else:
            print(f"Failed to download. Status code: {response.status_code}")
            return False
    except Exception as e:
        print(f"Download error: {e}")
        return False

def process_andhra_pradesh(view_browser=True):
    state_name = "Andhra Pradesh"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
    
    success_count = 0
    try:
        print(f"[{state_name}] Navigating to APERC website...")
        driver.get("https://aperc.gov.in/")
        
        # Hover Tariff Orders -> Current year orders
        try:
            time.sleep(2)
            menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//a[contains(text(), 'Tariff Orders')]")))
            ActionChains(driver).move_to_element(menu).perform()
            time.sleep(1)
            sub = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Current year orders')]")))
            sub.click()
        except Exception as menu_err:
            print(f"[{state_name}] Menu navigation failed, navigating directly...")
            driver.get("https://aperc.gov.in/page/Tariff_Orders/Current_year_orders")
            
        wait.until(EC.presence_of_element_located((By.XPATH, "//table//tr")))
        time.sleep(2)
        
        rows = driver.find_elements(By.XPATH, "//table//tr")
        print(f"[{state_name}] Found {len(rows)} rows.")
        
        candidates_rst = []   # For Retail Supply & CSS
        candidates_trans = [] # For Transmission
        
        for row in rows:
            text = row.get_attribute("textContent").strip().upper()
            if "PETITION" in text or "CORRIGENDUM" in text:
                continue
            
            # --- Type 1: Retail Supply & CSS ---
            if "RETAIL SUPPLY TARIFFS" in text and "CROSS SUBSIDY SURCHARGE" in text:
                links = row.find_elements(By.TAG_NAME, "a")
                for link in links:
                    href = link.get_attribute("href")
                    if href and href.lower().endswith(".pdf"):
                        year_match = re.search(r'FY\s*(\d{4}-\d{2,4})', text)
                        year_val = year_match.group(1) if year_match else "0000"
                        candidates_rst.append({"url": href, "year": year_val})
                        break
            
            # --- Type 2: Transmission Tariff Order (Improved) ---
            # Priority A: Interim/Specific Current Period Orders
            # Priority B: Multi-Year Principal Orders
            # Priority C: True-down/Settlement Orders
            is_trans = "TRANSMISSION TARIFF" in text
            if is_trans:
                links = row.find_elements(By.TAG_NAME, "a")
                for link in links:
                    href = link.get_attribute("href")
                    if href and href.lower().endswith(".pdf"):
                        year_match = re.search(r'(FY\d{4}-\d{2}.*?FY\d{4}-\d{2})|(FY\d{4}-\d{2})|(\d{2}\.\d{2}\.\d{4})', text)
                        year_val = year_match.group(0).replace(" ", "").replace(".", "_") if year_match else "Latest"
                        
                        # Calculate Priority
                        if "INTERIM" in text or "PROCEEDINGS" in text:
                            prio = "A" # Most specific/accurate annual adjustment
                        elif "ORDER" in text and "2024-25" in text:
                            prio = "B" # Base MYT Order
                        else:
                            prio = "C" # True-down or other
                            
                        candidates_trans.append({"url": href, "year": year_val, "prio": prio})
                        break
        
        # Download Latest RST
        if candidates_rst:
            candidates_rst.sort(key=lambda x: x['year'], reverse=True)
            latest = candidates_rst[0]
            filename = f"Andhra_Pradesh_Retail_Tariff_CSS_{latest['year'].replace('-', '_')}.pdf"
            print(f"[{state_name}] Downloading RST: {filename}")
            if download_file(latest['url'], download_path, filename=filename):
                success_count += 1
                
        # Download Latest Transmission
        if candidates_trans:
            # Sort by year descending and then by priority (Order 'A' before True-down 'B')
            candidates_trans.sort(key=lambda x: (x['year'], x['prio'] == 'B'), reverse=True)
            # Actually, reverse=True makes 'year' desc, but False for 'prio' would make A come before B.
            # Let's be explicit with a multi-key sort
            candidates_trans.sort(key=lambda x: x['year'], reverse=True)
            # Find the best entry among the top year group
            top_year = candidates_trans[0]['year']
            best_candidates = [c for c in candidates_trans if c['year'] == top_year]
            best_candidates.sort(key=lambda x: x['prio']) # A is best
            latest = best_candidates[0]
            # Sanitize year string for filename
            clean_year = re.sub(r'[^A-Z0-9]', '_', latest['year'])
            filename = f"Andhra_Pradesh_Transmission_Tariff_{clean_year}.pdf"
            print(f"[{state_name}] Downloading Transmission: {filename}")
            if download_file(latest['url'], download_path, filename=filename):
                success_count += 1

    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

def process_bihar(view_browser=True):
    state_name = "Bihar"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
    
    success = False
    try:
        print(f"[{state_name}] Navigating to BERC website...")
        # Direct navigation based on analysis
        driver.get("https://berc.co.in/orders/tariff/distribution/sbpdcl")
        
        # Get all rows in the main table
        rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//table//tr[td]")))
        
        candidates = []
        for row in rows:
            text = row.text.upper()
            
            # Exclude specifics
            if any(k in text for k in ["PETITION", "CORRIGENDUM", "PRESS RELEASE", "CHART"]):
                continue
            
            # Target keywords
            if "TARIFF ORDER" in text and "DISCOMS" in text and "NBPDCL" in text and "SBPDCL" in text:
                try:
                    link_element = row.find_element(By.TAG_NAME, "a")
                    detail_url = link_element.get_attribute("href")
                    # Extract year
                    year_match = re.search(r'FY\s*20\d{2}-\d{2}', text)
                    year_val = year_match.group(0).replace(" ", "_").replace("-", "_") if year_match else "Latest"
                    candidates.append({"url": detail_url, "year": year_val, "name": row.text})
                except: continue
        
        if candidates:
            # Picking the first one as they are usually sorted descending
            best = candidates[0]
            print(f"[{state_name}] Found best entry: {best['name'][:80]}...")
            driver.get(best['url'])
            time.sleep(3)
            
            # Details page: Find the actual PDF
            pdf_links = driver.find_elements(By.XPATH, "//a[contains(@href, '.pdf')]")
            if not pdf_links:
                pdf_links = driver.find_elements(By.XPATH, "//embed[contains(@src, '.pdf')]") + \
                            driver.find_elements(By.XPATH, "//iframe[contains(@src, '.pdf')]")
            
            final_pdf_url = None
            for link in pdf_links:
                url = link.get_attribute("href") or link.get_attribute("src")
                if not url: continue
                # Basic cleaning
                if "viewer.html" in url and "file=" in url:
                    try:
                        from urllib.parse import unquote
                        url = unquote(url.split("file=")[1].split("&")[0])
                    except: pass
                
                url_lower = url.lower()
                # Ensure it's the order, not a summary/chart
                if "order" in url_lower and not any(k in url_lower for k in ["chart", "summary", "press"]):
                    final_pdf_url = url
                    break
                elif "order" in url_lower:
                    final_pdf_url = url
            
            if final_pdf_url:
                filename = f"Bihar_Tariff_Order_{best['year']}.pdf"
                success = download_file(final_pdf_url, download_path, filename=filename)
            else:
                print(f"[{state_name}] PDF link not found on details page.")
                 
        else:
            print(f"[{state_name}] No matching row found in main list.")

    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success

def process_chhattisgarh(view_browser=True):
    state_name = "Chhattisgarh"
    download_path = get_state_download_path(state_name)
    success = False
    
    # Chhattisgarh website is notoriously slow and unstable. 
    # Try direct HTTP extraction first as it's more resilient than Selenium.
    try:
        print(f"[{state_name}] Attempting direct HTTP extraction for resilience...")
        url = "https://cserc.gov.in/Welcome/show_tariff_orders"
        response = requests.get(url, verify=False, timeout=30)
        if response.status_code == 200:
            html = response.text
            # Look for latest CSPDCL Tariff Order (e.g., FY 2025-26)
            # Pattern matches FY and the relative upload path
            matches = re.finditer(r'CSPDCL for FY (20\d{2}-\d{2}).*?(upload/.*?\.pdf)', html, re.S | re.I)
            
            candidates = []
            for m in matches:
                fy = m.group(1)
                pdf_rel = m.group(2).replace("./", "") # Fix weird './' in path
                pdf_url = f"https://cserc.gov.in/{pdf_rel}"
                candidates.append({"fy": fy, "url": pdf_url})
            
            if candidates:
                # Sort by FY descending
                candidates.sort(key=lambda x: x["fy"], reverse=True)
                latest = candidates[0]
                print(f"[{state_name}] Found latest order via HTTP ({latest['fy']}): {latest['url']}")
                if download_file(latest['url'], download_path, filename=f"Chhattisgarh_CSPDCL_Tariff_Order_{latest['fy'].replace('-', '_')}.pdf"):
                    return True

    except Exception as e:
        print(f"[{state_name}] Direct extraction failed: {e}. Falling back to Selenium...")

    # Selenium Fallback
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 30)
    try:
        print(f"[{state_name}] Navigating to CSERC Tariff Orders...")
        driver.set_page_load_timeout(60)
        try:
            driver.get("https://cserc.gov.in/Welcome/show_tariff_orders")
        except:
            print(f"[{state_name}] Page load timed out, attempting to parse DOM...")

        # Find rows
        rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//table//tr[td]")))
        
        target_info = None
        max_year = ""
        
        for row in rows:
            text = row.text.upper()
            if "CSPDCL" in text and "TARIFF ORDER" in text and "PETITION" not in text and "CORRIGENDUM" not in text:
                # Extract FY
                fy_match = re.search(r'20\d{2}-\d{2}', text)
                fy = fy_match.group(0) if fy_match else "0000-00"
                
                if fy >= max_year:
                    try:
                        links = row.find_elements(By.TAG_NAME, "a")
                        for link in links:
                            href = link.get_attribute("href")
                            if href and ".pdf" in href.lower():
                                target_info = {"url": href, "fy": fy}
                                max_year = fy
                                break
                    except: continue
                    
        if target_info:
            print(f"[{state_name}] Found latest order via Selenium ({target_info['fy']})")
            success = download_file(target_info['url'], download_path, filename=f"Chhattisgarh_CSPDCL_Tariff_Order_{target_info['fy'].replace('-', '_')}.pdf")
            
    except Exception as e:
        print(f"[{state_name}] Selenium Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success

def process_maharashtra(view_browser=True):
    state_name = "Maharashtra"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 30)
    
    success_count = 0
    try:
        # Step 1: Open Home website
        print(f"[{state_name}] Navigating to MERC home page: https://merc.gov.in/")
        driver.get("https://merc.gov.in/")
        
        # Step 2: Navigate through the menu: Electricity Tariff/FAC -> Distribution
        try:
            # First level: Electricity Tariff/FAC
            tariff_fac_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'electricity-tariff-and-fac')]")))
            print(f"[{state_name}] Clicking 'Electricity Tariff/FAC'...")
            tariff_fac_link.click()
            
            # Second level: Distribution
            distribution_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'electric/distribution')]")))
            print(f"[{state_name}] Selecting 'Distribution'...")
            distribution_link.click()
        except Exception as e:
            print(f"[{state_name}] Menu navigation failed ({e}), navigating directly to Distribution...")
            driver.get("https://merc.gov.in/electric/distribution/")

        time.sleep(3)
        
        # Step 3: Collect all available PDF links listed under Distribution
        try:
            rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//table//tr[td]")))
            print(f"[{state_name}] Found {len(rows)} table rows.")
        except:
            print(f"[{state_name}] ERROR: Could not find distribution table.")
            return False

        # Entity configuration with exact keywords
        entities = [
            {"name": "Adani", "keywords": ["ADANI ELECTRICITY MUMBAI LIMITED", "AEML"], "filename": "Maharashtra_Adani_Tariff.pdf", "msedcl": False, "exclude": ["SEEPZ"]},
            {"name": "Tata Power", "keywords": ["THE TATA POWER COMPANY LTD"], "filename": "Maharashtra_Tata_Tariff.pdf", "msedcl": False},
            {"name": "BEST", "keywords": ["BEST UNDERTAKING"], "filename": "Maharashtra_BEST_Tariff.pdf", "msedcl": False},
            {"name": "MSEDCL", "keywords": ["MAHARASHTRA STATE ELECTRICITY DISTRIBUTION", "MSEDCL"], "msedcl": True}
        ]
        
        ignore_keywords = ["PETITION", "CORRIGENDUM", "DRAFT", "PUBLIC NOTICE"]
        
        # Candidate selection based on keywords and dynamic year
        candidates = {}
        for row in rows:
            text = row.get_attribute("textContent").upper()
            
            # Ignore specific keywords in row text
            if any(k in text for k in ignore_keywords): continue
            
            for ent in entities:
                if "exclude" in ent and any(ex.upper() in text for ex in ent["exclude"]): continue
                
                if any(kw in text for kw in ent["keywords"]):
                    try:
                        # Find download links in this row
                        links = row.find_elements(By.TAG_NAME, "a")
                        href = None
                        for l in links:
                            html = l.get_attribute("innerHTML")
                            if "fa-download" in html or "down-icon" in html or l.get_attribute("download"):
                                href = l.get_attribute("href")
                                if href: break
                        
                        if href:
                            # Dynamic year detection from row text and URL
                            years = re.findall(r'20\d{2}', text + " " + href)
                            year = max(map(int, years)) if years else 0
                            
                            ent_name = ent["name"]
                            if ent_name not in candidates: candidates[ent_name] = []
                            candidates[ent_name].append((year, href, text, ent))
                    except: pass
        
        # Process ONLY the latest entry for each entity
        for ent_name, data_list in candidates.items():
            # Sort by year descending
            data_list.sort(key=lambda x: x[0], reverse=True)
            year, href, text, ent_config = data_list[0]
            
            print(f"[{state_name}] Processing latest {ent_name} (Year: {year if year > 0 else 'latest'}): {href}")
            
            if ent_config.get("msedcl"):
                # Case B: SPECIAL CASE — MSEDCL PDF (LINK-CONTAINER PDF)
                temp_index_path = os.path.join(download_path, "msedcl_container_temp.pdf")
                if os.path.exists(temp_index_path): os.remove(temp_index_path)
                
                # Download container to memory (temp file)
                if download_file(href, download_path, filename="msedcl_container_temp.pdf"):
                    actual_links = set()
                    
                    # 1. Try PyMuPDF (fitz) as requested
                    if fitz:
                        print(f"[{state_name}] Opening MSEDCL container PDF to extract links (fitz)...")
                        try:
                            doc = fitz.open(temp_index_path)
                            for page in doc:
                                for link in page.get_links():
                                    # Check both 'uri' and 'file' (for GoToR links)
                                    target = link.get("uri") or link.get("file")
                                    if target:
                                        target_str = str(target)
                                        if target_str.lower().endswith(".pdf"):
                                            # Resolve to absolute URL if relative
                                            if not target_str.startswith("http"):
                                                base_uploads_url = href.rsplit('/', 1)[0] + "/"
                                                target_str = base_uploads_url + target_str
                                            
                                            # Filter: Must NOT contain ignored keywords
                                            # Include PUBLIC NOTICE here as well
                                            if not any(k in target_str.upper() for k in ["PETITION", "CORRIGENDUM", "DRAFT", "PUBLIC NOTICE"]):
                                                actual_links.add(target_str)
                            doc.close()
                        except Exception as e:
                            print(f"[{state_name}] PyMuPDF Extraction Error: {e}")
                    
                    # 2. Fallback to pdfplumber if fitz failed or found nothing
                    if not actual_links and pdfplumber:
                        print(f"[{state_name}] fitz found no links, trying pdfplumber fallback...")
                        try:
                            with pdfplumber.open(temp_index_path) as pdf:
                                for page in pdf.pages:
                                    # Extract links
                                    if hasattr(page, 'hyperlinks') and page.hyperlinks:
                                        for lh in page.hyperlinks:
                                            u = lh.get('uri')
                                            if u and u.lower().endswith(".pdf"):
                                                if not any(k in u.upper() for k in ["PETITION", "CORRIGENDUM", "DRAFT"]):
                                                    actual_links.add(u)
                        except Exception as e:
                            print(f"[{state_name}] pdfplumber fallback error: {e}")
                    
                    # Download the extracted part PDFs
                    if actual_links:
                        print(f"[{state_name}] Found {len(actual_links)} accurate order links in MSEDCL container.")
                        for idx, sub_url in enumerate(sorted(list(actual_links)), 1):
                            part_filename = f"Maharashtra_MSEDCL_Part_{idx}.pdf"
                            print(f"[{state_name}] Downloading MSEDCL accurate PDF: {sub_url}")
                            if download_file(sub_url, download_path, filename=part_filename):
                                success_count += 1
                    else:
                        print(f"[{state_name}] WARNING: No internal PDF links found in MSEDCL container.")
                    
                    # DO NOT save this parent PDF permanently
                    if os.path.exists(temp_index_path):
                        os.remove(temp_index_path)
            else:
                # Case A: DIRECT PDF DOWNLOAD (Normal PDFs)
                if download_file(href, download_path, filename=ent_config['filename']):
                    success_count += 1
                    
        print(f"[{state_name}] Successfully identified and processed: {list(candidates.keys())}")
        
    except Exception as e:
        print(f"[{state_name}] Automation Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

def process_tamilnadu(view_browser=True):
    state_name = "Tamil Nadu"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
   
    success_count = 0
    try:
        print(f"[{state_name}] Navigating to TNERC website...")
        driver.get("https://tnerc.tn.gov.in/TariffOrders.aspx")
        time.sleep(5)
        
        found_urls = {
            "distribution": None,
            "transmission": None
        }
        found_names = {
            "distribution": None,
            "transmission": None
        }
        
        # Dynamically get available years from dropdown
        try:
            dropdown = wait.until(EC.presence_of_element_located((By.ID, "ddYear")))
            options = [opt.get_attribute("value") for opt in Select(dropdown).options if opt.get_attribute("value") not in ["All", ""]]
            print(f"[{state_name}] Available years: {options[:5]}...")
        except:
            options = ["2026", "2025", "2024"]

        for year_val in options:
            if found_urls["distribution"] and found_urls["transmission"]: break
            
            print(f"[{state_name}] Checking year {year_val}...")
            try:
                # Refresh dropdown and select
                dropdown = wait.until(EC.presence_of_element_located((By.ID, "ddYear")))
                select = Select(dropdown)
                if select.first_selected_option.get_attribute("value") != year_val:
                    select.select_by_value(year_val)
                    # Use unique indicator that page refreshed for new year
                    time.sleep(8) 
            except Exception as e:
                print(f"[{state_name}] Could not select year {year_val}: {e}")
                continue

            # Get all rows from the orders table
            try:
                table = wait.until(EC.presence_of_element_located((By.ID, "thetable")))
                rows = table.find_elements(By.TAG_NAME, "tr")
                print(f"[{state_name}] Year {year_val}: Found {len(rows)} rows.")
            except:
                print(f"[{state_name}] Table not found in year {year_val}.")
                continue
                
            # Scan from top (latest) to bottom
            for row in rows:
                text = row.text.strip().upper()
                if not text or ("SL NO." in text and "DESCRIPTION" in text): # Skip header specifically
                    continue
                    
                # Exclude specific non-retail rows common to both
                is_bagasse = "BAGASSE" in text
                is_sldc = "SLDC" in text
                is_miscellaneous = "MISCELLANEOUS" in text
                
                if is_bagasse or is_sldc or is_miscellaneous:
                    continue
                
                # Check for Distribution PDF
                if not found_urls["distribution"]:
                    # User keywords: Tariff, Distribution, Determination of Tariff
                    has_tariff = "TARIFF" in text
                    has_distribution = "DISTRIBUTION" in text
                    has_det = "DETERMINATION" in text
                    is_transmission = "TRANSMISSION" in text

                    if has_tariff and has_distribution and has_det and not is_transmission:
                        try:
                            links = row.find_elements(By.TAG_NAME, "a")
                            for link in links:
                                href = link.get_attribute("href")
                                if href and ".pdf" in href.lower():
                                    found_urls["distribution"] = href
                                    clean_text = re.sub(r'[^a-zA-Z0-9\s]', '', row.text.strip()[:60]).replace(' ', '_')
                                    found_names["distribution"] = f"Tamil_Nadu_Distribution_Tariff_{year_val}_{clean_text}.pdf"
                                    print(f"[{state_name}] Matched Distribution PDF in {year_val}: {row.text.strip()[:100]}...")
                                    break
                        except:
                            pass
                            
                # Check for Transmission PDF
                if not found_urls["transmission"]:
                    # Keywords: Determination of Intra-State Transmission Tariff, Intra-State Transmission Tariff
                    has_intra_state = "INTRA-STATE TRANSMISSION TARIFF" in text or "INTRA STATE TRANSMISSION TARIFF" in text
                    has_det_intra = "DETERMINATION OF INTRA-STATE TRANSMISSION TARIFF" in text or "DETERMINATION OF INTRA STATE TRANSMISSION TARIFF" in text
                    
                    if has_intra_state or has_det_intra or ("INTRA-STATE" in text and "TRANSMISSION TARIFF" in text) or ("INTRA STATE" in text and "TRANSMISSION TARIFF" in text):
                        try:
                            links = row.find_elements(By.TAG_NAME, "a")
                            for link in links:
                                href = link.get_attribute("href")
                                if href and ".pdf" in href.lower():
                                    found_urls["transmission"] = href
                                    clean_text = re.sub(r'[^a-zA-Z0-9\s]', '', row.text.strip()[:60]).replace(' ', '_')
                                    found_names["transmission"] = f"Tamil_Nadu_Transmission_Tariff_{year_val}_{clean_text}.pdf"
                                    print(f"[{state_name}] Matched Transmission PDF in {year_val}: {row.text.strip()[:100]}...")
                                    break
                        except:
                            pass
                
                if found_urls["distribution"] and found_urls["transmission"]: break

        # Download process for both PDFs
        for key in ["distribution", "transmission"]:
            f_url = found_urls[key]
            f_name = found_names[key]
            
            if f_url:
                # Clear crdownloads
                for f in glob.glob(os.path.join(download_path, "*.crdownload")):
                    try: os.remove(f)
                    except: pass
                    
                before_files = set(glob.glob(os.path.join(download_path, "*.pdf")))

                print(f"[{state_name}] Downloading {key}: {f_name}")
                # Try requests first
                if download_file(f_url, download_path, filename=f_name):
                    success_count += 1
                else:
                    print(f"[{state_name}] Requests failed. Using browser download...")
                    driver.get(f_url)
                    
                    # Wait for file to download
                    max_wait = 120
                    start = time.time()
                    downloaded_file_path = None
                    while time.time() - start < max_wait:
                        current_files = set(glob.glob(os.path.join(download_path, "*.pdf")))
                        new_files = list(current_files - before_files)
                        crdownloads = glob.glob(os.path.join(download_path, "*.crdownload"))
                        
                        if new_files and not crdownloads:
                            # Use the new file
                            latest_file = new_files[0]
                            new_path = os.path.join(download_path, f_name)
                            if os.path.abspath(latest_file) != os.path.abspath(new_path):
                                try:
                                    if os.path.exists(new_path): os.remove(new_path)
                                    os.rename(latest_file, new_path)
                                except: pass
                            downloaded_file_path = new_path
                            break
                        time.sleep(2)
                    
                    if downloaded_file_path and os.path.exists(downloaded_file_path):
                        print(f"[{state_name}] Browser download successful.")
                        success_count += 1
                    else:
                        print(f"[{state_name}] Browser download failed/timed out.")
            else:
                print(f"[{state_name}] No matching {key.title()} Tariff Order found.")
            
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

def process_up(view_browser=True):
    state_name = "Uttar Pradesh"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
    
    success = False
    try:
        print(f"[{state_name}] Navigating to UPERC Tariff Orders...")
        driver.get("https://www.uperc.org/Tariff_Order_Users.aspx")
        time.sleep(2)
        
        links = driver.find_elements(By.XPATH, "//a[@class='aaa']")
        matches = []
        for link in links:
            text = link.text.upper()
            url = link.get_attribute("href")
            if "STATE DISCOMS" in text and "TARIFF ORDER" in text and "SCANNED" not in text:
                if url and ".pdf" in url.lower():
                    matches.append({"text": link.text, "url": url})
        
        if not matches:
            print(f"[{state_name}] Trying previous years...")
            try:
                prev_years_link = driver.find_element(By.LINK_TEXT, "Previous Years")
                driver.execute_script("arguments[0].click();", prev_years_link)
                time.sleep(2)
                links = driver.find_elements(By.XPATH, "//a[@class='aaa']")
                for link in links:
                    text = link.text.upper()
                    url = link.get_attribute("href")
                    if "STATE DISCOMS" in text and "TARIFF ORDER" in text and "SCANNED" not in text:
                        if url and ".pdf" in url.lower():
                            matches.append({"text": link.text, "url": url})
            except: pass

        if not matches:
            print(f"[{state_name}] No matching order found.")
            return False

        target = matches[0]
        print(f"[{state_name}] Found latest order: {target['text']}")
        success = download_file(target['url'], download_path)
        
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
        success = False
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success


def process_rajasthan(view_browser=True):
    state_name = "Rajasthan"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
   
    success_count = 0
    try:
        print(f"[{state_name}] Navigating to RERC website...")
        driver.get("https://rerc.rajasthan.gov.in/Index")
       
        # Hover Orders -> Tariff Order
        try:
            # Wait for content to load
            time.sleep(2)
            orders_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//a[contains(text(), 'Orders')]")))
            ActionChains(driver).move_to_element(orders_menu).perform()
            time.sleep(1)
            tariff_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Tariff Order')]")))
            tariff_link.click()
            print(f"[{state_name}] Navigated to Tariff Orders page via menu.")
        except Exception as menu_err:
            print(f"[{state_name}] Menu navigation failed ({menu_err}), navigating directly...")
            driver.get("https://rerc.rajasthan.gov.in/rerc-user-files/tariff-orders")
       
        wait.until(EC.presence_of_element_located((By.XPATH, "//table[contains(@class, 'table')]//tr[td]")))
        time.sleep(2)
       
        rows = driver.find_elements(By.XPATH, "//table[contains(@class, 'table')]//tr[td]")
        if not rows: rows = driver.find_elements(By.XPATH, "//*[@id='BodyContent_rptorders']//tr[td]")
       
        targets = [
            {
                "keywords": ["APPROVED", "ARR"],
                "filename": "Rajasthan_Approved_ARR.pdf",
                "alt_keywords": ["APPROVAL", "ARR"],
                "success": False
            },
            {
                "keywords": ["DISCOMS", "AGGREGATE REVENUE", "TARIFF"],
                "filename": "Rajasthan_Discoms_Tariff.pdf",
                "success": False
            }
        ]
       
        for target in targets:
            print(f"[{state_name}] Searching for: {', '.join(target['keywords'])}...")
            target_row = None
           
            # First pass with primary keywords
            for row in rows:
                text = row.get_attribute("textContent").upper()
                if "PETITION" in text or "CORRIGENDUM" in text: continue
                if all(kw in text for kw in target["keywords"]):
                    target_row = row
                    break
           
            # Fallback for First PDF if "APPROVED" not found exactly as a word but "APPROVAL" is
            if not target_row and "alt_keywords" in target:
                print(f"[{state_name}] Exact keywords not found, trying fallback: {', '.join(target['alt_keywords'])}...")
                for row in rows:
                    text = row.get_attribute("textContent").upper()
                    if "PETITION" in text or "CORRIGENDUM" in text: continue
                    if all(kw in text for kw in target["alt_keywords"]):
                        target_row = row
                        break
           
            if target_row:
                print(f"[{state_name}] Found target row: {target_row.text[:100]}...")
               
                # Robust Download Mechanism
                download_success = False
               
                # 1. Check for direct PDF URL
                try:
                    print(f"[{state_name}] Strategy 1: Checking for direct PDF link...")
                    download_btn = target_row.find_element(By.XPATH, ".//a[contains(@title, 'Download')]")
                    href = download_btn.get_attribute("href")
                    if href and href.lower().endswith(".pdf"):
                        download_success = download_file(href, download_path, filename=target["filename"])
                    else:
                        print(f"[{state_name}] Strategy 1: Not a direct PDF link.")
                except Exception as e:
                    pass
               
                # 2. Try View button (new tab)
                if not download_success:
                    pass
                    # Strategy 2 is removed because it causes duplicate downloads
                    # with "tariff-orders.pdf" when Chrome preferences are set to auto-download.
                    # Clicking it downloads the file without saving it with our target name.
               
                # 3. Fallback to postback download using requests (more robust than browser click)
                if not download_success:
                    try:
                        print(f"[{state_name}] Strategy 3: Trying robust postback download via requests...")
                       
                        # Find the LinkButton (postback target)
                        links = target_row.find_elements(By.TAG_NAME, "a")
                        event_target = None
                        for l in links:
                            href = l.get_attribute("href") or ""
                            if "__doPostBack" in href:
                                # href pattern: javascript:__doPostBack('ctl00$BodyContent$rptorders$ctl00$LinkButton2','')
                                match = re.search(r"__doPostBack\('([^']+)',''\)", href)
                                if match:
                                    event_target = match.group(1)
                                    break
                       
                        if event_target:
                            print(f"[{state_name}] Strategy 3: Found event target: {event_target}")
                           
                            # Get ASP.NET state variables
                            view_state = driver.find_element(By.ID, "__VIEWSTATE").get_attribute("value")
                            view_state_gen = driver.find_element(By.ID, "__VIEWSTATEGENERATOR").get_attribute("value")
                            event_validation = driver.find_element(By.ID, "__EVENTVALIDATION").get_attribute("value")
                           
                            # Get cookies from selenium
                            session = requests.Session()
                            for cookie in driver.get_cookies():
                                session.cookies.set(cookie['name'], cookie['value'])
                           
                            # Prepare POST data
                            post_data = {
                                "__EVENTTARGET": event_target,
                                "__EVENTARGUMENT": "",
                                "__VIEWSTATE": view_state,
                                "__VIEWSTATEGENERATOR": view_state_gen,
                                "__EVENTVALIDATION": event_validation
                            }
                           
                            # Perform POST request
                            headers = {
                                "User-Agent": driver.execute_script("return navigator.userAgent;"),
                                "Referer": driver.current_url
                            }
                           
                            # Use current URL of the driver
                            post_url = driver.current_url
                            response = session.post(post_url, data=post_data, headers=headers, verify=False, stream=True)
                           
                            if response.status_code == 200:
                                content_type = response.headers.get('Content-Type', '').lower()
                                if 'application/pdf' in content_type:
                                    # Save file
                                    target_file_path = os.path.join(download_path, target["filename"])
                                    temp_fd, temp_path = tempfile.mkstemp(suffix='.pdf')
                                    try:
                                        with os.fdopen(temp_fd, 'wb') as f:
                                            for chunk in response.iter_content(chunk_size=8192):
                                                f.write(chunk)
                                       
                                        new_hash = get_file_hash(temp_path)
                                        existing_hash = get_file_hash(target_file_path) if os.path.exists(target_file_path) else None
                                       
                                        if existing_hash and existing_hash == new_hash:
                                            print(f"[{state_name}] Strategy 3: PDF unchanged - keeping existing file.")
                                            os.remove(temp_path)
                                        else:
                                            if existing_hash:
                                                print(f"[{state_name}] Strategy 3: PDF changed - replacing with new version.")
                                                os.remove(target_file_path)
                                            else:
                                                print(f"[{state_name}] Strategy 3: New PDF downloaded via POST.")
                                            shutil.move(temp_path, target_file_path)
                                       
                                        download_success = True
                                    except Exception as write_err:
                                        if os.path.exists(temp_path): os.remove(temp_path)
                                        print(f"[{state_name}] Strategy 3: Failed to save file: {write_err}")
                                else:
                                    print(f"[{state_name}] Strategy 3: Response Content-Type {content_type} is not a PDF.")
                            else:
                                print(f"[{state_name}] Strategy 3: POST request failed with status {response.status_code}")
                        else:
                            print(f"[{state_name}] Strategy 3: Could not find __doPostBack target.")
                    except Exception as e:
                        print(f"[{state_name}] Strategy 3 failed: {e}")
               
                if download_success:
                    print(f"[{state_name}] Successfully downloaded {target['filename']}")
                    target["success"] = True
                    success_count += 1
                else:
                    print(f"[{state_name}] Failed to download {target['filename']}")
            else:
                print(f"[{state_name}] Matching row not found for {target['keywords']}")
 
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

def process_gujarat(view_browser=True):
    state_name = "Gujarat"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
   
    success = False
    try:
        print(f"[{state_name}] Navigating to GERC website...")
        driver.get("https://gercin.org/")
       
        # Hover Orders -> Tariff Orders
        try:
            # Locate the 'Orders' link in the navigation menu
            orders_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//li[contains(@class, 'menu-item')]//a[contains(text(), 'Orders')]")))
            ActionChains(driver).move_to_element(orders_menu).perform()
            time.sleep(1)
            # Locate the 'Tariff Orders' sub-link
            tariff_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Tariff Orders')]")))
            tariff_link.click()
            print(f"[{state_name}] Navigated to Tariff Orders page via menu.")
        except:
            print(f"[{state_name}] Menu hover failed, navigating directly...")
            driver.get("https://gercin.org/order-category/tariff-orders/")
           
        time.sleep(3)
       
       
        # Identification of rows
        try:
            rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//tr[td]")))
            print(f"[{state_name}] Found {len(rows)} table rows.")
        except:
            print(f"[{state_name}] No table rows found.")
            return False
       
        target_keywords = ['UGVCL', 'DGVCL', 'PGVCL', 'MGVCL', 'GETCO']
        found_targets = {} # kw -> {url, name}
 
        for row in rows:
            text = row.get_attribute("textContent").upper()
            if "PETITION" in text: continue
           
            for kw in target_keywords:
                if kw not in found_targets and kw in text:
                    try:
                        links = row.find_elements(By.TAG_NAME, "a")
                        for link in links:
                            href = link.get_attribute("href")
                            if href and (".pdf" in href.lower() or "download" in href.lower()):
                                found_targets[kw] = {"url": href, "name": f"Gujarat_{kw}_Tariff_Order.pdf"}
                                break
                    except: continue
           
            if len(found_targets) == len(target_keywords): break
           
        if found_targets:
            for kw, target_info in found_targets.items():
                print(f"[{state_name}] Found latest order for {kw}: {target_info['url']}")
                if download_file(target_info['url'], download_path, filename=target_info['name']):
                    success = True
        else:
            print(f"[{state_name}] No matching rows found.")
 
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success

def process_rajasthan(view_browser=True):
    state_name = "Rajasthan"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
   
    success_count = 0
    try:
        print(f"[{state_name}] Navigating to RERC website...")
        driver.get("https://rerc.rajasthan.gov.in/Index")
       
        # Hover Orders -> Tariff Order
        try:
            # Wait for content to load
            time.sleep(2)
            orders_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//a[contains(text(), 'Orders')]")))
            ActionChains(driver).move_to_element(orders_menu).perform()
            time.sleep(1)
            tariff_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Tariff Order')]")))
            tariff_link.click()
            print(f"[{state_name}] Navigated to Tariff Orders page via menu.")
        except Exception as menu_err:
            print(f"[{state_name}] Menu navigation failed ({menu_err}), navigating directly...")
            driver.get("https://rerc.rajasthan.gov.in/rerc-user-files/tariff-orders")
       
        wait.until(EC.presence_of_element_located((By.XPATH, "//table[contains(@class, 'table')]//tr[td]")))
        time.sleep(2)
       
        rows = driver.find_elements(By.XPATH, "//table[contains(@class, 'table')]//tr[td]")
        if not rows: rows = driver.find_elements(By.XPATH, "//*[@id='BodyContent_rptorders']//tr[td]")
       
        targets = [
            {
                "keywords": ["APPROVED", "ARR"],
                "filename": "Rajasthan_Approved_ARR.pdf",
                "alt_keywords": ["APPROVAL", "ARR"],
                "success": False
            },
            {
                "keywords": ["DISCOMS", "AGGREGATE REVENUE", "TARIFF"],
                "filename": "Rajasthan_Discoms_Tariff.pdf",
                "success": False
            }
        ]
       
        for target in targets:
            print(f"[{state_name}] Searching for: {', '.join(target['keywords'])}...")
            target_row = None
           
            # First pass with primary keywords
            for row in rows:
                text = row.get_attribute("textContent").upper()
                if "PETITION" in text or "CORRIGENDUM" in text: continue
                if all(kw in text for kw in target["keywords"]):
                    target_row = row
                    break
           
            # Fallback for First PDF if "APPROVED" not found exactly as a word but "APPROVAL" is
            if not target_row and "alt_keywords" in target:
                print(f"[{state_name}] Exact keywords not found, trying fallback: {', '.join(target['alt_keywords'])}...")
                for row in rows:
                    text = row.get_attribute("textContent").upper()
                    if "PETITION" in text or "CORRIGENDUM" in text: continue
                    if all(kw in text for kw in target["alt_keywords"]):
                        target_row = row
                        break
           
            if target_row:
                print(f"[{state_name}] Found target row: {target_row.text[:100]}...")
               
                # Robust Download Mechanism
                download_success = False
               
                # 1. Check for direct PDF URL
                try:
                    print(f"[{state_name}] Strategy 1: Checking for direct PDF link...")
                    download_btn = target_row.find_element(By.XPATH, ".//a[contains(@title, 'Download')]")
                    href = download_btn.get_attribute("href")
                    if href and href.lower().endswith(".pdf"):
                        download_success = download_file(href, download_path, filename=target["filename"])
                    else:
                        print(f"[{state_name}] Strategy 1: Not a direct PDF link.")
                except Exception as e:
                    pass
               
                # 2. Try View button (new tab)
                if not download_success:
                    pass
                    # Strategy 2 is removed because it causes duplicate downloads
                    # with "tariff-orders.pdf" when Chrome preferences are set to auto-download.
                    # Clicking it downloads the file without saving it with our target name.
               
                # 3. Fallback to postback download using requests (more robust than browser click)
                if not download_success:
                    try:
                        print(f"[{state_name}] Strategy 3: Trying robust postback download via requests...")
                       
                        # Find the LinkButton (postback target)
                        links = target_row.find_elements(By.TAG_NAME, "a")
                        event_target = None
                        for l in links:
                            href = l.get_attribute("href") or ""
                            if "__doPostBack" in href:
                                # href pattern: javascript:__doPostBack('ctl00$BodyContent$rptorders$ctl00$LinkButton2','')
                                match = re.search(r"__doPostBack\('([^']+)',''\)", href)
                                if match:
                                    event_target = match.group(1)
                                    break
                       
                        if event_target:
                            print(f"[{state_name}] Strategy 3: Found event target: {event_target}")
                           
                            # Get ASP.NET state variables
                            view_state = driver.find_element(By.ID, "__VIEWSTATE").get_attribute("value")
                            view_state_gen = driver.find_element(By.ID, "__VIEWSTATEGENERATOR").get_attribute("value")
                            event_validation = driver.find_element(By.ID, "__EVENTVALIDATION").get_attribute("value")
                           
                            # Get cookies from selenium
                            session = requests.Session()
                            for cookie in driver.get_cookies():
                                session.cookies.set(cookie['name'], cookie['value'])
                           
                            # Prepare POST data
                            post_data = {
                                "__EVENTTARGET": event_target,
                                "__EVENTARGUMENT": "",
                                "__VIEWSTATE": view_state,
                                "__VIEWSTATEGENERATOR": view_state_gen,
                                "__EVENTVALIDATION": event_validation
                            }
                           
                            # Perform POST request
                            headers = {
                                "User-Agent": driver.execute_script("return navigator.userAgent;"),
                                "Referer": driver.current_url
                            }
                           
                            # Use current URL of the driver
                            post_url = driver.current_url
                            response = session.post(post_url, data=post_data, headers=headers, verify=False, stream=True)
                           
                            if response.status_code == 200:
                                content_type = response.headers.get('Content-Type', '').lower()
                                if 'application/pdf' in content_type:
                                    # Save file
                                    target_file_path = os.path.join(download_path, target["filename"])
                                    temp_fd, temp_path = tempfile.mkstemp(suffix='.pdf')
                                    try:
                                        with os.fdopen(temp_fd, 'wb') as f:
                                            for chunk in response.iter_content(chunk_size=8192):
                                                f.write(chunk)
                                       
                                        new_hash = get_file_hash(temp_path)
                                        existing_hash = get_file_hash(target_file_path) if os.path.exists(target_file_path) else None
                                       
                                        if existing_hash and existing_hash == new_hash:
                                            print(f"[{state_name}] Strategy 3: PDF unchanged - keeping existing file.")
                                            os.remove(temp_path)
                                        else:
                                            if existing_hash:
                                                print(f"[{state_name}] Strategy 3: PDF changed - replacing with new version.")
                                                os.remove(target_file_path)
                                            else:
                                                print(f"[{state_name}] Strategy 3: New PDF downloaded via POST.")
                                            shutil.move(temp_path, target_file_path)
                                       
                                        download_success = True
                                    except Exception as write_err:
                                        if os.path.exists(temp_path): os.remove(temp_path)
                                        print(f"[{state_name}] Strategy 3: Failed to save file: {write_err}")
                                else:
                                    print(f"[{state_name}] Strategy 3: Response Content-Type {content_type} is not a PDF.")
                            else:
                                print(f"[{state_name}] Strategy 3: POST request failed with status {response.status_code}")
                        else:
                            print(f"[{state_name}] Strategy 3: Could not find __doPostBack target.")
                    except Exception as e:
                        print(f"[{state_name}] Strategy 3 failed: {e}")
               
                if download_success:
                    print(f"[{state_name}] Successfully downloaded {target['filename']}")
                    target["success"] = True
                    success_count += 1
                else:
                    print(f"[{state_name}] Failed to download {target['filename']}")
            else:
                print(f"[{state_name}] Matching row not found for {target['keywords']}")
 
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

def process_gujarat(view_browser=True):
    state_name = "Gujarat"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
   
    success = False
    try:
        print(f"[{state_name}] Navigating to GERC website...")
        driver.get("https://gercin.org/")
       
        # Hover Orders -> Tariff Orders
        try:
            # Locate the 'Orders' link in the navigation menu
            orders_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//li[contains(@class, 'menu-item')]//a[contains(text(), 'Orders')]")))
            ActionChains(driver).move_to_element(orders_menu).perform()
            time.sleep(1)
            # Locate the 'Tariff Orders' sub-link
            tariff_link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Tariff Orders')]")))
            tariff_link.click()
            print(f"[{state_name}] Navigated to Tariff Orders page via menu.")
        except:
            print(f"[{state_name}] Menu hover failed, navigating directly...")
            driver.get("https://gercin.org/order-category/tariff-orders/")
           
        time.sleep(3)
       
        # Identification of rows
        try:
            rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//tr[td]")))
            print(f"[{state_name}] Found {len(rows)} table rows.")
        except:
            print(f"[{state_name}] No table rows found.")
            return False
       
        target_keywords = ['UGVCL', 'DGVCL', 'PGVCL', 'MGVCL', 'GETCO']
        found_targets = {} # kw -> {url, name}
 
        for row in rows:
            text = row.get_attribute("textContent").upper()
            if "PETITION" in text: continue
           
            for kw in target_keywords:
                if kw not in found_targets and kw in text:
                    try:
                        links = row.find_elements(By.TAG_NAME, "a")
                        for link in links:
                            href = link.get_attribute("href")
                            if href and (".pdf" in href.lower() or "download" in href.lower()):
                                found_targets[kw] = {"url": href, "name": f"Gujarat_{kw}_Tariff_Order.pdf"}
                                break
                    except: continue
           
            if len(found_targets) == len(target_keywords): break
           
        if found_targets:
            for kw, target_info in found_targets.items():
                print(f"[{state_name}] Found latest order for {kw}: {target_info['url']}")
                if download_file(target_info['url'], download_path, filename=target_info['name']):
                    success = True
        else:
            print(f"[{state_name}] No matching rows found.")
 
    except Exception as e:
        print(f"[{state_name}] Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success
def process_karnataka(view_browser=True):
    state_name = "Karnataka"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
    
    success = False
    try:
        print(f"[{state_name}] Navigating to KERC Tariff Orders directly...")
        driver.set_page_load_timeout(60) # Prevent hanging forever on slow KERC site
        try:
            driver.get("https://kerc.karnataka.gov.in/96/tariff-order/en")
        except Exception:
            print(f"[{state_name}] Target list page load timed out or delayed. Attempting to proceed...")
            try: driver.execute_script("window.stop();")
            except: pass
            
        time.sleep(3)
        
        # Now on the page listing years, e.g., "Tariff Order 2025", "Tariff Order 2024"
        rows = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//table//tr")))
        
        latest_year_link = None
        max_year = 0
        
        for row in rows:
            text = row.text.strip().upper()
            if "TARIFF ORDER" in text:
                # find year in text
                match = re.search(r'20\d{2}', text)
                if match:
                    year = int(match.group())
                    if year > max_year:
                        try:
                            links = row.find_elements(By.TAG_NAME, "a")
                            for link in links:
                                if "VIEW" in link.text.upper():
                                    latest_year_link = link.get_attribute("href")
                                    max_year = year
                                    break
                        except:
                            pass
        
        if not latest_year_link:
            print(f"[{state_name}] Could not find the latest year's tariff order link.")
            return False
            
        print(f"[{state_name}] Found latest Tariff Order link for year {max_year}. Navigating...")
        try:
            driver.get(latest_year_link)
        except Exception:
            print(f"[{state_name}] Target year page load timed out. Proceeding...")
            
        time.sleep(3)
        
        # Now on the page with specific PDFs
        pdf_elements = driver.find_elements(By.TAG_NAME, "a")
        
        target_info = None
        # Target keywords: "Combined ESCOMS Tariff Order"
        # Ignore: Petition, Corrigendum
        
        for p_elem in pdf_elements:
            p_text = p_elem.text.strip().upper()
            
            # exclusions
            if "PETITION" in p_text or "CORRIGENDUM" in p_text:
                continue
                
            # inclusions
            if "COMBINED" in p_text and "ESCOMS" in p_text and "TARIFF ORDER" in p_text:
                try:
                    href = p_elem.get_attribute("href")
                    if href and (".pdf" in href.lower() or "download" in href.lower() or "uploads" in href.lower()):
                        target_info = {"url": href, "name": f"Karnataka_Combined_ESCOMS_Tariff_Order_{max_year}.pdf"}
                        break
                except: continue
                
        if target_info:
            print(f"[{state_name}] Found target PDF: {target_info['url']}")
            success = download_file(target_info['url'], download_path, filename=target_info['name'])
        else:
            print(f"[{state_name}] Could not find COMBINED ESCOMS TARIFF ORDER in the latest year's page.")
            
    except Exception as e:
        print(f"[{state_name}] Automation Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success

def process_telangana(view_browser=True):
    state_name = "Telangana"
    download_path = get_state_download_path(state_name)
    driver = setup_driver(view_browser=view_browser, download_path=download_path)
    wait = WebDriverWait(driver, 20)
    
    success_count = 0
    processed_urls = set()
    
    try:
        # --- Part 1: TGERC Website ---
        print(f"[{state_name}] Navigating to TGERC Current Year Orders directly...")
        driver.set_page_load_timeout(45)
        try:
            driver.get("https://www.tgerc.telangana.gov.in/currentyearorders.php")
        except:
            print(f"[{state_name}] TGERC load timed out, attempting to proceed...")
            
        time.sleep(3)
        
        # Define precise targets for TGERC
        tgerc_targets = [
            {"kw": ["ADDITIONAL SURCHARGE", "AS"], "pref": "Additional_Surcharge"},
            {"kw": ["TIME OF DAY", "TOD"], "pref": "ToD_Amendment"},
            {"kw": ["RETAIL SUPPLY", "TARIFF"], "pref": "Retail_Supply_Tariff"},
            {"kw": ["WHEELING TARIFFS", "DISTRIBUTION"], "pref": "Wheeling_Tariff"},
            {"kw": ["AGGREGATE REVENUE REQUIREMENT", "ARR"], "pref": "ARR_Revision"}
        ]
        
        rows = driver.find_elements(By.XPATH, "//table//tr[td]")
        print(f"[{state_name}] TGERC Analysis: Checking {len(rows)} rows...")
        
        for target in tgerc_targets:
            found_for_target = False
            for row in rows:
                text = row.text.strip().upper()
                # Global exclusions
                if "PETITION" in text or "CORRIGENDUM" in text:
                    continue
                
                if any(k in text for k in target["kw"]):
                    try:
                        links = row.find_elements(By.TAG_NAME, "a")
                        for link in links:
                            href = link.get_attribute("href")
                            if href and ".pdf" in href.lower():
                                if href in processed_urls:
                                    print(f"[{state_name}] URL already processed: {href}")
                                    found_for_target = True
                                    break
                                    
                                # Extract FY (e.g., FY 2025-26 or FY 2026-27)
                                fy_match = re.search(r'FY\s*20\d{2}-\d{2}', text)
                                fy_str = fy_match.group(0).replace(" ", "_").replace("-", "_") if fy_match else "Latest"
                                
                                filename = f"Telangana_TGERC_{target['pref']}_{fy_str}.pdf"
                                print(f"[{state_name}] TGERC Match: Found {target['pref']} ({fy_str})")
                                if download_file(href, download_path, filename=filename):
                                    success_count += 1
                                    processed_urls.add(href)
                                    found_for_target = True
                                    break
                        if found_for_target: break
                    except: continue

        # --- Part 2: TG Southern Power (TSSPDCL) ---
        print(f"[{state_name}] Navigating to TG Southern Power Tariff Page...")
        try:
            driver.get("https://tgsouthernpower.org/currentyeartarifforders")
        except:
            print(f"[{state_name}] TSSPDCL load timed out, attempting to proceed...")
            
        time.sleep(4)
        
        tsp_targets = [
            {"kw": "RETAIL SUPPLY TARIFF ORDER", "pref": "TSSPDCL_Retail_Tariff"},
            {"kw": "WHEELING TARIFF ORDER", "pref": "TSSPDCL_Wheeling_Tariff"},
            {"kw": "ADDITIONAL SURCHARGE", "pref": "TSSPDCL_Additional_Surcharge"}
        ]
        
        # Link elements often inside tables or lists
        all_links = driver.find_elements(By.TAG_NAME, "a")
        
        for target in tsp_targets:
            found_for_tsp = False
            for alink in all_links:
                atext = alink.text.strip().upper()
                if "PETITION" in atext or "CORRIGENDUM" in atext:
                    continue
                
                if target["kw"] in atext:
                    href = alink.get_attribute("href")
                    if href and ".pdf" in href.lower():
                        if href in processed_urls:
                            print(f"[{state_name}] URL already processed: {href}")
                            found_for_tsp = True
                            break
                            
                        # Extract year
                        year_match = re.search(r'20\d{2}-\d{2}', atext)
                        year_str = year_match.group(0).replace("-", "_") if year_match else "Latest"
                        
                        filename = f"Telangana_{target['pref']}_{year_str}.pdf"
                        print(f"[{state_name}] TSSPDCL Match: Found {target['pref']} ({year_str})")
                        if download_file(href, download_path, filename=filename):
                            success_count += 1
                            processed_urls.add(href)
                            found_for_tsp = True
                            break
            if not found_for_tsp:
                print(f"[{state_name}] TSSPDCL: Keyword '{target['kw']}' not found or already processed.")

    except Exception as e:
        print(f"[{state_name}] Automation Error: {e}")
    finally:
        driver.quit()
        clean_garbage_files(download_path)
    return success_count > 0

if __name__ == "__main__":
    def remove_readonly(func, path, _):
        """Clear read-only bit and retry."""
        os.chmod(path, stat.S_IWRITE)
        func(path)

    import stat
    start_time = time.time()
    SHOW_BROWSER = os.getenv("SHOW_BROWSER", "False").lower() == "true"
    
    states_to_process = ["Andhra Pradesh", "Bihar", "Chhattisgarh", "Maharashtra", "Tamil Nadu", "Uttar Pradesh", "Rajasthan", "Gujarat", "Karnataka", "Telangana"]
    results = {}
    
    print(f"Using Download folder: {DOWNLOADS_ROOT}")
    print("PDFs will only be replaced if content has changed.")
            
    os.makedirs(DOWNLOADS_ROOT, exist_ok=True)
    
    for state in states_to_process:
        if state == "Andhra Pradesh": results[state] = process_andhra_pradesh(view_browser=SHOW_BROWSER)
        elif state == "Bihar": results[state] = process_bihar(view_browser=SHOW_BROWSER)
        elif state == "Chhattisgarh": results[state] = process_chhattisgarh(view_browser=SHOW_BROWSER)
        elif state == "Maharashtra": results[state] = process_maharashtra(view_browser=SHOW_BROWSER)
        elif state == "Tamil Nadu": results[state] = process_tamilnadu(view_browser=SHOW_BROWSER)
        elif state == "Uttar Pradesh": results[state] = process_up(view_browser=SHOW_BROWSER)
        elif state == "Rajasthan": results[state] = process_rajasthan(view_browser=SHOW_BROWSER)
        elif state == "Gujarat": results[state] = process_gujarat(view_browser=SHOW_BROWSER)
        elif state == "Karnataka": results[state] = process_karnataka(view_browser=SHOW_BROWSER)
        elif state == "Telangana": results[state] = process_telangana(view_browser=SHOW_BROWSER)
    
    print("\n" + "="*40)
    print(f"{'STATE':<15} | {'AUTOMATION STATUS':<20}")
    print("-" * 40)
    for state, status in results.items():
        print(f"{state:<15} | {'Successfully Downloaded' if status else 'Failed to Download'}")
    print("="*40)
    print(f"Total time taken: {time.time() - start_time:.2f} seconds")
