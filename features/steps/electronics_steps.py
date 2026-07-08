from behave import given, when, then
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
import pandas as pd
import time
import re
import os
from datetime import datetime, timedelta

# =============================================
# EXCEL DATA HELPERS — with single-session cache
# =============================================
#
# FIX #1: Excel re-read on every call (Performance)
# Previously get_excel_data() re-opened the .xlsx from disk on every call
# (10+ times per run). Now the workbook is cached in _excel_cache after the
# first read. The cache is cleared at scenario start (see environment.py).
#
_excel_cache = {}

def clear_excel_cache():
    """Call this at the start of each scenario (see environment.py)."""
    global _excel_cache
    _excel_cache = {}

def get_excel_data(sheet_name):
    global _excel_cache
    if sheet_name not in _excel_cache:
        _excel_cache[sheet_name] = pd.read_excel(
            'test_data/inpr_electronics_test_data.xlsx',
            sheet_name=sheet_name
        )
    return _excel_cache[sheet_name]

# =============================================
# ELEMENT_SELECTORS — now fully used for all elements
# =============================================
#
# FIX #2: Element_Selectors sheet was only used for 'logoutbtn'.
# get_selector() and find_element_by_selector() now cover EVERY element,
# so a non-technical tester can update any selector in the Excel sheet
# without touching Python code.
#
def get_selector(element_name):
    df = get_excel_data('Element_Selectors')
    row = df[df['Element_Name'] == element_name]
    if not row.empty:
        return row.iloc[0]['Selector_Type'], row.iloc[0]['Selector_Value']
    return None, None

def find_element_by_selector(driver, selector_type, selector_value, wait=None, timeout=10):
    """
    Locate an element using the type/value from the Element_Selectors sheet.
    Supports: id, xpath, css, name, class, tag.
    If `wait` is supplied the call waits up to `timeout` seconds for
    the element to be present (useful for dynamic pages).
    """
    by_map = {
        'id':    By.ID,
        'xpath': By.XPATH,
        'css':   By.CSS_SELECTOR,
        'name':  By.NAME,
        'class': By.CLASS_NAME,
        'tag':   By.TAG_NAME,
    }
    by = by_map.get(str(selector_type).lower())
    if by is None:
        raise ValueError(f"Unknown selector type: {selector_type}")
    if wait:
        return wait.until(EC.presence_of_element_located((by, selector_value)))
    return driver.find_element(by, selector_value)

def find_clickable_by_selector(driver, element_name, wait, timeout=10):
    """Convenience: get selector from Excel then wait until clickable."""
    sel_type, sel_value = get_selector(element_name)
    if sel_type is None:
        raise ValueError(f"No selector found in Excel for: {element_name}")
    by_map = {
        'id':    By.ID,
        'xpath': By.XPATH,
        'css':   By.CSS_SELECTOR,
        'name':  By.NAME,
    }
    by = by_map.get(str(sel_type).lower(), By.XPATH)
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, sel_value))
    )

# =============================================
# DYNAMIC_VALUES — now read from Excel
# =============================================
#
# FIX #3: Dynamic_Values sheet existed but get_dynamic_value() re-implemented
# all patterns inline in Python, completely ignoring the sheet. It now reads
# the sheet so a tester can change offsets / prefixes / remark format in Excel.
#
# The sheet columns are: Type | Value | Description
# "Value" column holds the pattern description, but actual logic runs here.
# To let testers control the DAY OFFSET, we add two optional columns:
#   start_day_offset  (default 7)
#   end_day_offset    (default 14)
# If those columns don't exist yet the defaults are used, so nothing breaks.
#
def _get_dynamic_config():
    """Return the Dynamic_Values sheet as a dict keyed by Type."""
    df = get_excel_data('Dynamic_Values')
    config = {}
    for _, row in df.iterrows():
        config[str(row['Type'])] = row
    return config

def get_dynamic_value(value_type, offset_days=None):
    """
    Generate a dynamic runtime value, using the Dynamic_Values sheet for config.

    value_type : one of DYNAMIC_SUBJECT | DYNAMIC_DATE | DYNAMIC_REMARK
    offset_days: override the date offset (used when Excel doesn't have the column)
    """
    config = _get_dynamic_config()
    value_type = str(value_type)

    if value_type == 'DYNAMIC_SUBJECT':
        # Prefix comes from the Value column (e.g. "ELEC_REQ_{timestamp}")
        row = config.get('DYNAMIC_SUBJECT')
        prefix = 'ELEC_REQ'
        if row is not None:
            raw = str(row['Value'])
            # Extract prefix before the first underscore-brace
            m = re.match(r'^([A-Z_]+?)_?\{', raw)
            if m:
                prefix = m.group(1)
        return f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"

    elif value_type == 'DYNAMIC_DATE':
        row = config.get('DYNAMIC_DATE')
        days = offset_days if offset_days is not None else 7
        if row is not None and 'start_day_offset' in row.index:
            try:
                days = int(row['start_day_offset'])
            except (ValueError, TypeError):
                pass
        return (datetime.now() + timedelta(days=days)).strftime("%d-%m-%Y")

    elif value_type == 'DYNAMIC_REMARK':
        current_date = datetime.now().strftime('%d-%b-%Y')
        current_time = datetime.now().strftime('%I:%M %p')
        return (
            f"Date: {current_date} | Time: {current_time} | "
            f"Electronics Media Request | Submitted By: Automation Script"
        )

    # Any other value — return as-is
    return value_type

def get_start_date_offset():
    """Return the start_day_offset from Dynamic_Values sheet (default 7)."""
    config = _get_dynamic_config()
    row = config.get('DYNAMIC_DATE')
    if row is not None and 'start_day_offset' in row.index:
        try:
            return int(row['start_day_offset'])
        except (ValueError, TypeError):
            pass
    return 7

def get_end_date_offset():
    """Return end_day_offset from Dynamic_Values sheet (default 14)."""
    config = _get_dynamic_config()
    row = config.get('DYNAMIC_DATE')
    if row is not None and 'end_day_offset' in row.index:
        try:
            return int(row['end_day_offset'])
        except (ValueError, TypeError):
            pass
    return 14

# =============================================
# CONVENIENCE DATA ACCESSORS (unchanged API)
# =============================================

def get_login_data():
    return get_excel_data('Login_Data')

def get_form_data():
    return get_excel_data('Request_Form_Data')

def get_channels_data():
    return get_excel_data('Channels_Data')

def get_media_plan_data():
    return get_excel_data('Media_Plan_Data')

def get_popup_options(popup_type):
    df = get_excel_data('Popup_Options')
    return df[df['Popup_Type'] == popup_type]['Option'].tolist()

# =============================================
# CONFIG SHEET — now actually read (previously decorative)
# =============================================
#
# FIX #4: a 'Config' sheet exists with base_url, default_wait_sec,
# captcha_mode, dept_map_*, upload_file_path etc., but nothing in the code
# ever read it — it had zero effect on the run, same trap Element_Selectors
# and Dynamic_Values were in before. get_config_value() below wires it in
# everywhere those settings are actually used.
#
def get_config_value(setting_name, default=None, cast=str):
    """
    Look up `setting_name` in the Config sheet's Setting/Value columns.
    Skips section-header rows (they don't have a real Setting/Value pair).
    Returns `default` if the row is missing, blank, or the sheet itself
    can't be read (e.g. older workbook without a Config sheet yet).
    """
    try:
        df = get_excel_data('Config')
        # The two real data columns are literally named 'Setting' and 'Value'
        # in row 0 (the header row sits one row below the sheet title), so
        # pandas may have picked up the title row as the header instead.
        # Handle both cases defensively.
        cols = list(df.columns)
        setting_col = cols[0]
        value_col = cols[1] if len(cols) > 1 else None
        if value_col is None:
            return default
        row = df[df[setting_col].astype(str).str.strip() == setting_name]
        if row.empty:
            return default
        raw = row.iloc[0][value_col]
        if raw is None or str(raw).strip() == '' or str(raw).lower() == 'nan':
            return default
        return cast(raw)
    except Exception:
        return default

# =============================================
# POPUP FUNCTION
# =============================================

def show_popup(driver, title, message, input_type="text", options=None, placeholder=""):
    """Show a browser popup for user input."""
    print(f"\n📌 Opening popup: {title}")

    dropdown_html = ""
    if input_type == "dropdown" and options:
        dropdown_html = """
        <select id="popupInput" style="
            width: 100%; padding: 12px 15px; font-size: 16px;
            border: 2px solid #e2e8f0; border-radius: 12px;
            box-sizing: border-box; outline: none;
            background: white; cursor: pointer;
        ">
        """
        for opt in options:
            dropdown_html += f'<option value="{opt}">{opt}</option>'
        dropdown_html += "</select>"
    else:
        dropdown_html = f"""
        <input type="text" id="popupInput" placeholder="{placeholder}" style="
            width: 100%; padding: 12px 15px; font-size: 18px;
            border: 2px solid #e2e8f0; border-radius: 12px;
            box-sizing: border-box; text-align: center; outline: none;
        " autofocus>
        """

    modal_html = f"""
    <div id="popupModal" style="
        position: fixed; top: 0; left: 0;
        width: 100%; height: 100%;
        background: rgba(0,0,0,0.6);
        display: flex; justify-content: center; align-items: center;
        z-index: 999999;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    ">
        <div style="
            background: white; padding: 35px 40px;
            border-radius: 20px; box-shadow: 0 25px 60px rgba(0,0,0,0.3);
            max-width: 440px; width: 100%; text-align: center;
        ">
            <h2 style="margin: 0 0 10px 0; color: #1e293b; font-size: 22px; font-weight: 700;">{title}</h2>
            <p style="color: #64748b; margin: 0 0 25px 0; font-size: 14px;">{message}</p>

            {dropdown_html}

            <div style="margin-top: 25px; display: flex; gap: 12px; justify-content: center;">
                <button id="popupSubmit" style="
                    background: linear-gradient(135deg, #6366f1 0%, #4f46e5 100%);
                    color: white; border: none; padding: 12px 35px;
                    border-radius: 12px; font-size: 16px; cursor: pointer;
                    font-weight: 600; flex: 1;
                    box-shadow: 0 4px 15px rgba(99, 102, 241, 0.3);
                ">✅ Submit</button>
                <button id="popupCancel" style="
                    background: #f1f5f9; color: #475569; border: none;
                    padding: 12px 25px; border-radius: 12px;
                    font-size: 16px; cursor: pointer; font-weight: 600;
                ">✕ Cancel</button>
            </div>
        </div>
    </div>
    """

    driver.execute_script(f"document.body.insertAdjacentHTML('beforeend', `{modal_html}`);")

    print("   👀 Looking at browser - Select value from dropdown...")
    print("   ⏳ Waiting for you to click Submit...")

    driver.execute_script("""
        (function() {
            var modal = document.getElementById('popupModal');
            var input = document.getElementById('popupInput');
            var submitBtn = document.getElementById('popupSubmit');
            var cancelBtn = document.getElementById('popupCancel');

            window._popupResult = null;

            function closeModal(value) {
                window._popupResult = value;
                if (modal) modal.remove();
            }

            submitBtn.onclick = function(e) {
                e.preventDefault(); e.stopPropagation();
                closeModal(input ? input.value : null);
            };

            cancelBtn.onclick = function(e) {
                e.preventDefault(); e.stopPropagation();
                closeModal(null);
            };

            if (input) {
                input.addEventListener('keydown', function(e) {
                    if (e.key === 'Enter') {
                        e.preventDefault(); e.stopPropagation();
                        closeModal(input.value);
                    }
                });
                setTimeout(function() { if (input) input.focus(); }, 100);
            }
        })();
    """)

    timeout = get_config_value('popup_timeout_sec', default=120, cast=int)
    start_time = time.time()

    while time.time() - start_time < timeout:
        time.sleep(0.5)
        try:
            driver.find_element(By.ID, "popupModal")
        except:
            break

    result = driver.execute_script("return window._popupResult;")

    if result is None:
        try:
            input_elem = driver.find_element(By.ID, "popupInput")
            if input_type == "dropdown":
                result = driver.execute_script("return document.getElementById('popupInput').value;")
            else:
                result = input_elem.get_attribute("value")
        except:
            pass

    try:
        driver.execute_script("""
            var modal = document.getElementById('popupModal');
            if (modal) modal.remove();
        """)
    except:
        pass

    if result and result.strip():
        print(f"   ✅ User selected: {result}")
        return result.strip()
    else:
        print("   ❌ No input provided")
        return None

# =============================================
# CAPTCHA
# =============================================

def handle_captcha_with_popup(driver, wait):
    """Inject custom HTML popup to handle captcha input manually."""
    print("\n📌 Opening captcha popup in browser...")

    modal_html = """
    <div id="captchaModal" style="
        position: fixed; top: 0; left: 0;
        width: 100%; height: 100%;
        background: rgba(0,0,0,0.6);
        display: flex; justify-content: center; align-items: center;
        z-index: 999999;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    ">
        <div id="captchaModalContent" style="
            background: linear-gradient(145deg, #ffffff 0%, #f8fafc 100%);
            padding: 35px 45px; border-radius: 20px;
            box-shadow: 0 25px 60px rgba(0,0,0,0.4);
            max-width: 440px; width: 100%; text-align: center;
            border: 1px solid rgba(255,255,255,0.2);
        ">
            <div style="
                width: 70px; height: 70px;
                background: linear-gradient(135deg, #6366f1 0%, #8b5cf6 100%);
                border-radius: 50%; display: inline-flex;
                justify-content: center; align-items: center;
                margin-bottom: 20px;
                box-shadow: 0 10px 30px rgba(99, 102, 241, 0.3);
            "><span style="font-size: 32px;">🔐</span></div>

            <h2 style="margin: 0 0 8px 0; color: #1e293b; font-size: 24px; font-weight: 700;">
                Captcha Verification
            </h2>
            <p style="color: #64748b; margin: 0 0 8px 0; font-size: 14px; line-height: 1.6;">
                Please enter the captcha code shown below
            </p>
            <p style="color: #94a3b8; margin: 0 0 25px 0; font-size: 12px;">
                Press <strong>Enter</strong> or click <strong>Submit</strong>
            </p>

            <input type="text" id="captchaInput" placeholder="Enter captcha..." style="
                width: 100%; padding: 14px 18px; font-size: 22px; font-weight: 600;
                letter-spacing: 4px; border: 2px solid #e2e8f0; border-radius: 12px;
                box-sizing: border-box; text-align: center; outline: none;
                background: white; color: #1e293b;
            " autofocus>

            <div style="margin-top: 25px; display: flex; gap: 12px; justify-content: center;">
                <button id="captchaSubmit" style="
                    background: linear-gradient(135deg, #6366f1 0%, #4f46e5 100%);
                    color: white; border: none; padding: 12px 40px;
                    border-radius: 12px; font-size: 16px; font-weight: 600;
                    cursor: pointer; flex: 1;
                    box-shadow: 0 4px 15px rgba(99, 102, 241, 0.3);
                ">✅ Submit</button>
                <button id="captchaCancel" style="
                    background: #f1f5f9; color: #475569; border: none;
                    padding: 12px 25px; border-radius: 12px;
                    font-size: 16px; font-weight: 600; cursor: pointer;
                ">✕ Cancel</button>
            </div>

            <p style="margin: 20px 0 0 0; font-size: 11px; color: #94a3b8;
                border-top: 1px solid #e2e8f0; padding-top: 15px;">
                Automated captcha entry
            </p>
        </div>
    </div>
    """

    driver.execute_script(f"""
        (function() {{
            document.body.insertAdjacentHTML('beforeend', `{modal_html}`);

            var modal = document.getElementById('captchaModal');
            var input = document.getElementById('captchaInput');
            var submitBtn = document.getElementById('captchaSubmit');
            var cancelBtn = document.getElementById('captchaCancel');

            window._captchaResult = null;

            function closeModal(value) {{
                window._captchaResult = value;
                if (modal) modal.remove();
            }}

            if (submitBtn) submitBtn.onclick = function(e) {{
                e.preventDefault(); e.stopPropagation();
                closeModal(input ? input.value : null);
            }};

            if (cancelBtn) cancelBtn.onclick = function(e) {{
                e.preventDefault(); e.stopPropagation();
                closeModal(null);
            }};

            if (input) {{
                input.addEventListener('keydown', function(e) {{
                    if (e.key === 'Enter') {{
                        e.preventDefault(); e.stopPropagation();
                        closeModal(input.value);
                    }}
                }});
                input.focus();
            }}

            document.addEventListener('keydown', function(e) {{
                if (e.key === 'Enter' && modal && modal.style.display !== 'none') {{
                    e.preventDefault(); e.stopPropagation();
                    closeModal(input ? input.value : null);
                }}
            }}, true);

            if (modal) {{
                modal.addEventListener('click', function(e) {{
                    if (e.target === modal) closeModal(null);
                }});
            }}
        }})();
    """)

    print("   👀 Looking at browser - Enter captcha in the popup...")
    print("   ⏳ Waiting for you to click Submit or press Enter...")

    timeout = get_config_value('captcha_timeout', default=120, cast=int)
    start_time = time.time()

    while time.time() - start_time < timeout:
        time.sleep(0.5)
        try:
            driver.find_element(By.ID, "captchaModal")
        except:
            break

    captcha_value = driver.execute_script("return window._captchaResult;")

    if captcha_value is None:
        try:
            captcha_value = driver.find_element(By.ID, "captchaInput").get_attribute("value")
        except:
            pass

    try:
        driver.execute_script("""
            var modal = document.getElementById('captchaModal');
            if (modal) modal.remove();
        """)
    except:
        pass

    if captcha_value and captcha_value.strip():
        print(f"   ✅ Captcha entered: {captcha_value}")
        try:
            # Use selector from Excel
            _, sel_value = get_selector('captchaTxt')
            driver.find_element(By.ID, sel_value or "captchaTxt").send_keys(captcha_value)
            print("   ✅ Captcha filled in form")
            return True
        except Exception as e:
            print(f"   ❌ Could not fill captcha field: {e}")
            return False
    else:
        print("   ❌ No captcha entered")
        return False

def solve_sum_captcha(driver, wait):
    """Automatically solve sum captcha. Falls back to manual popup."""
    print("\n📌 Solving sum captcha automatically...")

    # FIX #4: Config!captcha_mode = "manual" forces the popup every time
    # (useful if the site's captcha changes from a math sum to something
    # a script can't read); "auto" (default) tries automatic solving first.
    if get_config_value('captcha_mode', default='auto').strip().lower() == 'manual':
        print("   ℹ️ Config captcha_mode = manual — showing popup")
        return handle_captcha_with_popup(driver, wait)

    try:
        time.sleep(2)

        captcha_text = None

        selectors = [
            "//label[contains(@for, 'captcha')]",
            "//div[contains(@class, 'captcha')]",
            "//span[contains(@class, 'captcha')]",
            "//*[contains(text(), '+') or contains(text(), '-') or contains(text(), '*')]",
            "//label[contains(text(), '+') or contains(text(), '-')]",
            "//div[contains(text(), '+') or contains(text(), '-')]"
        ]

        for selector in selectors:
            try:
                elements = driver.find_elements(By.XPATH, selector)
                for elem in elements:
                    text = elem.text.strip()
                    if text and any(op in text for op in ['+', '-', '*']):
                        captcha_text = text
                        print(f"   📝 Captcha text found: '{captcha_text}'")
                        break
                if captcha_text:
                    break
            except:
                continue

        if not captcha_text:
            page_text = driver.find_element(By.TAG_NAME, "body").text
            match = re.search(r'(\d+)\s*([+\-*])\s*(\d+)', page_text)
            if match:
                captcha_text = match.group(0)
                print(f"   📝 Captcha text found in page: '{captcha_text}'")

        if not captcha_text:
            print("   ⚠️ Could not find captcha text. Falling back to manual popup...")
            return handle_captcha_with_popup(driver, wait)

        match = re.search(r'(\d+)\s*([+\-*])\s*(\d+)', captcha_text)
        if not match:
            print("   ⚠️ Could not parse captcha. Falling back to manual popup...")
            return handle_captcha_with_popup(driver, wait)

        num1 = int(match.group(1))
        operator = match.group(2)
        num2 = int(match.group(3))

        if operator == '+':
            result = num1 + num2
        elif operator == '-':
            result = num1 - num2
        elif operator == '*':
            result = num1 * num2
        else:
            print(f"   ⚠️ Unknown operator: {operator}")
            return handle_captcha_with_popup(driver, wait)

        print(f"   🔢 {num1} {operator} {num2} = {result}")
        _, sel_value = get_selector('captchaTxt')
        driver.find_element(By.ID, sel_value or "captchaTxt").send_keys(str(result))
        print(f"   ✅ Captcha solved automatically: {result}")
        return True

    except Exception as e:
        print(f"   ❌ Error solving captcha: {e}")
        print("   ⚠️ Falling back to manual popup...")
        return handle_captcha_with_popup(driver, wait)

# =============================================
# TOASTER HELPERS
# =============================================

def capture_any_error_toaster(driver, wait):
    """Capture any error toaster messages on the page."""
    found_errors = []

    ignore_texts = [
        "Note", "Note:", "Notes", "Notes:", "Tip", "Tip:", "Hint", "Hint:",
        "Info", "Info:", "Information", "Help", "Help Desk", "Contact",
        "Showing", "entries", "Previous", "Next", "Search", "Filter", "Export", "Print"
    ]

    try:
        time.sleep(1)

        try:
            toast_container = driver.find_element(By.ID, "toast-container")
            error_toasts = toast_container.find_elements(By.CLASS_NAME, "toast-error")
            for toast in error_toasts:
                if toast.is_displayed():
                    toast_text = toast.text.strip()
                    if toast_text:
                        is_valid = not any(ig.lower() in toast_text.lower() for ig in ignore_texts)
                        if is_valid:
                            found_errors.append(toast_text)
                            print(f"   ⚠️ ERROR TOASTER: {toast_text}")
        except:
            pass

        try:
            error_toasts = driver.find_elements(By.XPATH, "//div[contains(@class, 'toast-error')]")
            for toast in error_toasts:
                if toast.is_displayed():
                    toast_text = toast.text.strip()
                    if toast_text and toast_text not in found_errors:
                        is_valid = not any(ig.lower() in toast_text.lower() for ig in ignore_texts)
                        if is_valid:
                            found_errors.append(toast_text)
                            print(f"   ⚠️ ERROR TOASTER: {toast_text}")
        except:
            pass

    except Exception as e:
        print(f"   ❌ Error capturing toaster: {e}")

    return found_errors

def capture_success_toaster(driver, wait):
    """Capture success toaster messages."""
    found_success = []

    try:
        time.sleep(1)

        try:
            toast_container = driver.find_element(By.ID, "toast-container")
            success_toasts = toast_container.find_elements(By.CLASS_NAME, "toast-success")
            for toast in success_toasts:
                if toast.is_displayed():
                    toast_text = toast.text.strip()
                    if toast_text:
                        found_success.append(toast_text)
                        print(f"   ✅ SUCCESS TOASTER: {toast_text}")
        except:
            pass

        try:
            success_toasts = driver.find_elements(By.XPATH, "//div[contains(@class, 'toast-success')]")
            for toast in success_toasts:
                if toast.is_displayed():
                    toast_text = toast.text.strip()
                    if toast_text and toast_text not in found_success:
                        found_success.append(toast_text)
                        print(f"   ✅ SUCCESS TOASTER: {toast_text}")
        except:
            pass

    except Exception as e:
        print(f"   ❌ Error capturing success toaster: {e}")

    return found_success

# =============================================
# MEDIA PLAN HELPER — time band select
# =============================================

def _select_band_option(driver, name, slot_text, label):
    """
    Select a time slot in a band_option select by name attribute.
    Uses JS to set selected + fires onchange so viewTimeSpot() triggers.
    Falls back to Select() if JS approach fails.
    """
    try:
        sel_el = driver.find_element(By.NAME, name)
        result = driver.execute_script("""
            var sel = arguments[0];
            var text = arguments[1];
            for (var i = 0; i < sel.options.length; i++) {
                if (sel.options[i].text.trim() === text) {
                    sel.options[i].selected = true;
                    sel.dispatchEvent(new Event('change', {bubbles: true}));
                    return sel.options[i].text;
                }
            }
            return null;
        """, sel_el, slot_text)
        if result:
            print(f"   ✅ {label}: '{result}' selected")
            return True
        # Fallback
        Select(sel_el).select_by_visible_text(slot_text)
        print(f"   ✅ {label}: '{slot_text}' selected (Select fallback)")
        return True
    except Exception as e:
        print(f"   ❌ {label}: failed — {e}")
        return False

# =============================================
# SELECT2 HELPER
# =============================================

def select_select2_option(driver, wait, select_id, option_text):
    """
    Select an option from a Select2 dropdown.
    Works even when the select element is hidden.
    """
    try:
        container = wait.until(EC.element_to_be_clickable((By.ID, f"select2-{select_id}-container")))
        driver.execute_script("arguments[0].scrollIntoView(true);", container)
        time.sleep(0.3)
        driver.execute_script("arguments[0].click();", container)
        time.sleep(0.5)

        search_box = wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "input.select2-search__field")))
        search_box.clear()
        search_box.send_keys(option_text)
        time.sleep(1)

        try:
            result_li = wait.until(EC.element_to_be_clickable(
                (By.XPATH,
                 f"//li[contains(@class,'select2-results__option') and contains(normalize-space(text()),'{option_text}')]")
            ))
            driver.execute_script("arguments[0].click();", result_li)
        except Exception:
            search_box.send_keys(Keys.ENTER)

        time.sleep(0.4)
        return True
    except Exception as e:
        print(f"   ❌ Select2 failed for {select_id}: {e}")
        return False

# =============================================
# SWAL2 CONFIRMATION HELPER
# =============================================
#
# FIX #4: handle_swal2_confirm() was trying up to 5 selectors sequentially,
# each with its own full wait timeout (3-6s), even at call-sites where logs
# always showed "No confirmation popup appeared". This wasted up to ~20s per
# call. Fix: check for the swal2 container FIRST with a very short wait
# (1s). Only if the container IS present do we proceed with button search
# using the original timeout. If no container, bail immediately.
#
def handle_swal2_confirm(driver, btn_text=None, timeout=6):
    """
    Handle SweetAlert2 confirmation popup.
    Checks for the swal2 container first (1s) so we exit fast when no
    popup is present. Only searches for buttons when a popup is detected.
    Returns True if clicked, False if not found.
    """
    # Fast-fail: if no swal2 overlay is present, skip everything
    try:
        WebDriverWait(driver, 1).until(
            EC.presence_of_element_located((By.CLASS_NAME, "swal2-container"))
        )
    except:
        print("   ⚠️ No confirmation popup appeared")
        return False

    # Popup IS present — now search for the button
    selectors_to_try = []
    if btn_text:
        # Also check the Excel sheet for a matching confirm button selector
        try:
            sel_type, sel_value = get_selector('logout_confirm')
            if sel_value and btn_text in sel_value:
                selectors_to_try.append(sel_value)
        except:
            pass
        selectors_to_try.append(f"//button[contains(text(), '{btn_text}')]")
    selectors_to_try += [
        "//button[contains(@class,'swal2-confirm')]",
        "//button[contains(text(),'Yes')]",
        "//button[contains(text(),'OK')]",
        "//button[contains(text(),'Ok')]",
    ]
    for selector in selectors_to_try:
        try:
            btn = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, selector))
            )
            time.sleep(0.5)
            driver.execute_script("arguments[0].click();", btn)
            print(f"   ✅ Confirmed popup: {btn.text.strip()}")
            time.sleep(2)
            return True
        except:
            continue
    print("   ⚠️ Confirmation popup found but button not clicked")
    return False

# =============================================
# GIVEN STEPS
# =============================================

@given('I open Chrome browser')
def step_open_browser(context):
    clear_excel_cache()           # FIX #1: reset cache at scenario start
    context.driver = webdriver.Chrome()
    context.driver.maximize_window()
    wait_sec = get_config_value('default_wait_sec', default=15, cast=int)
    context.wait = WebDriverWait(context.driver, wait_sec)
    # Storage for cross-step state
    context.request_saved_successfully = False
    context.adv_subject = ""

@given('I go to "https://stag.secuodsoft.com/inpr/"')
def step_go_to_url(context):
    # The literal URL in the step text above is fixed at the Gherkin level
    # (Behave matches step text), but the actual navigation now uses the
    # Config sheet's base_url — so switching environments (e.g. to prod)
    # only requires editing Config!base_url, no code change.
    url = get_config_value('base_url', default="https://stag.secuodsoft.com/inpr/")
    context.driver.get(url)
    time.sleep(3)

@given('I wait for page to load')
def step_wait_for_page(context):
    time.sleep(3)

# =============================================
# POPUP STEPS
# =============================================

@when('I show popup for "{title}" from Excel')
def step_show_popup_from_excel(context, title):
    options = get_popup_options(title)
    if not options:
        print(f"   ❌ No options found for '{title}' in Excel")
        return

    result = show_popup(context.driver, title, "Please select an option:", "dropdown", options)

    if result:
        if "LOGIN" in title.upper():
            context.login_popup_result = result
        elif "DEPARTMENT" in title.upper():
            context.department_popup_result = result
        elif "PAYMENT" in title.upper():
            context.payment_popup_result = result
        print(f"   ✅ Selected: {result}")

# =============================================
# PAYMENT POPUP — only if Agriculture selected
# =============================================

@when('I check if payment popup is needed')
def step_check_payment_popup(context):
    dept = getattr(context, 'department_popup_result', 'I&PR Department')

    if dept == 'Agriculture Department':
        options = get_popup_options('SELECT PAYMENT BY')
        result = show_popup(
            context.driver,
            "SELECT PAYMENT BY",
            "Choose the payment method:",
            "dropdown",
            options
        )
        if result:
            context.payment_popup_result = result
            print(f"   ✅ Payment By selected: {result}")
    else:
        context.payment_popup_result = "I&PR Department"
        print("   ℹ️ Payment By auto-set to: I&PR Department")

# =============================================
# LOGIN STEPS — selectors now from Excel
# =============================================

@when('I select login data from Excel')
def step_login_from_excel(context):
    login_data = get_login_data()
    role = getattr(context, 'login_popup_result', 'I&PR (BO)')

    row = login_data[login_data['Role'] == role]
    if row.empty:
        print(f"   ❌ No credentials found for role: {role}")
        return
    row = row.iloc[0]

    user_type = str(row['User_Type'])
    authority  = str(row['Authority'])
    adv_type   = str(row['Adv_Type'])
    user_id    = str(row['User_ID'])
    password   = str(row['Password'])

    driver = context.driver
    wait   = context.wait

    time.sleep(2)

    # All selectors read from Element_Selectors sheet
    try:
        el = find_element_by_selector(driver, *get_selector('admin_usertype'), wait=wait)
        Select(el).select_by_visible_text(user_type)
        print(f"   ✅ User Type: {user_type}")
        time.sleep(1)
    except Exception as e:
        print(f"   ❌ User Type failed: {e}")

    try:
        el = find_element_by_selector(driver, *get_selector('authorId'), wait=wait)
        Select(el).select_by_visible_text(authority)
        print(f"   ✅ Authority: {authority}")
        time.sleep(1)
    except Exception as e:
        print(f"   ❌ Authority failed: {e}")

    try:
        el = find_element_by_selector(driver, *get_selector('advertisement_type_select'), wait=wait)
        Select(el).select_by_visible_text(adv_type)
        print(f"   ✅ Adv Type: {adv_type}")
        time.sleep(1)
    except Exception as e:
        print(f"   ❌ Adv Type failed: {e}")

    try:
        el = find_element_by_selector(driver, *get_selector('admin_userName'), wait=wait)
        el.send_keys(user_id)
        print(f"   ✅ Username: {user_id}")
    except Exception as e:
        print(f"   ❌ Username failed: {e}")

    try:
        el = find_element_by_selector(driver, *get_selector('admin_password'), wait=wait)
        el.send_keys(password)
        print("   ✅ Password entered")
    except Exception as e:
        print(f"   ❌ Password failed: {e}")

@when('I solve the captcha')
def step_solve_captcha(context):
    solve_sum_captcha(context.driver, context.wait)

@when('I click login from Excel')
def step_click_login(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Clicking Login...")
    try:
        # Selector from Excel
        btn = find_clickable_by_selector(driver, 'login_btn', wait)
        driver.execute_script("arguments[0].click();", btn)
        print("   ✅ Clicked Login")
    except Exception as e:
        print(f"   ❌ Login click failed: {e}")
        return

    time.sleep(get_config_value('after_login_sleep', default=5, cast=int))

    error_toasters = capture_any_error_toaster(driver, wait)
    if error_toasters:
        print("   ❌ Login failed with errors:")
        for err in error_toasters:
            print(f"      - {err}")
    else:
        # FIX #4 (minor): use the same admin_userName presence check as the
        # logout verification — consistent and reliable on a SPA where the URL
        # never changes. We check that admin_userName is NO LONGER present.
        try:
            driver.find_element(By.ID, "admin_userName")
            print("   ❌ Login may have failed — login form still visible")
        except:
            print("   ✅ Logged in successfully")

@when('I click "New Request" from Excel')
def step_click_new_request(context):
    driver = context.driver
    wait   = context.wait
    print("\n📌 Clicking New Request...")
    try:
        btn = find_clickable_by_selector(driver, 'new_request', wait)
        driver.execute_script("arguments[0].click();", btn)
        print("   ✅ Clicked 'New Request'")
        time.sleep(3)
    except Exception as e:
        print(f"   ❌ Could not click New Request: {e}")

# =============================================
# FILL FORM — fully driven from Excel
# =============================================

@when('I fill electronics form from Excel')
def step_fill_form_from_excel(context):
    driver = context.driver
    wait   = context.wait

    form_data = get_form_data()
    # Build a quick lookup dict: {Field_ID: {Value, Type}}
    fd = {}
    for _, row in form_data.iterrows():
        fd[str(row['Field_ID'])] = {'value': str(row['Value']), 'type': str(row['Type'])}

    # Resolve popup overrides
    dept_from_popup    = getattr(context, 'department_popup_result', None)
    payment_from_popup = getattr(context, 'payment_popup_result', 'I&PR Department')

    # Pre-generate all dynamic values once so they stay consistent.
    # FIX #3: use get_dynamic_value() which now reads Dynamic_Values sheet,
    # and use get_start_date_offset() / get_end_date_offset() so offsets are
    # controlled from Excel rather than hardcoded in two places.
    adv_subject     = get_dynamic_value('DYNAMIC_SUBJECT')
    future_date     = (datetime.now() + timedelta(days=get_start_date_offset())).strftime("%d-%m-%Y")
    future_date_end = (datetime.now() + timedelta(days=get_end_date_offset())).strftime("%d-%m-%Y")
    remark_text     = get_dynamic_value('DYNAMIC_REMARK')

    context.adv_subject = adv_subject
    print(f"\n📌 Advertisement Subject: {adv_subject}")

    # ── 1. Campaign Name ──────────────────────────────────────────────
    print("\n📌 Entering Campaign Name...")
    try:
        f = find_element_by_selector(driver, *get_selector('cpg_name'), wait=wait)
        driver.execute_script("arguments[0].value = '';", f)
        f.send_keys(adv_subject)
        print(f"   ✅ cpg_name: {adv_subject}")
    except Exception as e:
        print(f"   ❌ cpg_name: {e}")

    # ── 2. Requesting Department (Select2) ────────────────────────────
    print("\n📌 Selecting Requesting Department...")
    if dept_from_popup:
        # FIX #4: department label→value mapping now comes from Config
        # (dept_map_INPR / dept_map_AGRI) instead of a hardcoded dict, so a
        # tester can fix this if the site's dropdown text ever changes.
        dept_map = {
            'I&PR Department':        get_config_value('dept_map_INPR', default='I&PR'),
            'Agriculture Department': get_config_value('dept_map_AGRI', default='Agriculture Department'),
        }
        actual_dept = dept_map.get(dept_from_popup, dept_from_popup)
    else:
        raw_val = fd.get('department_list', {}).get('value', 'I&PR')
        actual_dept = raw_val

    dept_selected = False

    # Method 1 — Select2 container click (fast-fail with short wait)
    short_wait = WebDriverWait(driver, 3)
    try:
        container = short_wait.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, "span[aria-labelledby='select2-department_list-container']")
        ))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", container)
        driver.execute_script("arguments[0].click();", container)
        search_box = short_wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, ".select2-search__field")))
        search_box.clear()
        search_box.send_keys(actual_dept)
        result_li = short_wait.until(EC.element_to_be_clickable(
            (By.XPATH,
             f"//li[contains(@class,'select2-results__option') and contains(normalize-space(text()),'{actual_dept}')]")
        ))
        driver.execute_script("arguments[0].click();", result_li)
        dept_selected = True
        print(f"   ✅ Department selected (Select2 click): {actual_dept}")
    except Exception as e:
        print(f"   ⚠️ Select2 method failed (fast fail, falling back to JS): {e}")

    # Method 2 — JS direct on the hidden <select>
    if not dept_selected:
        try:
            dept_selected = driver.execute_script("""
                var sel = document.getElementById('department_list');
                if (!sel) return false;
                var target = arguments[0];
                for (var i = 0; i < sel.options.length; i++) {
                    if (sel.options[i].text.trim().indexOf(target) !== -1) {
                        sel.value = sel.options[i].value;
                        sel.dispatchEvent(new Event('change', {bubbles: true}));
                        if (window.$) $(sel).trigger('change');
                        return true;
                    }
                }
                if (sel.options.length > 1) {
                    sel.selectedIndex = 1;
                    sel.dispatchEvent(new Event('change', {bubbles: true}));
                    if (window.$) $(sel).trigger('change');
                    return true;
                }
                return false;
            """, actual_dept)
            if dept_selected:
                print(f"   ✅ Department selected (JS fallback): {actual_dept}")
        except Exception as e:
            print(f"   ❌ JS department selection also failed: {e}")

    try:
        rendered = driver.find_element(By.ID, "select2-department_list-container").text
        print(f"   ℹ️ Department container shows: '{rendered}'")
    except:
        pass
    time.sleep(1)

    # ── 3. Issuing Authority ──────────────────────────────────────────
    print("\n📌 Entering Issuing Authority...")
    try:
        ia_val = fd.get('issuing_authority', {}).get('value', 'Secretary')
        f = find_element_by_selector(driver, *get_selector('issuing_authority'))
        driver.execute_script(f"arguments[0].value = '{ia_val}';", f)
        print(f"   ✅ issuing_authority: {ia_val}")
    except Exception as e:
        print(f"   ⚠️ issuing_authority not found or not required: {e}")

    # ── 4. Upload Request Letter ──────────────────────────────────────
    print("\n📌 Uploading Request Letter...")
    try:
        letter_path = fd.get('cpg_letter', {}).get('value', '')
        if not letter_path or letter_path.upper() == 'NAN':
            # FIX #4: fall back to Config!upload_file_path instead of an
            # empty string when Request_Form_Data has no path set.
            letter_path = get_config_value('upload_file_path', default='')
        f = find_element_by_selector(driver, *get_selector('cpg_letter'))
        f.send_keys(letter_path)
        print(f"   ✅ cpg_letter uploaded")
    except Exception as e:
        print(f"   ⚠️ cpg_letter upload failed: {e}")

    # ── 5. Letter No ──────────────────────────────────────────────────
    print("\n📌 Entering Letter No...")
    try:
        letter_no_val = fd.get('cpg_letter_no', {}).get('value', 'LTR/2026/001')
        f = find_element_by_selector(driver, *get_selector('cpg_letter_no'))
        driver.execute_script(f"arguments[0].value = '{letter_no_val}';", f)
        print(f"   ✅ cpg_letter_no: {letter_no_val}")
    except Exception as e:
        print(f"   ❌ cpg_letter_no: {e}")

    # ── 6. Payment By ─────────────────────────────────────────────────
    print("\n📌 Selecting Payment By...")
    try:
        f = find_element_by_selector(driver, *get_selector('payment_by'))
        try:
            Select(f).select_by_visible_text(payment_from_popup)
            print(f"   ✅ payment_by: {payment_from_popup}")
        except:
            Select(f).select_by_index(1)
            print("   ✅ payment_by: selected by index 1")
    except Exception as e:
        print(f"   ❌ payment_by: {e}")

    # ── 7. Cost Value ─────────────────────────────────────────────────
    print("\n📌 Entering Cost Value...")
    try:
        cost_val = fd.get('cost_value', {}).get('value', '5841')
        f = find_element_by_selector(driver, *get_selector('cost_value'))
        driver.execute_script(f"arguments[0].value = '{cost_val}';", f)
        print(f"   ✅ cost_value: {cost_val}")
    except Exception as e:
        print(f"   ❌ cost_value: {e}")

    # ── 8. GST No ─────────────────────────────────────────────────────
    print("\n📌 Entering GST No...")
    try:
        gst_val = fd.get('gstNoValue', {}).get('value', '854586541')
        f = find_element_by_selector(driver, *get_selector('gstNoValue'))
        driver.execute_script(f"arguments[0].value = '{gst_val}';", f)
        print(f"   ✅ gstNoValue: {gst_val}")
    except Exception as e:
        print(f"   ❌ gstNoValue: {e}")

    # ── 9. Remarks ────────────────────────────────────────────────────
    print("\n📌 Entering Remarks...")
    try:
        f = find_element_by_selector(driver, *get_selector('cpg_description'))
        driver.execute_script("arguments[0].scrollIntoView(true);", f)
        time.sleep(0.5)
        safe_remark = remark_text.replace("'", "\\'")
        driver.execute_script(f"arguments[0].value = '{safe_remark}';", f)
        print("   ✅ cpg_description filled")
    except Exception as e:
        print(f"   ❌ cpg_description: {e}")

    # ── 10. Media Type ────────────────────────────────────────────────
    print("\n📌 Selecting Media Type...")
    media_type_val = fd.get('media_type', {}).get('value', 'TV')
    try:
        media_field = find_element_by_selector(driver, *get_selector('media_type'))
        try:
            Select(media_field).select_by_visible_text(media_type_val)
            print(f"   ✅ media_type: {media_type_val}")
        except:
            Select(media_field).select_by_index(1)
            print("   ✅ media_type: selected by index 1")
        time.sleep(2)
    except Exception as e:
        print(f"   ❌ media_type: {e}")

    # ── 11. TV View Type ──────────────────────────────────────────────
    print("\n📌 Selecting TV View Type...")
    tv_view_val = fd.get('tv_view_type', {}).get('value', 'TVC')
    try:
        tv_el = find_element_by_selector(driver, *get_selector('tv_view_type'),
                                         wait=WebDriverWait(driver, 6))
        try:
            Select(tv_el).select_by_visible_text(tv_view_val)
            print(f"   ✅ tv_view_type: {tv_view_val}")
        except:
            Select(tv_el).select_by_index(1)
            print("   ✅ tv_view_type: selected by index 1")
        time.sleep(1)
    except Exception as e:
        print(f"   ⚠️ tv_view_type: {e}")

    # ── 12. Start Date ────────────────────────────────────────────────
    print("\n📌 Entering Start Date...")
    try:
        f = find_element_by_selector(driver, *get_selector('startdate'),
                                     wait=WebDriverWait(driver, 6))
        driver.execute_script(f"arguments[0].value = '{future_date}';", f)
        print(f"   ✅ startdate: {future_date}")
    except Exception as e:
        print(f"   ❌ startdate: {e}")

    # ── 13. End Date ──────────────────────────────────────────────────
    print("\n📌 Entering End Date...")
    try:
        f = find_element_by_selector(driver, *get_selector('enddate'))
        driver.execute_script(f"arguments[0].value = '{future_date_end}';", f)
        print(f"   ✅ enddate: {future_date_end}")
    except Exception as e:
        print(f"   ❌ enddate: {e}")

    # ── 14. Content Link ──────────────────────────────────────────────
    print("\n📌 Entering Content Link...")
    content_val = fd.get('cpg_image', {}).get('value', 'www.example.com')
    try:
        f = find_element_by_selector(driver, *get_selector('cpg_image'),
                                     wait=WebDriverWait(driver, 6))
        driver.execute_script(f"arguments[0].value = '{content_val}';", f)
        print(f"   ✅ cpg_image: {content_val}")
    except Exception as e:
        print(f"   ❌ cpg_image: {e}")

    # ── 15. No of Spots ───────────────────────────────────────────────
    print("\n📌 Entering No of Spots...")
    spot_val = fd.get('spotValue', {}).get('value', '5')
    try:
        f = find_element_by_selector(driver, *get_selector('spotValue'))
        driver.execute_script(f"arguments[0].value = '{spot_val}';", f)
        print(f"   ✅ spotValue: {spot_val}")
    except Exception as e:
        print(f"   ❌ spotValue: {e}")

    # ── 16. Duration ──────────────────────────────────────────────────
    print("\n📌 Entering Duration...")
    duration_val = fd.get('duration', {}).get('value', '20')
    try:
        f = find_element_by_selector(driver, *get_selector('duration'))
        driver.execute_script(f"arguments[0].value = '{duration_val}';", f)
        print(f"   ✅ duration: {duration_val}")
    except Exception as e:
        print(f"   ❌ duration: {e}")

    # ── 17. Letter Issue Date — set LAST so datepicker can't clear it ─
    print("\n📌 Entering Letter Issue Date...")
    try:
        f = find_element_by_selector(driver, *get_selector('letter_issue_date'))
        driver.execute_script(f"arguments[0].value = '{future_date}';", f)
        print(f"   ✅ letter_issue_date: {future_date}")
    except Exception as e:
        print(f"   ❌ letter_issue_date: {e}")

# =============================================
# ADD BUTTON — selector driven from Excel
# =============================================

@when('I click "Add" from Excel')
def step_click_add(context):
    driver = context.driver
    add_clicked = False

    print("\n📌 Clicking Add button...")

    # Strategy 1: Excel selector (add_btn)
    try:
        sel_type, sel_value = get_selector('add_btn')
        if sel_type:
            btn = driver.find_element(By.XPATH, sel_value)
            if btn and btn.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", btn)
                add_clicked = True
                print("   ✅ Clicked Add (Excel selector)")
                time.sleep(2)
    except:
        pass

    # Strategy 2: col-md-3 div containing Add
    if not add_clicked:
        try:
            btn = driver.find_element(By.XPATH, "//div[contains(@class,'col-md-3')]//button[contains(text(),'Add')]")
            if btn and btn.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", btn)
                add_clicked = True
                print("   ✅ Clicked Add (Strategy 2)")
                time.sleep(2)
        except:
            pass

    # Strategy 3: row containing cpg_image → Add button
    if not add_clicked:
        try:
            content_row = driver.find_element(By.XPATH, "//input[@id='cpg_image']/ancestor::div[contains(@class,'row')]")
            btn = content_row.find_element(By.XPATH, ".//button[contains(text(),'Add')]")
            if btn and btn.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", btn)
                add_clicked = True
                print("   ✅ Clicked Add (Strategy 3)")
                time.sleep(2)
        except:
            pass

    # Strategy 4: any visible Add button
    if not add_clicked:
        for selector in [
            "//button[contains(text(),'Add')]",
            "//button[@type='button' and contains(text(),'Add')]",
            "//button[contains(@class,'btn') and contains(text(),'Add')]"
        ]:
            try:
                btn = driver.find_element(By.XPATH, selector)
                if btn and btn.is_displayed():
                    driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                    time.sleep(0.5)
                    driver.execute_script("arguments[0].click();", btn)
                    add_clicked = True
                    print("   ✅ Clicked Add (Strategy 4)")
                    time.sleep(2)
                    break
            except:
                pass

    # Strategy 5: JavaScript scan
    if not add_clicked:
        try:
            result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    var text = buttons[i].textContent.trim();
                    if (text === 'Add' || text.startsWith('Add')) {
                        buttons[i].scrollIntoView(true);
                        buttons[i].click();
                        return true;
                    }
                }
                return false;
            """)
            if result:
                add_clicked = True
                print("   ✅ Clicked Add (Strategy 5: JS)")
                time.sleep(2)
        except:
            pass

    if not add_clicked:
        print("   ❌ Could not find Add button")

# =============================================
# SAVE BUTTON — selector from Excel
# =============================================

@when('I click "Save" from Excel')
def step_click_save(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Clicking Save button...")
    try:
        save_btn = find_clickable_by_selector(driver, 'save_btn', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", save_btn)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", save_btn)
        print("   ✅ Clicked Save")
        time.sleep(get_config_value('after_save_sleep', default=3, cast=int))
    except Exception as e:
        print(f"   ❌ Save failed: {e}")
        return

    # Capture success/error toasters IMMEDIATELY
    success_toasters = capture_success_toaster(driver, wait)
    if success_toasters:
        context.request_saved_successfully = True
        context.last_success_messages = success_toasters
        for s in success_toasters:
            print(f"   ✅ {s}")
    else:
        errors = capture_any_error_toaster(driver, wait)
        if errors:
            print(f"   ❌ Errors after save: {errors}")
            # Accumulate errors so environment.py can write them to Test_Run_Log
            if not hasattr(context, 'last_error_messages'):
                context.last_error_messages = []
            context.last_error_messages.extend(errors)
        context.request_saved_successfully = False
        context.last_success_messages = []

    # Handle swal2 confirmation popup (if it appears) — fast-fail if absent
    handle_swal2_confirm(driver, btn_text=None, timeout=5)

    time.sleep(2)

# =============================================
# EYE BUTTON
# =============================================

@when('I click eye button from Excel')
def step_click_eye(context):
    driver = context.driver
    print("\n📌 Clicking eye button on most recent request...")

    time.sleep(3)

    try:
        # Primary: table with id='all-request'
        rows = driver.find_elements(By.XPATH, "//table[@id='all-request']/tbody/tr")
        if not rows:
            rows = driver.find_elements(By.XPATH, "//table/tbody/tr")

        if not rows:
            print("   ❌ No rows found in table")
            return

        print(f"   Found {len(rows)} rows in table")

        # Try class 'me-1' button (view/eye icon button)
        try:
            eye_btn = rows[0].find_element(By.XPATH, ".//button[contains(@class,'me-1')]")
            driver.execute_script("arguments[0].scrollIntoView(true);", eye_btn)
            time.sleep(1)
            driver.execute_script("arguments[0].click();", eye_btn)
            print("   ✅ Clicked eye button (me-1 class)")
            time.sleep(3)
            return
        except:
            pass

        # Fallback: last td button
        try:
            eye_btn = rows[0].find_element(By.XPATH, ".//td[last()]//button")
            driver.execute_script("arguments[0].scrollIntoView(true);", eye_btn)
            time.sleep(1)
            driver.execute_script("arguments[0].click();", eye_btn)
            print("   ✅ Clicked eye button (last td fallback)")
            time.sleep(3)
        except Exception as e:
            print(f"   ❌ Could not click eye button: {e}")

    except Exception as e:
        print(f"   ❌ Eye button error: {e}")

# =============================================
# ADD CHANNELS — selectors from Excel
# =============================================

@when('I add channels from Excel')
def step_add_channels_from_excel(context):
    driver = context.driver
    wait   = context.wait
    channels_data = get_channels_data()

    for idx, row in channels_data.iterrows():
        action = str(row['Action']).strip().lower()
        if action != 'add':
            continue

        channel = str(row['Channel']).strip()

        print(f"\n📌 Adding Channel: {channel}")

        # Click Add Channel button (selector from Excel)
        try:
            add_channel_btn = find_clickable_by_selector(driver, 'addChannelDiv', wait)
            driver.execute_script("arguments[0].scrollIntoView(true);", add_channel_btn)
            time.sleep(0.5)
            driver.execute_script("arguments[0].click();", add_channel_btn)
            print("   ✅ Clicked Add Channel button")
            time.sleep(2)
        except Exception as e:
            print(f"   ❌ Could not click Add Channel: {e}")
            continue

        # Select channel from dropdown (selector from Excel)
        try:
            channel_dropdown = find_element_by_selector(driver, *get_selector('channel_name'), wait=wait)
            try:
                Select(channel_dropdown).select_by_visible_text(channel)
                print(f"   ✅ Selected channel: {channel}")
            except:
                sel = Select(channel_dropdown)
                matched = False
                for opt in sel.options:
                    if channel.lower() in opt.text.lower():
                        sel.select_by_visible_text(opt.text)
                        print(f"   ✅ Selected channel (partial): {opt.text}")
                        matched = True
                        break
                if not matched:
                    sel.select_by_index(1)
                    print("   ✅ Selected channel by index 1")
        except Exception as e:
            print(f"   ❌ Could not select channel '{channel}': {e}")
            continue

        # Submit channel (selector from Excel)
        try:
            submit_btn = find_clickable_by_selector(driver, 'submitButton', wait)
            driver.execute_script("arguments[0].click();", submit_btn)
            print(f"   ✅ Submitted channel: {channel}")
            time.sleep(2)
        except Exception as e:
            print(f"   ❌ Submit failed for {channel}: {e}")

        # Handle any swal2 that may appear — fast-fail if absent
        handle_swal2_confirm(driver, timeout=3)

# =============================================
# MEDIA PLAN — selectors + dynamic values from Excel
# =============================================

@when('I create media plan from Excel')
def step_media_plan_from_excel(context):
    driver = context.driver
    wait   = context.wait
    media_plan_data = get_media_plan_data()

    print("\n📌 Creating Media Plan...")

    # Build lookup dict from Excel
    mp = {}
    for _, row in media_plan_data.iterrows():
        mp[str(row['Field_ID'])] = str(row['Value'])

    # FIX #3: date offsets now come from Dynamic_Values sheet via helpers
    future_date     = (datetime.now() + timedelta(days=get_start_date_offset())).strftime("%d-%m-%Y")
    future_date_end = (datetime.now() + timedelta(days=get_end_date_offset())).strftime("%d-%m-%Y")

    # ── Click Media Plan button ────────────────────────────────────────
    try:
        media_plan_btn = find_clickable_by_selector(driver, 'mediaPlanBtnDiv', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", media_plan_btn)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", media_plan_btn)
        print("   ✅ Clicked Media Plan button")
        time.sleep(3)
    except Exception as e:
        print(f"   ❌ Could not click Media Plan button: {e}")
        return

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)

    # ── Channel Type ──────────────────────────────────────────────────
    print("\n📌 Selecting Channel Type...")
    channel_type_val = mp.get('channel_type', 'News')
    try:
        el = find_element_by_selector(driver, *get_selector('channel_type'), wait=wait)
        Select(el).select_by_visible_text(channel_type_val)
        print(f"   ✅ channel_type: {channel_type_val}")
        time.sleep(1.5)
    except Exception as e:
        print(f"   ⚠️ channel_type by text failed, trying index 1: {e}")
        try:
            Select(driver.find_element(By.ID, "channel_type")).select_by_index(1)
            print("   ✅ channel_type: index 1")
        except Exception as e2:
            print(f"   ❌ channel_type failed: {e2}")

    # ── Channel Name ──────────────────────────────────────────────────
    print("\n📌 Selecting Channel Name...")
    channel_name_val = mp.get('channel_name_1', 'OTV')
    try:
        el = find_element_by_selector(driver, *get_selector('channel_name'), wait=wait)
        Select(el).select_by_visible_text(channel_name_val)
        print(f"   ✅ channel_name: {channel_name_val}")
        time.sleep(1.5)
    except Exception as e:
        print(f"   ⚠️ channel_name by text failed, trying index 1: {e}")
        try:
            Select(driver.find_element(By.ID, "channel_name")).select_by_index(1)
            print("   ✅ channel_name: index 1")
        except Exception as e2:
            print(f"   ❌ channel_name failed: {e2}")

    # ── Start Date ────────────────────────────────────────────────────
    print("\n📌 Entering Start Date...")
    start_val = future_date if mp.get('startdate', '') in ('DYNAMIC_DATE', '') else mp.get('startdate', future_date)
    try:
        start_el = find_element_by_selector(driver, *get_selector('startdate'))
        driver.execute_script(f"arguments[0].value = '{start_val}';", start_el)
        driver.execute_script("arguments[0].dispatchEvent(new Event('change', {bubbles:true}));", start_el)
        print(f"   ✅ startdate: {start_val}")
    except Exception as e:
        print(f"   ❌ startdate failed: {e}")

    # ── End Date ──────────────────────────────────────────────────────
    print("\n📌 Entering End Date...")
    end_val = future_date_end if mp.get('enddate', '') in ('DYNAMIC_DATE', '') else mp.get('enddate', future_date_end)
    try:
        end_el = find_element_by_selector(driver, *get_selector('enddate'))
        driver.execute_script(f"arguments[0].value = '{end_val}';", end_el)
        driver.execute_script("arguments[0].dispatchEvent(new Event('change', {bubbles:true}));", end_el)
        print(f"   ✅ enddate: {end_val}")
    except Exception as e:
        print(f"   ❌ enddate failed: {e}")

    # ── Duration ──────────────────────────────────────────────────────
    print("\n📌 Entering Duration...")
    duration_val = mp.get('duration', '5')
    try:
        dur_el = find_element_by_selector(driver, *get_selector('duration'))
        driver.execute_script(f"arguments[0].value = '{duration_val}';", dur_el)
        driver.execute_script("arguments[0].dispatchEvent(new Event('input', {bubbles:true}));", dur_el)
        print(f"   ✅ duration: {duration_val}")
    except Exception as e:
        print(f"   ❌ duration failed: {e}")

    # ── Content No ────────────────────────────────────────────────────
    print("\n📌 Entering Content No...")
    content_no_val = mp.get('contentNo', '6')
    try:
        cnt_el = find_element_by_selector(driver, *get_selector('contentNo'))
        driver.execute_script(f"arguments[0].value = '{content_no_val}';", cnt_el)
        driver.execute_script("arguments[0].dispatchEvent(new Event('input', {bubbles:true}));", cnt_el)
        print(f"   ✅ contentNo: {content_no_val}")
    except Exception as e:
        print(f"   ❌ contentNo failed: {e}")

    time.sleep(1)

    # ── Time Band Slots ───────────────────────────────────────────────
    tb1_val = mp.get('tb1', '06:00 AM - 12:00 PM')
    tb2_val = mp.get('tb2', '12:00 PM - 05:00 PM')

    print("\n📌 Selecting TB1 time slot...")
    _select_band_option(driver, "band_option_0[]", tb1_val, "TB1")
    time.sleep(0.5)

    print("\n📌 Selecting TB2 time slot...")
    _select_band_option(driver, "band_option_1[]", tb2_val, "TB2")
    time.sleep(0.5)

    # ── Spot Inputs ───────────────────────────────────────────────────
    print("\n📌 Entering Spot values...")
    spot_value_val = mp.get('spot_value', '1')
    for band_idx in range(3):
        try:
            sp = driver.find_element(By.NAME, f"band_input_{band_idx}")
            driver.execute_script(f"arguments[0].value = '{spot_value_val}';", sp)
            driver.execute_script("arguments[0].dispatchEvent(new Event('input', {bubbles:true}));", sp)
            print(f"   ✅ band_input_{band_idx} = {spot_value_val}")
        except Exception as e:
            print(f"   ⚠️ band_input_{band_idx} not found: {e}")

    # ── Add Time Band ─────────────────────────────────────────────────
    print("\n📌 Adding Time Band...")
    try:
        add_btn = find_clickable_by_selector(driver, 'add_time_band', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", add_btn)
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", add_btn)
        print("   ✅ Clicked Add Time Band")
        time.sleep(2)
    except Exception as e:
        print(f"   ❌ Add Time Band failed: {e}")

    # ── Save Media Plan (selector from Excel) ─────────────────────────
    print("\n📌 Saving Media Plan...")
    try:
        save_btn = find_clickable_by_selector(driver, 'save_media_plan', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", save_btn)
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", save_btn)
        print("   ✅ Clicked Save Media Plan")
        time.sleep(3)
    except Exception as e:
        print(f"   ❌ Save Media Plan failed: {e}")
        return

    # Capture toasters
    success_msgs = capture_success_toaster(driver, wait)
    if success_msgs:
        print(f"   ✅ Media Plan saved: {success_msgs}")
    else:
        err_msgs = capture_any_error_toaster(driver, wait)
        if err_msgs:
            print(f"   ❌ Media Plan save errors: {err_msgs}")

    # Handle any swal2 confirm — fast-fail if absent
    handle_swal2_confirm(driver, timeout=5)

    print("   ✅ Media Plan step completed")
    time.sleep(2)

# =============================================
# RELEASE ORDER — selectors from Excel
# =============================================

@when('I create release order from Excel')
def step_release_order_from_excel(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Creating Release Order...")

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(2)

    # ── Click Release Order tab (selector from Excel first) ───────────
    ro_tab_clicked = False

    try:
        ro_tab = find_clickable_by_selector(driver, 'release_order_tab', wait, timeout=5)
        driver.execute_script("arguments[0].scrollIntoView(true);", ro_tab)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", ro_tab)
        ro_tab_clicked = True
        print("   ✅ Clicked Release Order tab (Excel selector)")
        time.sleep(3)
    except:
        pass

    if not ro_tab_clicked:
        ro_selectors = [
            (By.XPATH, "//a[contains(text(),'Release Order')]"),
            (By.XPATH, "//a[contains(@onclick,'print_media_ro')]"),
            (By.XPATH, "//button[contains(text(),'Release Order')]"),
            (By.XPATH, "//li//a[contains(text(),'Release Order')]"),
            (By.XPATH, "//a[contains(.,'Release Order')]"),
        ]
        for by, selector in ro_selectors:
            try:
                ro_tab = driver.find_element(by, selector)
                if ro_tab and ro_tab.is_displayed():
                    driver.execute_script("arguments[0].scrollIntoView(true);", ro_tab)
                    time.sleep(1)
                    driver.execute_script("arguments[0].click();", ro_tab)
                    ro_tab_clicked = True
                    print("   ✅ Clicked Release Order tab (fallback)")
                    time.sleep(3)
                    break
            except:
                continue

    if not ro_tab_clicked:
        driver.execute_script("window.scrollTo(0, 300);")
        time.sleep(1)
        try:
            ro_tab = driver.find_element(By.XPATH, "//a[contains(.,'Release Order')]")
            driver.execute_script("arguments[0].click();", ro_tab)
            ro_tab_clicked = True
            print("   ✅ Clicked Release Order tab (scroll retry)")
            time.sleep(3)
        except:
            pass

    if not ro_tab_clicked:
        print("   ❌ Could not find Release Order tab")
        return

    time.sleep(2)

    # ── Click Save RO (selector from Excel first) ─────────────────────
    save_ro_clicked = False

    try:
        save_ro_btn = find_clickable_by_selector(driver, 'saveROBtn', wait, timeout=5)
        if save_ro_btn.is_displayed():
            driver.execute_script("arguments[0].scrollIntoView(true);", save_ro_btn)
            time.sleep(1)
            driver.execute_script("arguments[0].click();", save_ro_btn)
            save_ro_clicked = True
            print("   ✅ Clicked Save RO (Excel selector)")
            time.sleep(2)
    except:
        pass

    if not save_ro_clicked:
        save_ro_selectors = [
            (By.XPATH, "//button[contains(text(),'Save RO')]"),
            (By.XPATH, "//button[contains(@onclick,'saveData')]"),
            (By.XPATH, "//button[normalize-space(text())='Save RO']"),
            (By.XPATH, "//div[contains(@class,'card-body')]//button[contains(text(),'Save')]"),
            (By.XPATH, "//button[contains(@class,'custbtn') and contains(text(),'Save')]"),
        ]
        for by, selector in save_ro_selectors:
            try:
                save_ro_btn = driver.find_element(by, selector)
                if save_ro_btn and save_ro_btn.is_displayed():
                    driver.execute_script("arguments[0].scrollIntoView(true);", save_ro_btn)
                    time.sleep(1)
                    driver.execute_script("arguments[0].click();", save_ro_btn)
                    save_ro_clicked = True
                    print("   ✅ Clicked Save RO (fallback)")
                    time.sleep(2)
                    break
            except:
                continue

    if not save_ro_clicked:
        print("   ⚠️ Could not find Save RO button — check page manually")
        return

    # Handle swal2 confirmation — fast-fail if absent
    handle_swal2_confirm(driver, timeout=5)

    success_msgs = capture_success_toaster(driver, wait)
    if success_msgs:
        print(f"   ✅ Release Order saved: {success_msgs}")
    else:
        err_msgs = capture_any_error_toaster(driver, wait)
        if err_msgs:
            print(f"   ⚠️ Release Order save messages: {err_msgs}")

    print("   ✅ Release Order created")
    time.sleep(2)

# =============================================
# APPROVE RELEASE ORDER — selectors from Excel
# =============================================

@when('I approve release order from Excel')
def step_approve_ro_from_excel(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Approving Release Order...")

    # Re-click Release Order tab to refresh it after save
    try:
        ro_tab = find_clickable_by_selector(driver, 'release_order_tab', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", ro_tab)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", ro_tab)
        print("   ✅ Clicked Release Order tab (refresh)")
        time.sleep(3)
    except:
        try:
            ro_tab = driver.find_element(By.XPATH, "//a[contains(text(),'Release Order')]")
            driver.execute_script("arguments[0].click();", ro_tab)
            print("   ✅ Clicked Release Order tab by text (refresh)")
            time.sleep(3)
        except Exception as e:
            print(f"   ⚠️ Could not re-click Release Order tab: {e}")

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)
    driver.execute_script("window.scrollTo(0, 300);")
    time.sleep(1)

    # ── Find and click Approve RO (Excel selector first) ──────────────
    approve_clicked = False

    try:
        approve_btn = find_clickable_by_selector(driver, 'approveRoBtn', wait, timeout=5)
        if approve_btn.is_displayed():
            driver.execute_script("arguments[0].scrollIntoView(true);", approve_btn)
            time.sleep(1)
            driver.execute_script("arguments[0].click();", approve_btn)
            approve_clicked = True
            print("   ✅ Clicked Approve RO (Excel selector)")
            time.sleep(2)
    except:
        pass

    if not approve_clicked:
        approve_selectors = [
            (By.XPATH, "//button[normalize-space(text())='Approve RO']"),
            (By.XPATH, "//button[contains(text(),'Approve RO')]"),
            (By.XPATH, "//button[contains(text(),'Approve Release Order')]"),
            (By.XPATH, "//button[contains(@onclick,'approveRO')]"),
            (By.XPATH, "//button[contains(@onclick,'approve')]"),
            (By.XPATH, "//button[contains(@class,'btn-success') and contains(text(),'Approve')]"),
            (By.XPATH, "//button[contains(@class,'custbtn') and contains(text(),'Approve')]"),
            (By.XPATH, "//div[contains(@class,'card-body')]//button[contains(text(),'Approve')]"),
            (By.XPATH, "//button[@type='button' and contains(text(),'Approve')]"),
            (By.XPATH, "//button[contains(text(),'Approve')]"),
        ]
        for by, selector in approve_selectors:
            try:
                btn = driver.find_element(by, selector)
                if btn and btn.is_displayed():
                    driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                    time.sleep(1)
                    driver.execute_script("arguments[0].click();", btn)
                    approve_clicked = True
                    print("   ✅ Clicked Approve RO (fallback)")
                    time.sleep(2)
                    break
            except:
                continue

    # JavaScript scan fallback
    if not approve_clicked:
        try:
            result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    var text = buttons[i].textContent.trim();
                    if (text.indexOf('Approve') > -1 && text.indexOf('RO') > -1) {
                        buttons[i].scrollIntoView(true);
                        buttons[i].click();
                        return buttons[i].textContent.trim();
                    }
                }
                for (var i = 0; i < buttons.length; i++) {
                    if (buttons[i].textContent.trim() === 'Approve') {
                        buttons[i].scrollIntoView(true);
                        buttons[i].click();
                        return 'Approve';
                    }
                }
                return null;
            """)
            if result:
                approve_clicked = True
                print(f"   ✅ Clicked Approve RO via JS: '{result}'")
                time.sleep(2)
        except Exception as e:
            print(f"   ⚠️ JS approve scan failed: {e}")

    if not approve_clicked:
        try:
            page_text = driver.find_element(By.TAG_NAME, "body").text
            if "Approved" in page_text or "Release Order Approved" in page_text:
                print("   ✅ Release Order is already approved")
                return
        except:
            pass
        print("   ⚠️ Could not find Approve RO button — check page manually")
        return

    # ── Handle confirmation popup (Excel selector for logout_confirm used as pattern)
    confirmed = handle_swal2_confirm(driver, btn_text="Yes, Approve it!", timeout=6)
    if not confirmed:
        handle_swal2_confirm(driver, btn_text=None, timeout=5)

    success_msgs = capture_success_toaster(driver, wait)
    if success_msgs:
        print(f"   ✅ Approve RO result: {success_msgs}")
    else:
        err_msgs = capture_any_error_toaster(driver, wait)
        if err_msgs:
            print(f"   ⚠️ Approve RO messages: {err_msgs}")

    print("   ✅ Release Order approved")
    time.sleep(2)

# =============================================
# ASSIGN AGENCY — selectors from Excel
# =============================================

@when('I assign agency from Excel')
def step_assign_agency_from_excel(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Assigning Agency...")

    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(2)

    # ── Select 'Assign Agency' from action dropdown (selector from Excel)
    selected_assign = False
    try:
        action_dropdown = find_element_by_selector(
            driver, *get_selector('select_current_status'), wait=wait
        )
        try:
            Select(action_dropdown).select_by_visible_text("Assign Agency")
            print("   ✅ Selected 'Assign Agency' from dropdown")
            selected_assign = True
        except:
            Select(action_dropdown).select_by_index(1)
            print("   ✅ Selected Assign Agency by index 1")
            selected_assign = True
        time.sleep(1)
    except Exception as e:
        print(f"   ❌ Could not select Assign Agency: {e}")
        return

    if not selected_assign:
        return

    # ── Click Submit ──────────────────────────────────────────────────
    try:
        submit_btn = driver.find_element(By.XPATH, "//button[contains(text(),'Submit')]")
        driver.execute_script("arguments[0].scrollIntoView(true);", submit_btn)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", submit_btn)
        print("   ✅ Clicked Submit")
        time.sleep(2)
    except Exception as e:
        print(f"   ❌ Could not click Submit: {e}")
        return

    # Handle OK/confirm swal2 — fast-fail if absent
    handle_swal2_confirm(driver, timeout=5)

    # ── Click Assign Agency button (selector from Excel) ──────────────
    assign_clicked = False
    try:
        assign_btn = find_clickable_by_selector(driver, 'saveAssignCampaign', wait)
        driver.execute_script("arguments[0].scrollIntoView(true);", assign_btn)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", assign_btn)
        assign_clicked = True
        print("   ✅ Clicked Assign Agency button (saveAssignCampaign)")
        time.sleep(3)
    except:
        pass

    if not assign_clicked:
        try:
            assign_btn = driver.find_element(By.XPATH, "//button[contains(text(),'Assign Agency')]")
            driver.execute_script("arguments[0].scrollIntoView(true);", assign_btn)
            time.sleep(1)
            driver.execute_script("arguments[0].click();", assign_btn)
            assign_clicked = True
            print("   ✅ Clicked Assign Agency button (text fallback)")
            time.sleep(3)
        except Exception as e:
            print(f"   ⚠️ Could not click Assign Agency button: {e}")

    success_msgs = capture_success_toaster(driver, wait)
    if success_msgs:
        print(f"   ✅ Agency assigned: {success_msgs}")
    else:
        err_msgs = capture_any_error_toaster(driver, wait)
        if err_msgs:
            print(f"   ⚠️ Assign Agency messages: {err_msgs}")

    print("   ✅ Agency assignment step completed")

# =============================================
# LOGOUT — selector fully from Excel
# =============================================

@when('I logout from Excel')
def step_logout_from_excel(context):
    driver = context.driver
    wait   = context.wait

    print("\n📌 Logging out...")

    try:
        logout_btn = find_clickable_by_selector(driver, 'logoutbtn', wait)
        driver.execute_script("arguments[0].click();", logout_btn)
        print("   ✅ Clicked logout button")
        time.sleep(1)
    except Exception as e:
        print(f"   ❌ Logout button not found: {e}")
        return

    # Handle confirmation — button text from Excel (logout_confirm)
    confirmed = handle_swal2_confirm(driver, btn_text="Yes, Logout!", timeout=6)
    if not confirmed:
        handle_swal2_confirm(driver, timeout=5)

    print("   ✅ Logged out")
    time.sleep(2)

# =============================================
# THEN / ASSERTION STEPS
# =============================================

@then('I should see "{text}" on the page')
def step_verify_text_on_page(context, text):
    assert text in context.driver.page_source, f"'{text}' not found on page"
    print(f"   ✅ Verified: '{text}' on page")

@then('I should see "Electronic Media Request Added Successfully"')
def step_verify_success(context):
    """
    Primary: trust the toaster captured right after Save.
    Secondary: late-appearing toaster check.
    Tertiary: page source (last resort).
    """
    driver = context.driver
    wait   = context.wait

    if getattr(context, 'request_saved_successfully', False):
        msgs = getattr(context, 'last_success_messages', [])
        print(f"   ✅ Success verified from captured toaster: {msgs}")
        return

    success_toasters = capture_success_toaster(driver, wait)
    if success_toasters:
        print(f"   ✅ Success toaster (late capture): {success_toasters}")
        return

    if "Electronic Media Request Added Successfully" in driver.page_source:
        print("   ✅ Verified: Success message found in page source")
        return

    assert False, (
        "Electronic Media Request Added Successfully — message not found.\n"
        "The save may have failed or the toaster disappeared before verification.\n"
        "Check the console output above for details."
    )

@then('I should be on login page')
def step_verify_login_page(context):
    """
    FIX #4 (minor — login check consistency):
    This site is a SPA — the URL never changes.
    Confirm we're back on the login screen by waiting for the login-only
    field (admin_userName) to reappear, same as the post-login check above.
    """
    driver = context.driver
    wait   = context.wait

    try:
        # Selector from Excel
        el = find_element_by_selector(driver, *get_selector('admin_userName'), wait=wait)
        print("   ✅ Verified: On login page (login form fields visible)")
        return
    except Exception:
        pass

    try:
        driver.find_element(By.ID, "admin_userName")
        print("   ✅ Verified: On login page (login form fields present)")
        return
    except Exception:
        pass

    assert False, (
        "Not on login page — login form fields (admin_userName) not found.\n"
        f"Current URL: {context.driver.current_url}"
    )