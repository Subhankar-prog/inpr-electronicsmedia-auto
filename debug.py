from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import json
import time

# =============================================
# CAPTURE ALL PAGE ELEMENTS
# =============================================

def capture_page_elements(driver):
    """Capture all form elements and their details"""
    
    results = {
        "url": driver.current_url,
        "title": driver.title,
        "elements": {
            "selects": [],
            "select2": [],
            "inputs": [],
            "buttons": [],
            "textarea": [],
            "file_uploads": []
        }
    }
    
    # --- 1. Capture all <select> dropdowns ---
    selects = driver.find_elements(By.TAG_NAME, "select")
    for sel in selects:
        try:
            el_id = sel.get_attribute("id") or "no-id"
            el_class = sel.get_attribute("class") or "no-class"
            el_name = sel.get_attribute("name") or "no-name"
            
            # Check if Select2
            is_select2 = "select2-hidden-accessible" in el_class
            
            # Get options
            options = sel.find_elements(By.TAG_NAME, "option")
            option_texts = [opt.text.strip() for opt in options if opt.text.strip()]
            
            results["elements"]["selects"].append({
                "id": el_id,
                "name": el_name,
                "class": el_class,
                "is_select2": is_select2,
                "options": option_texts,
                "selected": Select(sel).first_selected_option.text if options else "None"
            })
        except:
            pass
    
    # --- 2. Capture all Select2 containers ---
    select2_containers = driver.find_elements(By.CSS_SELECTOR, ".select2-selection")
    for container in select2_containers:
        try:
            parent = container.find_element(By.XPATH, "..")
            container_id = container.get_attribute("id") or "no-id"
            
            # Try to find the associated select
            select_id = None
            try:
                select_el = parent.find_element(By.TAG_NAME, "select")
                select_id = select_el.get_attribute("id")
            except:
                pass
            
            results["elements"]["select2"].append({
                "container_id": container_id,
                "associated_select_id": select_id,
                "text": container.text
            })
        except:
            pass
    
    # --- 3. Capture all input fields ---
    inputs = driver.find_elements(By.TAG_NAME, "input")
    for inp in inputs:
        try:
            inp_type = inp.get_attribute("type") or "text"
            inp_id = inp.get_attribute("id") or "no-id"
            inp_name = inp.get_attribute("name") or "no-name"
            inp_class = inp.get_attribute("class") or "no-class"
            inp_placeholder = inp.get_attribute("placeholder") or ""
            
            if inp_type == "file":
                results["elements"]["file_uploads"].append({
                    "id": inp_id,
                    "name": inp_name,
                    "class": inp_class,
                    "placeholder": inp_placeholder
                })
            else:
                results["elements"]["inputs"].append({
                    "id": inp_id,
                    "name": inp_name,
                    "class": inp_class,
                    "type": inp_type,
                    "placeholder": inp_placeholder,
                    "value": inp.get_attribute("value") or ""
                })
        except:
            pass
    
    # --- 4. Capture all textareas ---
    textareas = driver.find_elements(By.TAG_NAME, "textarea")
    for ta in textareas:
        try:
            ta_id = ta.get_attribute("id") or "no-id"
            ta_name = ta.get_attribute("name") or "no-name"
            ta_class = ta.get_attribute("class") or "no-class"
            
            results["elements"]["textarea"].append({
                "id": ta_id,
                "name": ta_name,
                "class": ta_class,
                "text": ta.text[:50] if ta.text else ""
            })
        except:
            pass
    
    # --- 5. Capture all buttons ---
    buttons = driver.find_elements(By.XPATH, "//button")
    for btn in buttons:
        try:
            btn_id = btn.get_attribute("id") or "no-id"
            btn_text = btn.text.strip() or "no-text"
            btn_class = btn.get_attribute("class") or "no-class"
            
            results["elements"]["buttons"].append({
                "id": btn_id,
                "text": btn_text,
                "class": btn_class
            })
        except:
            pass
    
    return results

# =============================================
# MAIN - Navigate and Capture
# =============================================

def main():
    driver = webdriver.Chrome()
    driver.maximize_window()
    wait = WebDriverWait(driver, 15)
    
    print("🚀 Opening browser...")
    driver.get("https://stag.secuodsoft.com/inpr/")
    time.sleep(3)
    
    # --- Step 1: Login ---
    print("\n📌 LOGIN PAGE - Capturing elements...")
    login_elements = capture_page_elements(driver)
    
    # Save login page elements
    with open("debug_login_page.json", "w", encoding="utf-8") as f:
        json.dump(login_elements, f, indent=2, ensure_ascii=False)
    
    print("✅ Login page elements saved to: debug_login_page.json")
    
    # --- Step 2: Login with credentials ---
    print("\n📌 Logging in...")
    try:
        Select(driver.find_element(By.ID, "admin_usertype")).select_by_visible_text("I & PR Department")
        time.sleep(0.5)
        Select(driver.find_element(By.ID, "authorId")).select_by_visible_text("Section User")
        time.sleep(0.5)
        Select(driver.find_element(By.ID, "advertisement_type_select")).select_by_visible_text("Electronic Media")
        time.sleep(0.5)
        
        driver.find_element(By.ID, "admin_userName").send_keys("6372466462")
        driver.find_element(By.ID, "admin_password").send_keys("Inprpassword@123")
        
        # Solve captcha manually - prompt user
        print("\n🔐 Please solve the captcha manually and click Login...")
        input("   👉 Press ENTER after you click Login and dashboard loads...")
        
        time.sleep(3)
    except Exception as e:
        print(f"   ❌ Login failed: {e}")
        driver.quit()
        return
    
    # --- Step 3: Capture Dashboard ---
    print("\n📌 DASHBOARD - Capturing elements...")
    dashboard_elements = capture_page_elements(driver)
    
    with open("debug_dashboard_page.json", "w", encoding="utf-8") as f:
        json.dump(dashboard_elements, f, indent=2, ensure_ascii=False)
    
    print("✅ Dashboard elements saved to: debug_dashboard_page.json")
    
    # --- Step 4: Click New Request ---
    print("\n📌 Clicking New Request...")
    try:
        new_req = driver.find_element(By.XPATH, "//a[contains(text(), 'New Request')]")
        new_req.click()
        time.sleep(3)
    except Exception as e:
        print(f"   ❌ Could not click New Request: {e}")
        driver.quit()
        return
    
    # --- Step 5: Capture New Request Form ---
    print("\n📌 NEW REQUEST FORM - Capturing elements...")
    form_elements = capture_page_elements(driver)
    
    with open("debug_new_request_form.json", "w", encoding="utf-8") as f:
        json.dump(form_elements, f, indent=2, ensure_ascii=False)
    
    print("✅ New Request form elements saved to: debug_new_request_form.json")
    
    # --- Step 6: Special Capture for Department Dropdown ---
    print("\n📌 Clicking Department dropdown to capture options...")
    try:
        dept_container = driver.find_element(By.ID, "select2-department_list-container")
        dept_container.click()
        time.sleep(1)
        
        # Capture options that appear
        options = driver.find_elements(By.CSS_SELECTOR, ".select2-results__option")
        dept_options = []
        for opt in options:
            dept_options.append({
                "text": opt.text,
                "id": opt.get_attribute("id"),
                "selected": opt.get_attribute("aria-selected") == "true"
            })
        
        # Save department options separately
        with open("debug_department_options.json", "w", encoding="utf-8") as f:
            json.dump(dept_options, f, indent=2, ensure_ascii=False)
        
        print(f"✅ Department options saved: {len(dept_options)} options found")
        
        # Close dropdown
        driver.execute_script("""
            document.querySelectorAll('.select2-dropdown').forEach(d => d.style.display = 'none');
        """)
        time.sleep(0.5)
        
    except Exception as e:
        print(f"   ⚠️ Could not capture department options: {e}")
    
    # --- Step 7: Capture Payment By dropdown ---
    print("\n📌 Capturing Payment By dropdown...")
    try:
        payment_container = driver.find_element(By.ID, "select2-payment_by-container")
        payment_container.click()
        time.sleep(1)
        
        payment_options = driver.find_elements(By.CSS_SELECTOR, ".select2-results__option")
        payment_opts = []
        for opt in payment_options:
            payment_opts.append(opt.text)
        
        with open("debug_payment_options.json", "w", encoding="utf-8") as f:
            json.dump(payment_opts, f, indent=2, ensure_ascii=False)
        
        print(f"✅ Payment options saved: {len(payment_opts)} options found")
        
        # Close dropdown
        driver.execute_script("""
            document.querySelectorAll('.select2-dropdown').forEach(d => d.style.display = 'none');
        """)
        time.sleep(0.5)
        
    except Exception as e:
        print(f"   ⚠️ Could not capture payment options: {e}")
    
    # --- Step 8: Capture Media Type dropdown ---
    print("\n📌 Capturing Media Type dropdown...")
    try:
        media_container = driver.find_element(By.ID, "select2-media_type-container")
        media_container.click()
        time.sleep(1)
        
        media_options = driver.find_elements(By.CSS_SELECTOR, ".select2-results__option")
        media_opts = []
        for opt in media_options:
            media_opts.append(opt.text)
        
        with open("debug_media_type_options.json", "w", encoding="utf-8") as f:
            json.dump(media_opts, f, indent=2, ensure_ascii=False)
        
        print(f"✅ Media Type options saved: {len(media_opts)} options found")
        
        # Close dropdown
        driver.execute_script("""
            document.querySelectorAll('.select2-dropdown').forEach(d => d.style.display = 'none');
        """)
        time.sleep(0.5)
        
    except Exception as e:
        print(f"   ⚠️ Could not capture media type options: {e}")
    
    # --- Step 9: Capture TV View Type dropdown ---
    print("\n📌 Capturing TV View Type dropdown...")
    try:
        tv_container = driver.find_element(By.ID, "select2-tv_view_type-container")
        tv_container.click()
        time.sleep(1)
        
        tv_options = driver.find_elements(By.CSS_SELECTOR, ".select2-results__option")
        tv_opts = []
        for opt in tv_options:
            tv_opts.append(opt.text)
        
        with open("debug_tv_view_type_options.json", "w", encoding="utf-8") as f:
            json.dump(tv_opts, f, indent=2, ensure_ascii=False)
        
        print(f"✅ TV View Type options saved: {len(tv_opts)} options found")
        
        # Close dropdown
        driver.execute_script("""
            document.querySelectorAll('.select2-dropdown').forEach(d => d.style.display = 'none');
        """)
        time.sleep(0.5)
        
    except Exception as e:
        print(f"   ⚠️ Could not capture TV View Type options: {e}")
    
    # --- Step 10: Click Media Plan ---
    print("\n📌 Clicking Media Plan button...")
    try:
        media_plan = driver.find_element(By.ID, "mediaPlanBtnDiv")
        media_plan.click()
        time.sleep(3)
        
        print("\n📌 MEDIA PLAN - Capturing elements...")
        media_plan_elements = capture_page_elements(driver)
        
        with open("debug_media_plan.json", "w", encoding="utf-8") as f:
            json.dump(media_plan_elements, f, indent=2, ensure_ascii=False)
        
        print("✅ Media Plan elements saved to: debug_media_plan.json")
        
    except Exception as e:
        print(f"   ⚠️ Could not capture Media Plan: {e}")
    
    # --- Summary ---
    print("\n" + "="*60)
    print("✅ DEBUG COMPLETE!")
    print("="*60)
    print("\n📁 Files created:")
    print("   - debug_login_page.json")
    print("   - debug_dashboard_page.json")
    print("   - debug_new_request_form.json")
    print("   - debug_department_options.json")
    print("   - debug_payment_options.json")
    print("   - debug_media_type_options.json")
    print("   - debug_tv_view_type_options.json")
    print("   - debug_media_plan.json")
    print("\n📤 Please send all these JSON files to me.")
    
    input("\n👆 Press ENTER to close browser...")
    driver.quit()

if __name__ == "__main__":
    main()