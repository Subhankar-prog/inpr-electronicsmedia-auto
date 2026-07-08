# 📺 Electronics Media Automation — INPR

Selenium + Behave automation suite for the **Electronics Media Request** workflow on the INPR portal.  
Fully Excel-driven — no code changes needed to update test data, credentials, selectors, or configuration.

---

## 📁 Project Structure

```
project-root/
│
├── features/
│   └── electronics_media.feature      # Gherkin test scenario
│
├── steps/
│   └── electronics_steps.py           # All step definitions
│
├── environment.py                     # Behave hooks — setup, teardown, Excel logging
│
├── test_data/
│   ├── inpr_electronics_test_data.xlsx  # ⚠️ Master Excel file — DO NOT COMMIT WITH REAL CREDENTIALS
│   └── screenshots/                     # Auto-created on failure (git-ignored)
│
├── .gitignore
└── README.md
```

---

## ⚙️ Prerequisites

| Requirement | Version |
|---|---|
| Python | 3.9 or higher |
| Google Chrome | Latest stable |
| ChromeDriver | Must match your Chrome version |

---

## 🔧 Installation

**1. Clone the repository**
```bash
git clone https://github.com/YOUR_USERNAME/YOUR_REPO_NAME.git
cd YOUR_REPO_NAME
```

**2. Install Python dependencies**
```bash
pip install selenium behave pandas openpyxl
```

**3. Install ChromeDriver**

- Download from: https://chromedriver.chromium.org/downloads
- Match the version to your installed Chrome (`chrome://version/` in browser)
- Add `chromedriver.exe` to your system PATH  
  *(Windows: copy to `C:\Windows\System32\` or add its folder to Environment Variables → Path)*

---

## 📊 Excel Setup (Before Every Run)

Open `test_data/inpr_electronics_test_data.xlsx` and fill in the following sheets:

### 🔐 `Login_Data` sheet
| Column | What to fill |
|---|---|
| `Role` | Leave as-is (`I&PR (BO)`, `I&PR (ASO)`, `I&PR (SO)`) |
| `User_ID` | Your actual portal username/mobile number |
| `Password` | Your actual portal password |
| `User_Type`, `Authority`, `Adv_Type` | Leave as-is unless login page options change |

### 📋 `Request_Form_Data` sheet
| Field | What to update |
|---|---|
| `cpg_letter` | Full path to your PDF file on your machine (e.g. `C:\Users\YourName\Documents\letter.pdf`) |
| `cpg_letter_no` | Your letter reference number |
| `cost_value` | Actual cost amount |
| `gstNoValue` | Actual GST number |
| Everything else | Pre-configured — safe to leave |

### ⚙️ `Config` sheet
| Setting | What to check |
|---|---|
| `base_url` | `https://stag.secuodsoft.com/inpr/` for staging, change to prod URL for production |
| `captcha_mode` | `auto` (default) — change to `manual` if captcha changes to image type |
| `upload_file_path` | Fallback file path if `cpg_letter` in Request_Form_Data is blank |

### 📅 `Dynamic_Values` sheet
- To change campaign date range, edit **column C** (`start_day_offset`) and **column D** (`end_day_offset`) on the `DYNAMIC_DATE` row
- Example: `start_day_offset = 7` means campaign starts 7 days from today

> All other sheets (`Element_Selectors`, `Channels_Data`, `Media_Plan_Data`, `Popup_Options`) are pre-configured and only need changes if the portal UI changes.

---

## ▶️ Running the Tests

```bash
# Run from the project root folder
behave features/electronics_media.feature
```

**What happens when you run:**
1. Chrome opens automatically
2. A popup appears in the browser — **select your Login Type** (e.g. `I&PR (BO)`)
3. Another popup — **select Requesting Department**
4. If Agriculture Department is selected, a third popup for **Payment By**
5. Captcha is solved automatically (or popup appears if `captcha_mode = manual`)
6. The rest runs fully automatically

---

## 📋 Test Run Log

After every run, results are automatically written to the `Test_Run_Log` sheet in the Excel file:

| Column | Contents |
|---|---|
| `Run_Date` | Date and time of the run |
| `Run_By` | Always `Automation` |
| `Role_Tested` | Login type selected in popup |
| `Dept_Tested` | Department selected in popup |
| `Result` | `PASS` (green) or `FAIL` (red) |
| `Errors_Seen` | Exact error message if failed |
| `Notes` | Screenshot path if failed |

Rows are grouped by date. Click `[+]` in Excel to expand a day's runs.

---

## 📸 Failure Screenshots

On any failure, a screenshot is automatically saved to:
```
test_data/screenshots/
```
The file name includes the scenario name and timestamp.

---

## ❓ Common Issues

| Problem | Fix |
|---|---|
| `chromedriver` not found | Add ChromeDriver to PATH or copy to `C:\Windows\System32\` |
| Captcha not solved | Set `captcha_mode = manual` in Config sheet |
| Login fails | Check `User_ID` and `Password` in `Login_Data` sheet |
| File upload fails | Update `cpg_letter` path in `Request_Form_Data` — must be full absolute path |
| Wrong button clicked | Update the selector in `Element_Selectors` sheet — no code change needed |
| Excel file locked | Close the Excel file before running tests |

---

## 👤 Author

Developed by Subhankar.  
For queries contact the automation team before making changes to the script.