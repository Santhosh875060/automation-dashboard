# automation.py
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import time, pandas as pd, datetime, os, glob, openpyxl

def run_full_automation():
    print("🚀 Starting full automation (Render-compatible)...")

    download_path = os.path.join(os.getcwd(), "downloads")
    os.makedirs(download_path, exist_ok=True)

    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_experimental_option("prefs", {
        "download.default_directory": download_path,
        "download.prompt_for_download": False,
        "directory_upgrade": True
    })

    driver = webdriver.Chrome(options=chrome_options)
    wait = WebDriverWait(driver, 30)

    # === Step 1: Login ===
    driver.get("https://cenviro.appstime.in/login")
    email_input = wait.until(EC.presence_of_element_located((By.ID, "email")))
    password_input = driver.find_element(By.ID, "password")
    email_input.send_keys("cespplp6@ramky.com")
    password_input.send_keys("Ramky@01434")
    driver.find_element(By.XPATH, "//button[contains(text(), 'Sign in')]").click()
    print("✅ Logged in successfully.")
    time.sleep(5)

    # === Step 2: Open Reports Page ===
    driver.get("https://cenviro.appstime.in/reports")
    print("📊 Opened Reports page.")
    time.sleep(3)

    # === Step 3: Set today's date ===
    today = datetime.date.today().strftime("%Y-%m-%d")
    date_input = wait.until(EC.presence_of_element_located((By.ID, "searchDate")))
    driver.execute_script("arguments[0].value = arguments[1]", date_input, today)
    fetch_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Fetch Record')]")))
    fetch_button.click()
    print("🔍 Fetch Record clicked.")
    time.sleep(8)

    # === Step 4: Export Excel ===
    try:
        export_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Excel')]")))
        driver.execute_script("arguments[0].click();", export_button)
        print("✅ Export button clicked.")
    except Exception as e:
        print("❌ Export failed:", e)

    time.sleep(15)
    driver.quit()

    # === Step 5: Process Excel ===
    list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
    if not list_of_files:
        return "❌ No Excel file downloaded."

    latest_file = max(list_of_files, key=os.path.getctime)
    df = pd.read_excel(latest_file)

    # Find 'Out Time' column
    possible_cols = [c for c in df.columns if 'out' in c.lower() and 'time' in c.lower()]
    if not possible_cols:
        return "❌ 'Out Time' column not found."
    out_col = possible_cols[0]

    # Add 'Remarks' based on time
    def mark(outtime):
        try:
            t = pd.to_datetime(outtime).time()
            if datetime.time(5, 0) <= t <= datetime.time(6, 30):
                return "Before"
            elif datetime.time(6, 31) <= t <= datetime.time(9, 0):
                return "After"
            else:
                return ""
        except:
            return ""

    df["Remarks"] = df[out_col].apply(mark)
    output_file = os.path.join(download_path, "Modified_Report.xlsx")
    df.to_excel(output_file, index=False)
    print(f"✅ Modified Excel saved: {output_file}")

    return f"🎉 Full automation completed! File saved at: {output_file}"


def paste_to_bov():
    # Instead of using Excel, we’ll merge data purely with OpenPyXL
    downloads = os.path.join(os.getcwd(), "downloads")
    modified_file = os.path.join(downloads, "Modified_Report.xlsx")
    bov_file = os.path.join(downloads, "BoV_Marchout.xlsx")

    if not os.path.exists(modified_file):
        return "❌ Modified_Report.xlsx not found."

    df = pd.read_excel(modified_file)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FORMAT PAINT"

    for c_idx, h in enumerate(df.columns, 1):
        ws.cell(row=1, column=c_idx, value=h)
    for r_idx, row in enumerate(df.values, 2):
        for c_idx, val in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    wb.save(bov_file)

    print(f"✅ Data pasted into BoV_Marchout.xlsx → {bov_file}")
    return f"📊 Data pasted into {bov_file}"


def apply_excel_formulas():
    # Simulate Excel formula results directly in Python
    downloads = os.path.join(os.getcwd(), "downloads")
    bov_file = os.path.join(downloads, "BoV_Marchout.xlsx")

    if not os.path.exists(bov_file):
        return "❌ BoV file not found."

    wb = openpyxl.load_workbook(bov_file)
    ws = wb["FORMAT PAINT"]

    # Example: Add a column that counts "Before" vs "After"
    remarks_col = None
    for i, c in enumerate(ws[1], 1):
        if c.value == "Remarks":
            remarks_col = i
            break

    if not remarks_col:
        return "❌ 'Remarks' column not found."

    ws.cell(row=1, column=remarks_col + 1, value="Before_Count")
    ws.cell(row=1, column=remarks_col + 2, value="After_Count")

    before_count = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[remarks_col - 1] == "Before")
    after_count = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[remarks_col - 1] == "After")

    ws.cell(row=2, column=remarks_col + 1, value=before_count)
    ws.cell(row=2, column=remarks_col + 2, value=after_count)
    wb.save(bov_file)

    print("✅ Counts calculated and saved.")
    return f"🧮 Before: {before_count}, After: {after_count}"
