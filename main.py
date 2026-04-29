# import openpyxl
# from selenium import webdriver
# from selenium.webdriver.common.by import By
# from selenium.webdriver.support.ui import WebDriverWait
# from selenium.webdriver.support import expected_conditions as EC
# from selenium.webdriver.support.ui import Select
# import time
# from datetime import datetime

# # ============================================
# # EXCEL FILE LOAD
# # ============================================
# wb = openpyxl.load_workbook(r'E:\KRP_Automation\KRP_DATA_FILE.xlsx')
# ws = wb['ALL_PACS_DATA']

# username = ws['B2'].value
# password = ws['C2'].value
# fin_year = ws['D2'].value

# # ============================================
# # BROWSER OPEN
# # ============================================
# print("=== BROWSER OPEN HO RAHA HAI ===")
# driver = webdriver.Chrome()
# driver.maximize_window()
# driver.get("https://fasalrin.gov.in/login")
# wait = WebDriverWait(driver, 30)
# time.sleep(3)

# # ============================================
# # LOGIN
# # ============================================
# print("=== LOGIN HO RAHA HAI ===")
# driver.find_element(By.NAME, "username").send_keys(username)
# driver.find_element(By.NAME, "loginPwd").send_keys(password)
# print("CAPTCHA manually bharo - 60 seconds!")
# time.sleep(60)
# driver.find_element(By.CLASS_NAME, "genGreenBtn").click()
# time.sleep(5)
# print("=== LOGIN SUCCESSFUL ===")

# # ============================================
# # LOAN APPLICATION PAGE PE JAO
# # ============================================
# driver.get("https://fasalrin.gov.in/loan-application-form")
# time.sleep(3)

# # ============================================
# # EXCEL DATA ROWS LOOP
# # ============================================
# for row in ws.iter_rows(min_row=5, values_only=True):
#     if row[0] is None:
#         break

#     # Excel columns
#     status_date    = row[0]
#     status_detail  = row[1]
#     loan_app_id    = row[2]
#     sno            = row[3]
#     fin_year_row   = row[4]
#     aadhaar_no     = row[5]
#     account_no     = row[6]
#     dob            = row[7]
#     acc_holder     = row[8]
#     mcl_date       = row[9]
#     mcl_amt        = row[10]
#     activity_type  = row[12]
#     loan_sanction  = row[13]
#     crop           = row[14]
#     survey_no      = row[15]
#     khata_no       = row[16]
#     land_area      = row[17]
#     land_type      = row[18]
#     season         = row[19]
#     state          = row[20]
#     district       = row[21]
#     block          = row[22]
#     village        = row[23]
#     loanee_name    = row[24]
#     gender         = row[27]
#     mobile         = row[28]
#     caste          = row[29]
#     farmer_cat     = row[30]
#     farmer_type    = row[31]
#     relation       = row[33]
#     relative_name  = row[34]
#     address        = row[37]
#     pincode        = row[38]

#     try:
#         print(f"\n=== ROW {sno} PROCESS HO RAHI HAI ===")

#         # ----------------------------------------
#         # STEP 1: POPUP - FETCH RECORD
#         # ----------------------------------------
#         wait.until(EC.presence_of_element_located((By.NAME, "financialYear")))
        
#         fin_select = Select(driver.find_element(By.NAME, "financialYear"))
#         fin_select.select_by_visible_text(str(fin_year))
#         time.sleep(1)

#         driver.find_element(By.NAME, "aadharNumber").send_keys(str(aadhaar_no))
#         time.sleep(1)

#         driver.find_element(By.XPATH, "//button[contains(@class,'genGreenBtn')]").click()
#         time.sleep(3)

#         # ----------------------------------------
#         # STEP 2: APPLICANT DETAILS TAB
#         # ----------------------------------------
#         print("Applicant Details fill ho raha hai...")

#         # Name fill
#         wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Enter Name']")))
#         name_fields = driver.find_elements(By.XPATH, "//input[@placeholder='Enter Name']")
#         name_fields[0].clear()
#         name_fields[0].send_keys(str(loanee_name))

#         # Aadhaar Number
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Aadhaar No.']").clear()
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Aadhaar No.']").send_keys(str(aadhaar_no))

#         # Name as per passbook
#         name_fields[1].clear()
#         name_fields[1].send_keys(str(loanee_name))

#         # Date of Birth
#         dob_str = dob.strftime("%d/%m/%Y") if isinstance(dob, datetime) else str(dob)
#         driver.find_element(By.XPATH, "//input[@placeholder='DD/MM/YYYY']").send_keys(dob_str)

#         # Gender
#         gender_select = Select(driver.find_element(By.XPATH, "//select[contains(@name,'gender') or contains(@placeholder,'Gender')]"))
#         gender_select.select_by_visible_text(str(gender))

#         # Mobile
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Mobile']").send_keys(str(mobile))

#         # Social Category
#         caste_select = Select(driver.find_element(By.XPATH, "//select[contains(@name,'casteCategory')]"))
#         caste_select.select_by_visible_text(str(caste))

#         # Farmer Type
#         farmer_select = Select(driver.find_element(By.XPATH, "//select[contains(@name,'farmerType')]"))
#         farmer_select.select_by_visible_text(str(farmer_type))

#         # Relative Name
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Relative Name']").send_keys(str(relative_name))

#         # Street Address
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Street Address']").send_keys(str(address))

#         # Pincode
#         driver.find_element(By.XPATH, "//input[@placeholder='Enter Pincode']").send_keys(str(pincode))

#         # SAVE & CONTINUE
#         driver.find_element(By.XPATH, "//button[contains(text(),'SAVE & CONTINUE')]").click()
#         time.sleep(3)
#         print("Applicant Details saved!")

#         # ----------------------------------------
#         # STEP 3: ACCOUNT DETAILS TAB
#         # ----------------------------------------
#         print("Account Details fill ho raha hai...")
#         # TODO: Society se fields lene ke baad add karenge

#         # ----------------------------------------
#         # STEP 4: FINANCIAL DETAILS TAB
#         # ----------------------------------------
#         print("Financial Details fill ho raha hai...")
#         # TODO: Society se fields lene ke baad add karenge

#         # ----------------------------------------
#         # STEP 5: ACTIVITY TAB
#         # ----------------------------------------
#         print("Activity fill ho raha hai...")
#         # TODO: Society se fields lene ke baad add karenge

#         # ----------------------------------------
#         # STEP 6: TERM LOAN TAB
#         # ----------------------------------------
#         print("Term Loan fill ho raha hai...")
#         # TODO: Society se fields lene ke baad add karenge

#         # ----------------------------------------
#         # SUCCESS - EXCEL UPDATE KARO
#         # ----------------------------------------
#         ws.cell(row=sno+4, column=1).value = datetime.now().strftime("%d/%m/%Y")
#         ws.cell(row=sno+4, column=2).value = "SUCCESS"
#         wb.save(r'E:\KRP_Automation\KRP_DATA_FILE.xlsx')
#         print(f"Row {sno} - SUCCESS!")

#         # Next row ke liye page reload
#         driver.get("https://fasalrin.gov.in/loan-application-form")
#         time.sleep(3)

#     except Exception as e:
#         # FAIL - EXCEL UPDATE KARO
#         ws.cell(row=sno+4, column=1).value = datetime.now().strftime("%d/%m/%Y")
#         ws.cell(row=sno+4, column=2).value = f"FAILED: {str(e)}"
#         wb.save(r'E:\KRP_Automation\KRP_DATA_FILE.xlsx')
#         print(f"Row {sno} - FAILED: {e}")
#         driver.get("https://fasalrin.gov.in/loan-application-form")
#         time.sleep(3)

# print("\n=== SAARA KAAM COMPLETE ===")
# driver.quit()

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime
import traceback
import time

# ============================================
# EXCEL LOAD
# ============================================
file_path = r'E:\KRP_Automation\KRP_DATA_FILE.xlsx'
wb = openpyxl.load_workbook(file_path)
ws = wb['ALL_PACS_DATA']

username = ws['B2'].value
password = ws['C2'].value
fin_year = ws['D2'].value

# ============================================
# DRIVER SETUP
# ============================================
options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")

driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 20)

# ============================================
# LOGIN
# ============================================
print("=== LOGIN PAGE OPEN ===")
driver.get("https://fasalrin.gov.in/login")

wait.until(EC.presence_of_element_located((By.NAME, "username"))).send_keys(username)
driver.find_element(By.NAME, "loginPwd").send_keys(password)

input("👉 CAPTCHA fill karke ENTER press karo...")

wait.until(EC.element_to_be_clickable((By.CLASS_NAME, "genGreenBtn"))).click()
print("✅ LOGIN SUCCESS")

# ============================================
# LOOP START
# ============================================
for idx, row in enumerate(ws.iter_rows(min_row=5, values_only=True), start=5):

    if row[0] is None:
        break

    sno = row[3]
    aadhaar_no = row[5]
    dob = row[7]
    loanee_name = row[24]
    gender = row[27]
    mobile = row[28]
    caste = row[29]
    farmer_type = row[31]
    relative_name = row[34]
    address = row[37]
    pincode = row[38]

    print(f"\n=== ROW {sno} START ===")

    try:
        for attempt in range(3):  # Retry system
            try:
                driver.get("https://fasalrin.gov.in/loan-application-form")

                # ----------------------------------------
                # FETCH RECORD
                # ----------------------------------------
                wait.until(EC.presence_of_element_located((By.NAME, "financialYear")))

                Select(driver.find_element(By.NAME, "financialYear"))\
                    .select_by_visible_text(str(fin_year))

                aadhaar_field = driver.find_element(By.NAME, "aadharNumber")
                aadhaar_field.clear()
                aadhaar_field.send_keys(str(aadhaar_no))

                wait.until(EC.element_to_be_clickable(
                    (By.XPATH, "//button[contains(@class,'genGreenBtn')]"))
                ).click()

                # ----------------------------------------
                # APPLICANT DETAILS
                # ----------------------------------------
                wait.until(EC.presence_of_element_located(
                    (By.XPATH, "//input[@placeholder='Enter Name']"))
                )

                name_fields = driver.find_elements(By.XPATH, "//input[@placeholder='Enter Name']")
                name_fields[0].clear()
                name_fields[0].send_keys(str(loanee_name))

                aadhaar_input = driver.find_element(By.XPATH, "//input[@placeholder='Enter Aadhaar No.']")
                aadhaar_input.clear()
                aadhaar_input.send_keys(str(aadhaar_no))

                name_fields[1].clear()
                name_fields[1].send_keys(str(loanee_name))

                # DOB FIX
                dob_str = dob.strftime("%d/%m/%Y") if isinstance(dob, datetime) else str(dob)
                dob_field = driver.find_element(By.XPATH, "//input[@placeholder='DD/MM/YYYY']")
                driver.execute_script("arguments[0].value = arguments[1]", dob_field, dob_str)

                # DROPDOWNS
                Select(driver.find_element(By.XPATH, "//select[contains(@name,'gender')]"))\
                    .select_by_visible_text(str(gender))

                driver.find_element(By.XPATH, "//input[@placeholder='Enter Mobile']")\
                    .send_keys(str(mobile))

                Select(driver.find_element(By.XPATH, "//select[contains(@name,'casteCategory')]"))\
                    .select_by_visible_text(str(caste))

                Select(driver.find_element(By.XPATH, "//select[contains(@name,'farmerType')]"))\
                    .select_by_visible_text(str(farmer_type))

                driver.find_element(By.XPATH, "//input[@placeholder='Enter Relative Name']")\
                    .send_keys(str(relative_name))

                driver.find_element(By.XPATH, "//input[@placeholder='Enter Street Address']")\
                    .send_keys(str(address))

                driver.find_element(By.XPATH, "//input[@placeholder='Enter Pincode']")\
                    .send_keys(str(pincode))

                # SAVE
                wait.until(EC.element_to_be_clickable(
                    (By.XPATH, "//button[contains(text(),'SAVE & CONTINUE')]"))
                ).click()

                print(f"✅ ROW {sno} SUCCESS")

                ws.cell(row=idx, column=1).value = datetime.now().strftime("%d/%m/%Y")
                ws.cell(row=idx, column=2).value = "SUCCESS"
                wb.save(file_path)

                break

            except Exception as inner_error:
                print(f"⚠️ Retry {attempt+1} failed...")
                if attempt == 2:
                    raise inner_error
                time.sleep(2)

    except Exception as e:
        print(f"❌ ROW {sno} FAILED")
        print(traceback.format_exc())

        ws.cell(row=idx, column=1).value = datetime.now().strftime("%d/%m/%Y")
        ws.cell(row=idx, column=2).value = f"FAILED: {str(e)}"
        wb.save(file_path)

# ============================================
# END
# ============================================
print("\n=== ALL DONE ===")
driver.quit()