import win32com.client
import re
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
import time
from cryptography.fernet import Fernet
import os

# Load credentials from encrypted file using secret.key
key_folder = r"C:\Users\ABIS1KOR\Desktop\Self\Defect_linking\secure_keys"
key_path = os.path.join(key_folder, "secret.key")

with open(key_path, "rb") as key_file:
    key = key_file.read()
fernet = Fernet(key)

with open("credentials.enc", "rb") as cred_file:
    enc_username, enc_password = cred_file.readlines()

username = fernet.decrypt(enc_username.strip()).decode()
password = fernet.decrypt(enc_password.strip()).decode()

# --- OUTLOOK MAIL PARSING SECTION ---
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(5)  # 5 = Outbox, 6 = Inbox
messages = inbox.Items
messages.Sort("[ReceivedTime]", True)
mail = None
for message in messages:
    if message.Subject == "Trigger Sanity Execution":
        mail = message
        break

if not mail:
    raise Exception("No mail found with subject 'Trigger Sanity Execution' in Outbox.")

body = mail.Body

# --- EXTRACT VALUES FROM MAIL BODY ---
def extract(pattern, text, default=""):
    match = re.search(pattern, text, re.IGNORECASE)
    return match.group(1).strip() if match else default

life_cycle_value = extract(r"life_cycle_value\s*:\s*(.*)", body)
start_time = extract(r"start_time\s*:\s*(.*)", body)
iteration_value = extract(r"Iteration_value\s*:\s*(.*)", body)
swbuild_value = extract(r"SWBuild_value\s*:\s*(.*)", body)

if not all([life_cycle_value, start_time, iteration_value, swbuild_value]):
    raise Exception("Could not extract all required values from mail body.")

# --- SELENIUM SECTION ---
service = Service(r"C:\edgedriver_win64\msedgedriver.exe")
driver = webdriver.Edge(service=service)

driver.get("http://10.202.165.10:8003/home/")
time.sleep(5)

# Enter username
username_box = driver.find_element(By.ID, "username")
username_box.send_keys(username)

# Enter password
password_box = driver.find_element(By.ID, "password")
password_box.send_keys(password)

# Click the Login button
login_button = driver.find_element(By.XPATH, "//button[.//span[contains(text(), 'Login')]]")
login_button.click()

wait = WebDriverWait(driver, 20)
create_execution_btn = wait.until(EC.element_to_be_clickable((By.ID, "set-execution-btn")))
create_execution_btn.click()
time.sleep(2)

stream_select = Select(driver.find_element(By.ID, "stream"))
stream_select.deselect_all()
stream_select.select_by_visible_text("rbx_bcm_mma_sys")

test_plan_select = Select(driver.find_element(By.ID, "test_plan"))
test_plan_select.deselect_all()
test_plan_select.select_by_visible_text("BC_MMA_SYS.5_Master_Test_Plan")

xteam_select = Select(driver.find_element(By.ID, "xteam"))
xteam_select.deselect_all()
xteam_select.select_by_visible_text("Common")

category_select = Select(driver.find_element(By.ID, "category"))
category_select.deselect_all()
category_select.select_by_visible_text("Sanity")

variant_select = Select(driver.find_element(By.ID, "tc_variant"))
variant_select.select_by_visible_text("Vmax")

# Use value from mail for Life Cycle
life_cycle_select = Select(driver.find_element(By.ID, "life_cycle"))
life_cycle_select.select_by_visible_text(life_cycle_value)

# Use value from mail for Start Execution Time
start_time_input = driver.find_element(By.ID, "start_exec_time")
driver.execute_script("arguments[0].removeAttribute('readonly')", start_time_input)
start_time_input.clear()
start_time_input.send_keys(start_time)

auto_upload_select = Select(driver.find_element(By.ID, "auto_upload"))
auto_upload_select.select_by_visible_text("Only_Pass")

execution_type_select = Select(driver.find_element(By.ID, "execution_type"))
execution_type_select.select_by_visible_text("Stability_Run")

query_btn = wait.until(EC.element_to_be_clickable((By.ID, "query_test_suite_config")))
query_btn.click()
time.sleep(2)

sys_304_checkbox = wait.until(
    EC.element_to_be_clickable((By.CSS_SELECTOR, 'input[type="checkbox"].select-test-suite[test-suite-id="1"]'))
)
if not sys_304_checkbox.is_selected():
    sys_304_checkbox.click()

sys_303_checkbox = wait.until(
    EC.element_to_be_clickable((By.CSS_SELECTOR, 'input[type="checkbox"].select-test-suite[test-suite-id="5"]'))
)
if sys_303_checkbox.is_selected():
    sys_303_checkbox.click()
time.sleep(2)

# Use value from mail for Iteration
iteration_select2 = driver.find_element(By.XPATH, "//span[@title='Iteration is mandatory field']")
iteration_select2.click()
time.sleep(1)
iteration_search_box = driver.find_element(By.XPATH, "//input[@class='select2-search__field']")
iteration_search_box.send_keys(iteration_value)
time.sleep(1)
iteration_option = wait.until(EC.element_to_be_clickable((By.XPATH, f"//li[contains(@class,'select2-results__option') and text()='{iteration_value}']")))
iteration_option.click()

# Use value from mail for SW Build
swbuild_select2 = driver.find_element(By.XPATH, "//span[@title='Select SW build will auto-fill to all rows if they have the same Stream and not disabled']")
swbuild_select2.click()
time.sleep(1)
swbuild_search_box = driver.find_element(By.XPATH, "//input[@class='select2-search__field']")
swbuild_search_box.send_keys(swbuild_value)
time.sleep(1)
swbuild_option = wait.until(EC.element_to_be_clickable((By.XPATH, f"//li[contains(@class,'select2-results__option') and text()='{swbuild_value}']")))
swbuild_option.click()
time.sleep(1)

send_execution_plan_btn = wait.until(
    EC.element_to_be_clickable((By.CSS_SELECTOR, "button.btn-send-execution-plan"))
)
send_execution_plan_btn.click()
time.sleep(3)