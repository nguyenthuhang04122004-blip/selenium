from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
import time
import openpyxl
from openpyxl import Workbook
import sys
import os

# Thêm đường dẫn tới thư mục chứa dữ liệu
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'doc', 'datatest')))
from data_register import TEST_CASES

def run_test_case(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    is_success = False
    
    try:
        # Bước 1: Mở Login và chuyển hướng đến trang Register
        driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
        register_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[3]/button[2]")))
        register_btn.click()
        time.sleep(1)
        
        # Bước 2: Điền thông tin form theo Xpath trong register.md
        fname_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
        fname_input.clear()
        fname_input.send_keys(data['fullname'])
        
        email_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
        email_input.clear()
        email_input.send_keys(data['email'])
        
        phone_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[3]")
        phone_input.clear()
        phone_input.send_keys(data['phone'])
        
        pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[4]")
        pwd_input.clear()
        pwd_input.send_keys(data['password'])
        
        # Bước 3: Chọn vai trò
        try:
            role_select_elem = driver.find_element(By.XPATH, "/html/body/div[3]/select")
            role_select = Select(role_select_elem)
            role_select.select_by_value(data['role'])
        except:
            pass
        
        # Bước 4: Click Register
        driver.find_element(By.XPATH, "/html/body/div[3]/button[1]").click()
        time.sleep(2)
        
        # XỬ LÝ ALERT TỰ ĐỘNG
        try:
            alert = driver.switch_to.alert
            alert_text = alert.text
            print(f"   [Alert UI]: {alert_text}")
            # Nếu alert chứa 'success' thì coi là thành công
            if "success" in alert_text.lower():
                is_success = True
            alert.accept()
        except:
            # Nếu không có alert, kiểm tra chuyển hướng
            is_success = any(keyword in driver.current_url.lower() for keyword in ["home", "student", "teacher", "dashboard"])

        # Bước 5: Đánh giá kết quả
        if is_success == data['expect_success']:
            test_result = "Pass"
            print(f"=> RESULT: PASS")
        else:
            test_result = "Fail"
            print(f"=> RESULT: FAIL (Mong đợi: {'Thành công' if data['expect_success'] else 'Thất bại'})")
            
    except Exception as e:
        print(f"=> LỖI THỰC THI: {str(e)[:100]}")
        try:
            driver.switch_to.alert.accept()
        except:
            pass
            
    return test_result

def main():
    driver = webdriver.Chrome()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    results_list = []
    
    # Lặp qua bộ DataTest
    for case in TEST_CASES:
        status = run_test_case(driver, wait, case)
        results_list.append({
            "ID": case['id'],
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    # XUẤT FILE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "Test Report"
    
    ws.append(["ID", "Testcase", "Pass/Fail"])
    for res in results_list:
        ws.append([res['ID'], res['Testcase'], res['Pass/Fail']])
    
    report_file = "report_register.xlsx"
    wb.save(report_file)
    
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
    driver.quit()

if __name__ == "__main__":
    main()
