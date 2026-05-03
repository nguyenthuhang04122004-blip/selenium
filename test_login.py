from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import openpyxl
from openpyxl import Workbook
import sys
import os

# Thêm đường dẫn tới thư mục chứa dữ liệu
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'doc', 'datatest')))
from data_login import TEST_CASES_LOGIN

def run_login_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    is_success = False
    
    try:
        # Bước 1: Mở trang Login
        driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
        
        # Bước 2: Nhập Email
        email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
        email_input.clear()
        email_input.send_keys(data['email'])
        
        # Bước 3: Nhập Password
        pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
        pwd_input.clear()
        pwd_input.send_keys(data['password'])
        
        # Bước 4: Nhấn nút Login
        login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
        login_btn.click()
        
        time.sleep(2)
        
        # XỬ LÝ ALERT
        try:
            alert = driver.switch_to.alert
            alert_text = alert.text
            print(f"   [Alert UI]: {alert_text}")
            alert.accept()
            is_success = False
        except:
            # Nếu không có alert, kiểm tra chuyển hướng
            current_url = driver.current_url.lower()
            # Thành công nếu URL không còn ở trang login và chứa các từ khóa trang chủ
            is_success = any(keyword in current_url for keyword in ["home", "dashboard", "index", "student", "teacher"]) and "login" not in current_url

        # Bước 5: Đánh giá
        if is_success == data['expect_success']:
            test_result = "Pass"
            print(f"=> RESULT: PASS")
        else:
            test_result = "Fail"
            print(f"=> RESULT: FAIL (Mong đợi: {'Thành công' if data['expect_success'] else 'Báo lỗi'})")
            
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
    
    results = []
    
    for case in TEST_CASES_LOGIN:
        status = run_login_test(driver, wait, case)
        results.append({
            "ID": case['id'],
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    # XUẤT FILE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "Login Test Report"
    
    ws.append(["ID", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['ID'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_login.xlsx"
    wb.save(report_file)
    
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo đăng nhập đã được lưu tại: {report_file}")
    driver.quit()

if __name__ == "__main__":
    main()
