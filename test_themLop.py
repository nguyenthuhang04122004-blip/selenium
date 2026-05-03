import sys
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import openpyxl
from openpyxl import Workbook
import random

# Thêm đường dẫn tới thư mục chứa dữ liệu
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'doc', 'datatest')))
from data_Themlop import TEST_CASES_THEM_LOP

def login_for_test(driver, wait):
    # Bước 1: Mở trang Login
    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
    
    # Bước 2: Nhập Email
    email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
    email_input.clear()
    email_input.send_keys("toducminh2004@gmail.com")
    
    # Bước 3: Nhập Password
    pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
    pwd_input.clear()
    pwd_input.send_keys("User123!@#")
    
    # Bước 4: Nhấn nút Login
    login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
    login_btn.click()
    
    time.sleep(3) # Chờ đăng nhập và chuyển trang thành công

def run_themLop_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    
    try:
        # Bước 3: Nhấn vào thanh điều hướng trong sidebar (Classes)
        try:
            sidebar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[1]")))
            sidebar_btn.click()
            time.sleep(1)
        except Exception as e:
            print("Không thể click vào sidebar hoặc đã ở đúng trang")
            
        # Lấy số lượng item hiện tại trong list trước khi thêm
        list_items_before = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_before = len(list_items_before)
        print(f"Số lượng item trước khi thêm: {count_before}")
        
        # Bước 4: Nhập Class Name
        class_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[2]")))
        class_input.clear()
        
        # Để đảm bảo test case thành công không bị trùng lặp tên (nếu hệ thống chặn trùng)
        input_name = data['class_name']
        if data['expect_success'] and input_name != "":
            input_name = f"{input_name}_{random.randint(1000, 9999)}"
            
        class_input.send_keys(input_name)
        
        # Bước 5: Nhấn vào button Create
        add_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button[2]")
        add_btn.click()
        
        time.sleep(3) # Chờ xử lý thêm lớp
        
        # Xử lý alert nếu có
        try:
            alert = driver.switch_to.alert
            alert_text = alert.text
            print(f"   [Alert UI]: {alert_text}")
            alert.accept()
        except:
            pass
            
        # Bước 6: Kiểm tra kết quả qua list
        list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_after = len(list_items_after)
        print(f"Số lượng item sau khi thêm: {count_after}")
        
        # Bước 7: Đánh giá kết quả
        is_actually_success = count_after > count_before
        
        if is_actually_success == data['expect_success']:
            test_result = "Pass"
            print(f"=> RESULT: PASS")
        else:
            test_result = "Fail"
            print(f"=> RESULT: FAIL (Mong đợi thành công: {data['expect_success']}, Thực tế: {is_actually_success})")
            
    except Exception as e:
        print(f"=> LỖI THỰC THI: {str(e)[:100]}")
            
    return test_result

def main():
    driver = webdriver.Chrome()
    driver.maximize_window()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    # Thực hiện login 1 lần
    print("Đang thực hiện đăng nhập...")
    login_for_test(driver, wait)
    
    results = []
    
    for case in TEST_CASES_THEM_LOP:
        status = run_themLop_test(driver, wait, case)
        results.append({
            "ID": case['id'],
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    # XUẤT FILE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "ThemLop Test Report"
    
    ws.append(["ID", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['ID'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_themLop.xlsx"
    wb.save(report_file)
    
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
    driver.quit()

if __name__ == "__main__":
    main()
