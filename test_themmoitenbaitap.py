import sys
import os
import time
import random
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from openpyxl import Workbook

# Thêm đường dẫn tới thư mục chứa dữ liệu
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'doc', 'datatest')))
from data_Themmoitenbaitap import TEST_CASES_THEM_MOI_TEN_BAI_TAP

def login_for_test(driver, wait):
    # Bước 1: Mở trang Login
    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
    
    # Bước 2: Nhập Email
    email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
    email_input.clear()
    email_input.send_keys("hang2004@gmail.com")
    
    # Bước 3: Nhập Password
    pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
    pwd_input.clear()
    pwd_input.send_keys("0338424119")
    
    # Bước 4: Nhấn nút Login
    login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
    login_btn.click()
    
    time.sleep(3) # Chờ đăng nhập và chuyển trang thành công

def run_themBaiTap_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    
    try:
        # Bước 1: Nhấn vào thanh điều hướng trong sidebar (Assignments)
        try:
            sidebar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[2]")))
            sidebar_btn.click()
            time.sleep(1)
        except Exception as e:
            print("Không thể click vào sidebar hoặc đã ở đúng trang")
            
        # Lấy số lượng item hiện tại trong list trước khi thêm
        list_items_before = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_before = len(list_items_before)
        
        # Bước 2: Nhập Assignments name
        name_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[2]")))
        name_input.clear()
        name_input.send_keys(data['assignment_name'])
        
        # Bước 3: Chọn Question type (dropdown)
        try:
            type_select = Select(driver.find_element(By.XPATH, "/html/body/div[2]/select"))
            type_select.select_by_visible_text(data['question_type'])
        except Exception as e:
            print(f"Lỗi khi chọn Question type: {e}")
            
        # Bước 4: Nhập Question count
        count_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[3]")
        count_input.clear()
        count_input.send_keys(data['question_count'])
        
        # Bước 5: Set Open time
        open_time_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[4]")
        open_time_input.send_keys(data['open_time'])
        
        # Bước 6: Set Close time
        close_time_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[5]")
        close_time_input.send_keys(data['close_time'])
        
        # Bước 7: Checkbox Options (Show result / Show explanation)
        # Giả định XPaths dựa trên cấu trúc tuần tự: input[6] và input[7]
        try:
            if data['show_result']:
                show_result_cb = driver.find_element(By.XPATH, "/html/body/div[2]/input[6]")
                if not show_result_cb.is_selected():
                    show_result_cb.click()
            
            if data['show_explanation']:
                show_exp_cb = driver.find_element(By.XPATH, "/html/body/div[2]/input[7]")
                if not show_exp_cb.is_selected():
                    show_exp_cb.click()
        except:
            print("Không tìm thấy checkbox Show result/explanation (có thể không tồn tại trên UI này)")

        # Bước 8: Nhấn vào button Create
        create_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button[2]")
        create_btn.click()
        
        time.sleep(3) # Chờ xử lý
        
        # Xử lý alert nếu có
        alert_text = ""
        try:
            alert = driver.switch_to.alert
            alert_text = alert.text
            print(f"   [Alert UI]: {alert_text}")
            alert.accept()
        except:
            pass
            
        # Kiểm tra kết quả
        list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_after = len(list_items_after)
        
        is_actually_success = count_after > count_before
        
        # Đặc biệt cho TC05, kiểm tra message alert
        if data['id'] == "05" and "Question count must be > 0" in alert_text:
            is_actually_success = False # Coi như thành công vì bắt được đúng lỗi
            test_result = "Pass"
        elif is_actually_success == data['expect_success']:
            test_result = "Pass"
        else:
            test_result = "Fail"
            
        print(f"=> RESULT: {test_result}")
            
    except Exception as e:
        print(f"=> LỖI THỰC THI: {str(e)[:100]}")
            
    return test_result

def main():
    driver = webdriver.Chrome()
    driver.maximize_window()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    print("Đang thực hiện đăng nhập với tài khoản hang2004@gmail.com...")
    login_for_test(driver, wait)
    
    results = []
    
    for case in TEST_CASES_THEM_MOI_TEN_BAI_TAP:
        status = run_themBaiTap_test(driver, wait, case)
        results.append({
            "ID": case['id'],
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    # XUẤT FILE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "ThemTenBaiTap Test Report"
    
    ws.append(["ID", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['ID'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_themmoitenbaitap.xlsx"
    wb.save(report_file)
    
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
    driver.quit()

if __name__ == "__main__":
    main()
