import random
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
import time
from openpyxl import Workbook

EXISTING_BT_NAME = f"Bài Tập Chương {random.randint(1000, 9999)}"

# ===== DỮ LIỆU KIỂM THỬ THÊM MỚI BÀI TẬP =====
TEST_CASES_THEM_BAI_TAP = [
    {
        "id": "TC_BT_01", 
        "name": "Happy case: Thêm bài tập thành công", 
        "bt_name": EXISTING_BT_NAME,
        "select_index": 1, # Chọn option thứ 2 trong dropdown
        "description": "Làm tất cả bài tập SGK",
        "start_date": "01052026", # Tùy thuộc vào input date của trình duyệt, thường format là DDMMYYYY
        "end_date": "10052026",
        "expect_success": True
    },
    {
        "id": "TC_BT_02", 
        "name": "Lỗi: Để trống Tên bài tập", 
        "bt_name": "",
        "select_index": 1,
        "description": "Làm tất cả bài tập SGK",
        "start_date": "01052026",
        "end_date": "10052026",
        "expect_success": False
    },
    {
        "id": "TC_BT_03", 
        "name": "Lỗi: Không chọn Lớp", 
        "bt_name": "Bài Tập Chương 2",
        "select_index": 0, # Option mặc định (thường là trống hoặc "Chọn lớp...")
        "description": "Làm thêm SBT",
        "start_date": "01052026",
        "end_date": "10052026",
        "expect_success": False
    },
    {
        "id": "TC_BT_04", 
        "name": "Lỗi: Ngày kết thúc < Ngày bắt đầu", 
        "bt_name": "Bài Tập Chương 3",
        "select_index": 1,
        "description": "Kiểm tra thử",
        "start_date": "15052026",
        "end_date": "05052026",
        "expect_success": False
    },
    {
        "id": "TC_BT_05", 
        "name": "Luồng phụ: Trùng Tên bài tập trong cùng Lớp", 
        "bt_name": EXISTING_BT_NAME, # Trùng với TC01
        "select_index": 1,
        "description": "Làm lại cho chắc",
        "start_date": "10052026",
        "end_date": "20052026",
        "expect_success": False
    }
]

def login_for_test(driver, wait):
    # Đăng nhập bằng tài khoản Giáo viên (do chức năng này dành cho GV)
    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
    email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
    email_input.clear()
    email_input.send_keys("toducminh2004@gmail.com") # Sửa thành tài khoản GV hợp lệ nếu có
    
    pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
    pwd_input.clear()
    pwd_input.send_keys("User123!@#")
    
    login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
    login_btn.click()
    
    time.sleep(3) # Chờ login hoàn tất

def run_themBaiTap_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    
    try:
        # Bước 1: Nhấn vào thanh điều hướng trong sidebar: /html/body/div[1]/div/button[2]
        try:
            sidebar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[2]")))
            sidebar_btn.click()
            time.sleep(1)
        except Exception as e:
            print("Không thể click vào sidebar hoặc đã ở đúng trang")
            
        # Lấy số lượng item trước khi thêm để đánh giá kết quả
        list_items_before = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_before = len(list_items_before)
        
        # Bước 2: Chọn vào textfield: /html/body/div[2]/input[2]
        name_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[2]")))
        name_input.clear()
        name_input.send_keys(data['bt_name'])
        
        # Bước 3: Chọn dropdown: /html/body/div[2]/select
        try:
            select_element = driver.find_element(By.XPATH, "/html/body/div[2]/select")
            select = Select(select_element)
            if len(select.options) > data['select_index']:
                select.select_by_index(data['select_index'])
        except Exception as e:
            print("Lỗi khi chọn dropdown Lớp:", e)
            
        # Bước 4: Chọn vào textfield: /html/body/div[2]/input[3]
        desc_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[3]")
        desc_input.clear()
        desc_input.send_keys(data['description'])
        
        # Bước 5: Chọn vào input date (Ngày bắt đầu): /html/body/div[2]/input[4]
        start_date_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[4]")
        start_date_input.send_keys(data['start_date'])
        
        # Bước 6: Chọn vào input date (Ngày kết thúc): /html/body/div[2]/input[5]
        end_date_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[5]")
        end_date_input.send_keys(data['end_date'])
        
        # Bước 7: Chọn vào button lưu: /html/body/div[2]/button[2]
        add_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button[2]")
        add_btn.click()
        
        time.sleep(3) # Chờ API xử lý
        
        # Xử lý alert báo lỗi (nếu có)
        try:
            alert = driver.switch_to.alert
            print(f"   [Alert UI]: {alert.text}")
            alert.accept()
        except:
            pass
            
        # Đếm số lượng item sau khi thêm
        list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
        count_after = len(list_items_after)
        
        is_success = count_after > count_before
        
        if is_success == data['expect_success']:
            test_result = "Pass"
            print("=> RESULT: PASS")
        else:
            test_result = "Fail"
            print(f"=> RESULT: FAIL (Mong đợi thành công: {data['expect_success']}, Thực tế: {is_success})")
            
    except Exception as e:
        print(f"=> LỖI THỰC THI: {str(e)[:100]}")
            
    return test_result

def main():
    driver = webdriver.Chrome()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    print("Đang thực hiện đăng nhập...")
    login_for_test(driver, wait)
    
    results = []
    
    for index, case in enumerate(TEST_CASES_THEM_BAI_TAP, start=1):
        status = run_themBaiTap_test(driver, wait, case)
        results.append({
            "STT": index,
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    # Xuất báo cáo ra file Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "ThemBaiTap Test Report"
    
    ws.append(["STT", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['STT'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_themBaiTap.xlsx"
    wb.save(report_file)
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
    
    driver.quit()

if __name__ == "__main__":
    main()
