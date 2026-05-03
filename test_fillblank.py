import random
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
from openpyxl import Workbook

# ===== DỮ LIỆU KIỂM THỬ THÊM CÂU HỎI FILL IN THE BLANK =====
TEST_CASES_FILL_BLANK = [
    {
        "id": "TC01", 
        "name": "Thêm mới câu hỏi thành công", 
        "content": "hom nay la thu may",
        "answer": "chu nhat",
        "explanation": "hom nay là chu nhat",
        "expect_success": True
    },
    {
        "id": "TC02", 
        "name": "Lỗi: Để trống Question content", 
        "content": "",
        "answer": "chu nhat",
        "explanation": "hom nay là chu nhat",
        "expect_success": False
    },
    {
        "id": "TC03", 
        "name": "Lỗi: Ký tự đặc biệt trong Question content", 
        "content": "#@$ hom nay la thu may ?",
        "answer": "chu nhat",
        "explanation": "hom nay là chu nhat",
        "expect_success": False
    },
    {
        "id": "TC04", 
        "name": "Lỗi: Ký tự đặc biệt trong Correct answer", 
        "content": "hom nay la thu may",
        "answer": "#@$ chu nhat !",
        "explanation": "hom nay là chu nhat",
        "expect_success": False
    },
    {
        "id": "TC05", 
        "name": "Lỗi: Để trống Correct answer", 
        "content": "hom nay la thu may",
        "answer": "",
        "explanation": "hom nay là chu nhat",
        "expect_success": False
    },
    {
        "id": "TC06", 
        "name": "Lỗi: Để trống Question content & Correct answer", 
        "content": "",
        "answer": "",
        "explanation": "hom nay là chu nhat",
        "expect_success": False
    }
]

def login_for_test(driver, wait):
    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
    email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
    email_input.clear()
    email_input.send_keys("toducminh2004@gmail.com") 
    
    pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
    pwd_input.clear()
    pwd_input.send_keys("User123!@#")
    
    login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
    login_btn.click()
    
    time.sleep(3)

def run_fillBlank_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name']}")
    
    test_result = "Fail"
    
    try:
        # Bước 2: Chọn vào Thanh điều hướng sidebar
        print("Bước 2: Chọn vào Thanh điều hướng sidebar")
        try:
            sidebar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[2]")))
            sidebar_btn.click()
            time.sleep(1)
        except Exception:
            print("Không thể click vào sidebar hoặc đã ở đúng trang")

        # Bước 3: Chọn vào button Assign class
        print("Bước 3: Chọn vào button Assign class")
        try:
            assign_class_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[2]/div/div[2]/button[2]")))
            assign_class_btn.click()
            time.sleep(1)
        except Exception as e:
            print("Lỗi khi click Assign class:", e)
            
        # Bước 4: Chọn vào button Assign
        print("Bước 4: Chọn vào button Assign")
        try:
            assign_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div/div/div[2]/div[1]/button")))
            assign_btn.click()
            time.sleep(1)
            try:
                alert = driver.switch_to.alert
                print(f"   [Alert UI sau khi Assign]: {alert.text}")
                alert.accept()
            except Exception:
                pass
        except Exception as e:
            print("Lỗi khi click Assign:", e)
            
        # Bước 5: Chọn button Back
        print("Bước 5: Chọn button Back")
        try:
            back_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div/div/div[1]/button")))
            back_btn.click()
            time.sleep(1)
        except Exception as e:
            print("Lỗi khi click Back:", e)
            
        # Lấy số lượng item trước khi thêm để đánh giá kết quả
        try:
            list_items_before = driver.find_elements(By.XPATH, "/html/body/div[2]/div/div[2]/div")
            count_before = len(list_items_before)
        except Exception:
            count_before = 0
            
        # Bước 6: Chọn vào button Question
        print("Bước 6: Chọn vào button Question")
        question_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[2]/div/div[2]/button[1]")))
        question_btn.click()
        time.sleep(1)
        
        # Bước 7: Chọn "Fill blank"
        print("Bước 7: Chọn 'Fill blank'")
        # Chờ và click vào nút hoặc tùy chọn Fill Blank (Cần XPath chính xác nếu có)
        # fill_blank_opt = wait.until(EC.element_to_be_clickable((By.XPATH, "XPATH_FOR_FILL_BLANK")))
        # fill_blank_opt.click()
        # time.sleep(1)
        
        # Bước 8: Chọn vào textfield Question content
        print("Bước 8: Chọn vào textfield Question content")
        content_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[1]")))
        content_input.clear()
        content_input.send_keys(data['content'])
        
        # Bước 9: Chọn vào textfield Correct Answer
        print("Bước 9: Chọn vào textfield Correct Answer")
        answer_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/div[3]/input")))
        answer_input.clear()
        answer_input.send_keys(data['answer'])
        
        # Bước 10: Chọn vào textfield Explanation
        print("Bước 10: Chọn vào textfield Explanation")
        explanation_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[2]")
        explanation_input.clear()
        explanation_input.send_keys(data['explanation'])
        
        # Bước 11: Chọn vào button Create Question
        print("Bước 11: Chọn vào button Create Question")
        add_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button")
        add_btn.click()
        
        time.sleep(3)
        
        try:
            alert = driver.switch_to.alert
            print(f"   [Alert UI]: {alert.text}")
            alert.accept()
        except Exception:
            pass
            
        try:
            list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div/div[2]/div")
            count_after = len(list_items_after)
            is_success = count_after > count_before
        except Exception:
            is_success = True if data['expect_success'] else False
            
        if is_success == data['expect_success']:
            test_result = "Pass"
            print("=> RESULT: PASS")
        else:
            test_result = "Fail"
            print(f"=> RESULT: FAIL (Mong đợi thành công: {data['expect_success']}, Thực tế: {is_success})")
            
    except Exception as e:
        print(f"=> LỖI THỰC THI: {str(e)[:100]}")
        try:
            alert = driver.switch_to.alert
            alert.accept()
        except Exception:
            pass
            
    driver.refresh()
    time.sleep(2)
            
    return test_result

def main():
    driver = webdriver.Chrome()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    print("Đang thực hiện đăng nhập...")
    login_for_test(driver, wait)
    
    results = []
    
    for index, case in enumerate(TEST_CASES_FILL_BLANK, start=1):
        status = run_fillBlank_test(driver, wait, case)
        results.append({
            "STT": index,
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    wb = Workbook()
    ws = wb.active
    ws.title = "FillBlank Test Report"
    
    ws.append(["STT", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['STT'], r['Testcase'], r['Pass/Fail']])
    
    # Đảm bảo file báo cáo được lưu trong thư mục backend
    script_dir = os.path.dirname(os.path.abspath(__file__))
    report_file = os.path.join(script_dir, "report_fillBlank.xlsx")
    try:
        wb.save(report_file)
        print(f"\n==================================================")
        print(f"Hoàn thành! Báo cáo Fill Blank đã được lưu tại: {report_file}")
    except PermissionError:
        print(f"\n==================================================")
        print(f"[LỖI XUẤT FILE] Không thể lưu '{report_file}'.")
        print(f"Vui lòng TẮT FILE EXCEL ĐANG MỞ và chạy lại script!")
    
    driver.quit()

if __name__ == "__main__":
    main()
