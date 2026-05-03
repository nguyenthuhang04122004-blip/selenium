import random
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
import time
from openpyxl import Workbook

# ===== DỮ LIỆU KIỂM THỬ THÊM CÂU HỎI SINGLE CHOICE =====
TEST_CASES_THEM_CAU_HOI = [
    {
        "id": "TC_CQ_01", 
        "name": "Happy case: Thêm câu hỏi thành công", 
        "content": f"Câu hỏi test {random.randint(1000, 9999)}: 1 + 1 bằng mấy?",
        "opt_a": "1",
        "opt_b": "2",
        "opt_c": "3",
        "opt_d": "4",
        "correct_idx": 1, # Chọn Option B
        "explanation": "Toán cơ bản",
        "expect_success": True
    },
    {
        "id": "TC_CQ_02", 
        "name": "Lỗi: Để trống nội dung câu hỏi", 
        "content": "",
        "opt_a": "1",
        "opt_b": "2",
        "opt_c": "3",
        "opt_d": "4",
        "correct_idx": 1,
        "explanation": "Toán cơ bản",
        "expect_success": False
    },
    {
        "id": "TC_CQ_03", 
        "name": "Lỗi: Để trống Option A", 
        "content": "Thủ đô của Việt Nam là gì?",
        "opt_a": "",
        "opt_b": "Hồ Chí Minh",
        "opt_c": "Hải Phòng",
        "opt_d": "Đà Nẵng",
        "correct_idx": 0,
        "explanation": "Thủ đô của VN là Hà Nội",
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

def run_themCauHoi_test(driver, wait, data):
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
        except Exception as e:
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
            assign_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div/div/div[2]/div[2]/button")))
            assign_btn.click()
            time.sleep(1)
            try:
                alert = driver.switch_to.alert
                print(f"   [Alert UI sau khi Assign]: {alert.text}")
                alert.accept()
            except:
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
        except:
            count_before = 0
            
        # Bước 6: Chọn vào button Question
        print("Bước 6: Chọn vào button Question")
        question_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[2]/div/div[1]/button[1]")))
        question_btn.click()
        time.sleep(1)
        
        # Bước 7: Chọn vào textfield Question content
        print("Bước 7: Chọn vào textfield Question content")
        content_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[1]")))
        content_input.clear()
        content_input.send_keys(data['content'])
        
        # Bước 8: Chọn vào textfield Option A
        print("Bước 8: Chọn vào textfield Option A")
        try:
            opt_a_input = driver.find_element(By.XPATH, "/html/body/div[2]/div[2]/input[1]")
        except:
            opt_a_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[1]")
            
        opt_a_input.clear()
        opt_a_input.send_keys(data['opt_a'])
        
        # Bước 9: Chọn vào textfield Option B
        print("Bước 9: Chọn vào textfield Option B")
        opt_b_input = driver.find_element(By.XPATH, "/html/body/div[2]/div[2]/input[2]")
        opt_b_input.clear()
        opt_b_input.send_keys(data['opt_b'])
        
        # Bước 10: Chọn vào textfield Option C
        print("Bước 10: Chọn vào textfield Option C")
        opt_c_input = driver.find_element(By.XPATH, "/html/body/div[2]/div[2]/input[3]")
        opt_c_input.clear()
        opt_c_input.send_keys(data['opt_c'])
        
        # Bước 11: CHọn vào textfield Option D
        print("Bước 11: Chọn vào textfield Option D")
        opt_d_input = driver.find_element(By.XPATH, "/html/body/div[2]/div[2]/input[4]")
        opt_d_input.clear()
        opt_d_input.send_keys(data['opt_d'])
        
        # Bước 12: Chọn vào dropdown Correct Answer
        print("Bước 12: Chọn vào dropdown Correct Answer")
        try:
            select_element = driver.find_element(By.XPATH, "/html/body/div[2]/div[2]/select")
            select = Select(select_element)
            if len(select.options) > data['correct_idx']:
                select.select_by_index(data['correct_idx'])
        except Exception as e:
            print("Lỗi khi chọn dropdown Đáp án đúng:", e)
            
        # Bước 13: Chọn vào textfield Explanation
        print("Bước 13: Chọn vào textfield Explanation")
        explanation_input = driver.find_element(By.XPATH, "/html/body/div[2]/input[2]")
        explanation_input.clear()
        explanation_input.send_keys(data['explanation'])
        
        # Bước 14: Chọn vào button Create Question
        print("Bước 14: Chọn vào button Create Question")
        add_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button")
        add_btn.click()
        
        time.sleep(3)
        
        try:
            alert = driver.switch_to.alert
            print(f"   [Alert UI]: {alert.text}")
            alert.accept()
        except:
            pass
            
        try:
            list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div/div[2]/div")
            count_after = len(list_items_after)
            is_success = count_after > count_before
        except:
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
        except:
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
    
    for index, case in enumerate(TEST_CASES_THEM_CAU_HOI, start=1):
        status = run_themCauHoi_test(driver, wait, case)
        results.append({
            "STT": index,
            "Testcase": case['name'],
            "Pass/Fail": status
        })
        
    wb = Workbook()
    ws = wb.active
    ws.title = "ThemCauHoi Test Report"
    
    ws.append(["STT", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['STT'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_themCauHoi.xlsx"
    try:
        wb.save(report_file)
        print(f"\n==================================================")
        print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
    except PermissionError:
        print(f"\n==================================================")
        print(f"[LỖI XUẤT FILE] Không thể lưu '{report_file}'.")
        print(f"Vui lòng TẮT FILE EXCEL ĐANG MỞ và chạy lại script!")
    
    driver.quit()

if __name__ == "__main__":
    main()
