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
from data_profile import TEST_CASES_PROFILE

def login_and_navigate_to_profile(driver, wait):
    """Thực hiện đăng nhập và chuyển hướng đến trang Profile"""
    print("   [System]: Đang thực hiện đăng nhập...")
    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
    try:
        # Điền form login
        email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
        email_input.clear()
        email_input.send_keys("hang2004@gmail.com")
        
        driver.find_element(By.XPATH, "/html/body/div[3]/input[2]").send_keys("0338424119")
        driver.find_element(By.XPATH, "/html/body/div[3]/button[1]").click()
        
        # Chờ đăng nhập thành công (chuyển trang)
        time.sleep(3)
        
        # Kiểm tra xem có đang ở trang login không (nếu có alert hoặc vẫn ở URL cũ)
        try:
            alert = driver.switch_to.alert
            print(f"   [Alert Login]: {alert.text}")
            alert.accept()
            return False
        except:
            pass
            
        if "login" in driver.current_url.lower():
            print("   [System]: Đăng nhập không thành công (Vẫn ở trang Login)")
            return False
            
        print("   [System]: Đăng nhập thành công. Đang mở trang Profile...")
        
        # Nhấn vào sidebar để mở Profile
        # Bước 3: Nhấn vào thanh điều hướng trong sidebar (/html/body/div[1]/div/button[3])
        try:
            profile_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[3]")))
            profile_btn.click()
        except:
            # Fallback: Thử mở sidebar trước bằng button[1]
            driver.find_element(By.XPATH, "/html/body/div[1]/div/button[1]").click()
            time.sleep(1)
            profile_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[3]")))
            profile_btn.click()
            
        time.sleep(2)
        return True
        
    except Exception as e:
        print(f"   [Error]: Lỗi trong quá trình chuẩn bị - {str(e)[:100]}")
        return False

def run_profile_test(driver, wait, data):
    print(f"\n==================================================")
    print(f"BẮT ĐẦU CHẠY: [{data['id']}] - {data['name_case']}")
    
    test_result = "Fail"
    is_success = False
    
    try:
        # Mỗi test case đảm bảo đang ở đúng trang Profile
        if not ("profile" in driver.current_url.lower() or "auth" not in driver.current_url.lower()):
             if not login_and_navigate_to_profile(driver, wait):
                 return "Fail (Login Error)"

        # Xử lý trường hợp cập nhật liên tiếp (TC10)
        if data.get("is_multiple"):
            all_success = True
            for update in data["updates"]:
                print(f"   -> Cập nhật: Name={update['name']}, Phone={update['phone']}")
                name_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div/div/form/div[1]/input")))
                name_input.clear()
                name_input.send_keys(update["name"])
                
                phone_input = driver.find_element(By.XPATH, "/html/body/div/div/form/div[3]/input")
                phone_input.clear()
                phone_input.send_keys(update["phone"])
                
                driver.find_element(By.XPATH, "/html/body/div/div/form/div[5]/button[1]").click()
                time.sleep(2)
                
                try:
                    # Chờ tối đa 5 giây để Alert xuất hiện
                    WebDriverWait(driver, 5).until(EC.alert_is_present())
                    alert = driver.switch_to.alert
                    alert_text = alert.text
                    print(f"      [Alert UI]: {alert_text}")
                    
                    success_keywords = ["success", "thành công", "thanh cong"]
                    if not any(kw in alert_text.lower() for kw in success_keywords):
                        all_success = False
                    alert.accept()
                except:
                    all_success = False
            
            if all_success:
                is_success = True
        else:
            # Các case thông thường
            name_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div/div/form/div[1]/input")))
            name_input.clear()
            name_input.send_keys(data['new_name'])
            
            phone_input = driver.find_element(By.XPATH, "/html/body/div/div/form/div[3]/input")
            phone_input.clear()
            phone_input.send_keys(data['new_phone'])
            
            # Click Update Profile
            driver.find_element(By.XPATH, "/html/body/div/div/form/div[5]/button[1]").click()
            time.sleep(2)
            
            try:
                # Chờ tối đa 5 giây để Alert xuất hiện
                WebDriverWait(driver, 5).until(EC.alert_is_present())
                alert = driver.switch_to.alert
                alert_text = alert.text
                print(f"   [Alert UI]: {alert_text}")
                
                # Kiểm tra từ khóa thành công (cả tiếng Anh và tiếng Việt)
                success_keywords = ["success", "thành công", "thanh cong"]
                if any(kw in alert_text.lower() for kw in success_keywords):
                    is_success = True
                alert.accept()
            except:
                print("   [System]: Không tìm thấy thông báo Alert (có thể do xử lý quá nhanh hoặc không có popup).")
                pass
                
        # Đánh giá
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
    
    print("--- KHỞI ĐỘNG KIỂM THỬ PROFILE ---")
    
    # Chuẩn bị lần đầu
    login_and_navigate_to_profile(driver, wait)
    
    results = []
    for case in TEST_CASES_PROFILE:
        status = run_profile_test(driver, wait, case)
        results.append({
            "ID": case['id'],
            "Testcase": case['name_case'],
            "Pass/Fail": status
        })
        
    # XUẤT FILE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "Profile Test Report"
    ws.append(["ID", "Testcase", "Pass/Fail"])
    for r in results:
        ws.append([r['ID'], r['Testcase'], r['Pass/Fail']])
    
    report_file = "report_profile.xlsx"
    wb.save(report_file)
    
    print(f"\n==================================================")
    print(f"Hoàn thành! Báo cáo Profile đã được lưu tại: {report_file}")
    driver.quit()

if __name__ == "__main__":
    main()
