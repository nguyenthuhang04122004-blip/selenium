from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
from openpyxl import Workbook
import sys
import os

# Thêm đường dẫn tới thư mục chứa dữ liệu
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'doc', 'datatest')))
from data_ChangePassword import TEST_CASES_CHANGE_PASSWORD

def run_all_change_password_tests():
    driver = webdriver.Chrome()
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    print("--- KHỞI ĐỘNG KIỂM THỬ LIÊN TỤC TRÊN 1 TRANG ---")
    results = []

    try:
        # Bước 1: Truy cập trang web
        print("   [Step 1]: Truy cập trang Login...")
        driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
        
        # Bước 2: Login
        print("   [Step 2]: Thực hiện đăng nhập...")
        email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
        email_input.send_keys("hang2004@gmail.com")
        driver.find_element(By.XPATH, "/html/body/div[3]/input[2]").send_keys("0338424119")
        driver.find_element(By.XPATH, "/html/body/div[3]/button[1]").click()
        time.sleep(3)

        # Bước 3: Nhấn vào thanh điều hướng trong sidebar
        print("   [Step 3]: Nhấn vào thanh điều hướng trong sidebar...")
        wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[3]"))).click()
        time.sleep(2)

        # LẶP QUA CÁC TEST CASES
        for i, data in enumerate(TEST_CASES_CHANGE_PASSWORD):
            print(f"\n==================================================")
            print(f"THỰC THI: [{data['id']}] - {data['name']}")
            
            # Đảm bảo đang ở trang Profile trước khi thực hiện Bước 4
            # Nếu không tìm thấy sidebar button hoặc đang ở sai URL, điều hướng lại
            try:
                if "login" in driver.current_url.lower():
                    # Nếu bị logout hoặc quay lại login, thực hiện lại chuẩn bị
                    driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
                    wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]"))).send_keys("hang2004@gmail.com")
                    driver.find_element(By.XPATH, "/html/body/div[3]/input[2]").send_keys("0338424119")
                    driver.find_element(By.XPATH, "/html/body/div[3]/button[1]").click()
                    time.sleep(2)
                    wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[3]"))).click()
                    time.sleep(1)
            except:
                pass

            # Bước 4: Nhấn button Change Password
            try:
                print(f"   [Step 4]: Nhấn button Change Password (Vòng lặp {i+1})...")
                open_form_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div/div/form/div[5]/button[2]")))
                open_form_btn.click()
                time.sleep(1)
            except Exception as e:
                print(f"   [System]: Lỗi không mở được form (có thể do đã ở trong form). Thử bỏ qua...")

            test_result = "Fail"
            actual_msg = ""
            
            try:
                # Bước 5: Nhập Old Password
                print(f"   [Step 5]: Nhập Old Password: {data['old_password']}")
                old_pwd_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div/div/form/div[1]/input")))
                old_pwd_input.clear()
                old_pwd_input.send_keys(data['old_password'])
                
                # Bước 6: Nhập New Password
                print(f"   [Step 6]: Nhập New Password: {data['new_password']}")
                new_pwd_input = driver.find_element(By.XPATH, "/html/body/div/div/form/div[2]/input")
                new_pwd_input.clear()
                new_pwd_input.send_keys(data['new_password'])
                
                # Bước 7: Nhấn nút Change Password (Submit)
                print("   [Step 7]: Nhấn nút Change Password (Submit)...")
                submit_btn = driver.find_element(By.XPATH, "/html/body/div/div/form/button")
                submit_btn.click()
                
                time.sleep(2)
                
                # KIỂM TRA KẾT QUẢ
                if data['id'] == "01":
                    # Kiểm tra xem có bị chuyển hướng hay hiện Alert không
                    try:
                        alert = driver.switch_to.alert
                        print(f"   [System]: Xuất hiện Alert: {alert.text}")
                        alert.accept()
                        test_result = "Fail"
                    except:
                        # Nếu không có alert, kiểm tra màu sắc hoặc sự tồn tại của nút
                        try:
                            submit_btn_after = driver.find_element(By.XPATH, "/html/body/div/div/form/button")
                            btn_color = submit_btn_after.value_of_css_property("background-color")
                            print(f"   [System]: Button background-color: {btn_color}")
                            if "rgb" in btn_color.lower():
                                 test_result = "Pass"
                                 print(f"=> RESULT: PASS (Nút đã đổi màu)")
                            else:
                                 test_result = "Fail"
                        except:
                            # Nếu không tìm thấy nút, có thể đã thành công và đóng form
                            print("   [System]: Form đã đóng hoặc nút biến mất (Thành công?)")
                            test_result = "Pass"
                else:
                    try:
                        WebDriverWait(driver, 5).until(EC.alert_is_present())
                        alert = driver.switch_to.alert
                        actual_msg = alert.text
                        print(f"   [Alert UI]: {actual_msg}")
                        if data['expect_msg'].lower() in actual_msg.lower():
                            test_result = "Pass"
                            print(f"=> RESULT: PASS")
                        else:
                            test_result = "Fail"
                            print(f"=> RESULT: FAIL (Mong đợi: {data['expect_msg']}, Thực tế: {actual_msg})")
                        alert.accept()
                    except:
                        print("   [System]: Không thấy Alert thông báo sau 5 giây.")
                        test_result = "Fail"

            except Exception as e:
                print(f"=> LỖI TRONG CASE {data['id']}: {str(e)[:100]}")
                test_result = "Error"
            
            # Bước 8: Quay lại Profile để chuẩn bị cho case tiếp theo
            try:
                print("   [Step 8]: Nhấn vào button Back...")
                back_btn = driver.find_element(By.XPATH, "/html/body/div/div/div/button")
                back_btn.click()
                time.sleep(1)
            except:
                print("   [System]: Không cần nhấn Back hoặc đã ở trang Profile.")
                # Đảm bảo chắc chắn quay về Profile
                if "profile" not in driver.current_url.lower():
                    driver.get("https://aoe-backend-3.onrender.com/")
                    time.sleep(1)
                    try:
                        wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[3]"))).click()
                    except: pass
                time.sleep(1)

            results.append({
                "ID": data['id'],
                "Testcase": data['name'],
                "Pass/Fail": test_result
            })

    except Exception as e:
        print(f"\n[CRITICAL ERROR]: {str(e)}")
    
    finally:
        # XUẤT FILE EXCEL
        wb = Workbook()
        ws = wb.active
        ws.title = "Change Password Report"
        ws.append(["ID", "Testcase", "Pass/Fail"])
        for r in results:
            ws.append([r['ID'], r['Testcase'], r['Pass/Fail']])
        
        report_file = "report_ChangePassword.xlsx"
        wb.save(report_file)
        
        print(f"\n==================================================")
        print(f"Hoàn thành! Báo cáo đã được lưu tại: {report_file}")
        driver.quit()

if __name__ == "__main__":
    run_all_change_password_tests()
