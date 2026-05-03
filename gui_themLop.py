from flask import Flask, render_template, Response, request, stream_with_context
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import time
import json
import random
import openpyxl
from openpyxl import Workbook
import os
import threading

from flask_cors import CORS

app = Flask(__name__)
CORS(app)

# Cho phép nhúng vào Iframe từ bất kỳ đâu (hoặc cấu hình cụ thể)
@app.after_request
def after_request(response):
    response.headers.add('Access-Control-Allow-Origin', '*')
    response.headers.add('Access-Control-Allow-Headers', 'Content-Type,Authorization')
    response.headers.add('Access-Control-Allow-Methods', 'GET,PUT,POST,DELETE,OPTIONS')
    # Quan trọng: Cho phép Iframe
    response.headers['X-Frame-Options'] = 'ALLOWALL'
    return response

# Logic từ test_themLop.py
def run_selenium_test(email, password, base_class_name):
    yield json.dumps({"type": "progress", "value": 5, "status": "Khởi tạo trình duyệt..."}) + "\n"
    
    chrome_options = Options()
    # chrome_options.add_argument("--headless") # Uncomment if you want headless
    driver = webdriver.Chrome(options=chrome_options)
    driver.implicitly_wait(5)
    wait = WebDriverWait(driver, 10)
    
    try:
        # Step 1: Login
        yield json.dumps({"type": "log", "message": f"Đang đăng nhập với email: {email}", "level": "info"}) + "\n"
        driver.get("https://aoe-backend-3.onrender.com/pages/auth/login.html")
        
        email_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[3]/input[1]")))
        email_input.clear()
        email_input.send_keys(email)
        
        pwd_input = driver.find_element(By.XPATH, "/html/body/div[3]/input[2]")
        pwd_input.clear()
        pwd_input.send_keys(password)
        
        login_btn = driver.find_element(By.XPATH, "/html/body/div[3]/button[1]")
        login_btn.click()
        
        time.sleep(3)
        yield json.dumps({"type": "progress", "value": 30, "status": "Đã đăng nhập. Bắt đầu test cases..."}) + "\n"

        # Dữ liệu test cases
        EXISTING_CLASS_NAME = f"{base_class_name} {random.randint(1000, 9999)}"
        test_cases = [
            {"id": "TC_TL_01", "name": "Happy case: Thêm lớp thành công", "class_name": EXISTING_CLASS_NAME, "expect_success": True},
            {"id": "TC_TL_02", "name": "Lỗi: Để trống Tên Lớp", "class_name": "", "expect_success": False},
            {"id": "TC_TL_03", "name": "Lỗi: Tên Lớp quá dài", "class_name": "Lớp Toán Học 10A1 Dành Cho Học Sinh Giỏi Cấp Thành Phố", "expect_success": False},
            {"id": "TC_TL_04", "name": "Lỗi: Tên Lớp chứa ký tự đặc biệt", "class_name": "Lớp Toán @#$%", "expect_success": False},
            {"id": "TC_TL_05", "name": "Luồng phụ: Tên Lớp đã tồn tại", "class_name": EXISTING_CLASS_NAME, "expect_success": False},
            {"id": "TC_TL_06", "name": "Lỗi: Thêm lớp với dữ liệu chứa toàn khoảng trắng", "class_name": "     ", "expect_success": False},
        ]

        results = []
        total = len(test_cases)

        for i, data in enumerate(test_cases):
            yield json.dumps({"type": "log", "message": f"Chạy [{data['id']}] - {data['name']}", "level": "info"}) + "\n"
            
            # Click sidebar to ensure we are on class page
            try:
                sidebar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/div[1]/div/button[1]")))
                sidebar_btn.click()
                time.sleep(1)
            except:
                pass
            
            list_items_before = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
            count_before = len(list_items_before)
            
            class_input = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/input[2]")))
            class_input.clear()
            class_input.send_keys(data['class_name'])
            
            add_btn = driver.find_element(By.XPATH, "/html/body/div[2]/button[2]")
            add_btn.click()
            
            time.sleep(2)
            
            # Handle alert
            alert_msg = ""
            try:
                alert = driver.switch_to.alert
                alert_msg = alert.text
                alert.accept()
                yield json.dumps({"type": "log", "message": f"   [Alert]: {alert_msg}", "level": "info"}) + "\n"
            except:
                pass
            
            list_items_after = driver.find_elements(By.XPATH, "/html/body/div[2]/div")
            count_after = len(list_items_after)
            
            is_success = count_after > count_before
            status = "Pass" if is_success == data['expect_success'] else "Fail"
            
            results.append({"STT": i+1, "Testcase": data['name'], "Pass/Fail": status})
            
            color_level = "success" if status == "Pass" else "error"
            yield json.dumps({"type": "log", "message": f"   => Kết quả: {status}", "level": color_level}) + "\n"
            
            progress_val = 30 + int(((i + 1) / total) * 60)
            yield json.dumps({"type": "progress", "value": progress_val, "status": f"Đang chạy {i+1}/{total}..."}) + "\n"

        # Export Excel
        yield json.dumps({"type": "log", "message": "Đang xuất báo cáo Excel...", "level": "info"}) + "\n"
        wb = Workbook()
        ws = wb.active
        ws.title = "ThemLop Test Report"
        ws.append(["STT", "Testcase", "Pass/Fail"])
        for r in results:
            ws.append([r['STT'], r['Testcase'], r['Pass/Fail']])
        
        report_name = "report_gui_themLop.xlsx"
        wb.save(report_name)
        
        yield json.dumps({"type": "progress", "value": 100, "status": "Hoàn tất!"}) + "\n"
        yield json.dumps({"type": "done", "report": report_name}) + "\n"

    except Exception as e:
        yield json.dumps({"type": "error", "message": str(e)}) + "\n"
    finally:
        driver.quit()

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/run-test')
def run_test():
    email = request.args.get('email')
    password = request.args.get('password')
    class_name = request.args.get('class_name')
    
    def generate():
        for msg in run_selenium_test(email, password, class_name):
            yield f"data: {msg}\n\n"
            
    return Response(stream_with_context(generate()), mimetype='text/event-stream')

if __name__ == '__main__':
    # Tự động mở trình duyệt đến trang web UI
    import webbrowser
    def open_browser():
        time.sleep(1.5)
        webbrowser.open("http://127.0.0.1:5000")
        
    threading.Thread(target=open_browser).start()
    app.run(host='0.0.0.0', port=5000, debug=False)
