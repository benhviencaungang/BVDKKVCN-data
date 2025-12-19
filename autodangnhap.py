import base64
import time
import threading
import tkinter as tk
from tkinter import ttk, scrolledtext, filedialog, messagebox
import queue
import os
import subprocess
import sys
import pyperclip
from datetime import datetime

# --- Selenium ---
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException, NoSuchElementException
from selenium.webdriver.chrome.options import Options

# --- Google & Gemini ---
import google.generativeai as genai
import gspread
from google.oauth2.service_account import Credentials as ServiceAccountCredentials
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials as UserCredentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# --- PyAutoGUI & Pillow ---
import pyautogui
try:
    from PIL import Image
    import requests
    import io
    import json
except ImportError:
    messagebox.showerror("Lỗi Thiếu Thư Viện", "Vui lòng cài đặt các thư viện cần thiết bằng lệnh:\npip install pillow requests pyperclip")
    sys.exit()


# ==============================================================================
# CẤU HÌNH TOÀN CỤC
# ==============================================================================

# --- Google Sheets ---
SPREADSHEET_ID = "1jy24IM_xlSeNGNS__bygwPjV0hS7E2wS0jDGgvycgss"
SHEET_Gid_Web = 2026790209 # GID cho sheet của tác vụ Web
SHEET_NAME_Desktop = "'Lỗi XML người dùng'!A:G" # Tên sheet cho tác vụ Desktop
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# --- Đường dẫn Script ---
try:
    script_dir = os.path.dirname(os.path.abspath(__file__))
except NameError:
    script_dir = os.getcwd()

# --- Tên hình ảnh cho PyAutoGUI ---
hinh_ten_truy_cap = os.path.join(script_dir, 'ten_truy_cap.png')
hinh_mat_khau = os.path.join(script_dir, 'mat_khau.png')
hinh_nut_dong_y = os.path.join(script_dir, 'dong_y_button.png')
hinh_tiep_nhan = os.path.join(script_dir, 'tiepnhan.png')
hinh_tim_thong_tin_chung = os.path.join(script_dir, 'timthongtinchung.png')
hinh_nguon_du_lieu = os.path.join(script_dir, 'nguondulieu.png')
hinh_dieu_kien_1 = os.path.join(script_dir, 'dieukien1.png')
hinh_gia_tri = os.path.join(script_dir, 'giatri.png')
hinh_tim_kiem = os.path.join(script_dir, 'timkiem.png')
hinh_khoa = os.path.join(script_dir, 'khoa.png')
hinh_ma_y_te = os.path.join(script_dir, 'ma_y_te.png')
hinh_nguon_du_lieu_1 = os.path.join(script_dir, 'nguondulieu1.png')
hinh_dieu_kien_2 = os.path.join(script_dir, 'dieukien2.png')

# --- Exception tùy chỉnh ---
class InterruptedException(Exception):
    pass

# ==============================================================================
# HÀM HỖ TRỢ CHUNG
# ==============================================================================
def get_gemini_response_for_image(image_bytes, prompt_text):
    """
    Gửi ảnh (dưới dạng bytes) và câu lệnh đến Gemini API và trả về kết quả.
    Sử dụng SDK google.generativeai để tăng tính ổn định.
    """
    try:
        image_parts = [{"mime_type": "image/png", "data": image_bytes}]
        prompt_parts = [image_parts[0], prompt_text]
        model = genai.GenerativeModel('gemini-1.5-flash-latest')
        response = model.generate_content(prompt_parts)
        if response and response.text:
            return response.text.strip() # Trả về text đã được strip
        return None
    except Exception as e:
        # Xử lý lỗi quota một cách cụ thể
        if "429" in str(e) and "quota" in str(e).lower():
            print("❌ LỖI QUOTA: Đã vượt quá giới hạn sử dụng API miễn phí hàng ngày.")
            print("-> Vui lòng thử lại vào ngày mai hoặc nâng cấp gói API của bạn.")
            raise InterruptedException("Vượt quá giới hạn API.")
        else:
            print(f"❌ Lỗi khi gọi Gemini API: {e}")
            return None

# ==============================================================================
# TÁC VỤ 1: TỰ ĐỘNG HÓA WEB (SELENIUM)
# ==============================================================================
def run_web_automation(config, log_queue, stop_event):
    """
    Chứa logic tự động hóa web (lấy lỗi BHXH).
    """
    def log(message):
        log_queue.put(f"[WEB] {message}")

    def responsive_sleep(seconds, check_interval=1):
        for _ in range(int(seconds / check_interval)):
            if stop_event.is_set():
                raise InterruptedException("Tác vụ đã bị dừng bởi người dùng.")
            time.sleep(check_interval)

    def update_google_sheet_web(data_to_append):
        try:
            log("Đang kết nối đến Google Sheets...")
            scopes = ['https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive']
            creds = ServiceAccountCredentials.from_service_account_file(os.path.join(script_dir, 'credentials.json'), scopes=scopes)
            client = gspread.authorize(creds)
            spreadsheet = client.open_by_url(config['spreadsheet_url'])
            worksheet = None
            for ws in spreadsheet.worksheets():
                if ws.id == config['sheet_gid_web']: 
                    worksheet = ws
                    break
            if not worksheet:
                log(f"Lỗi: Không tìm thấy sheet với GID {config['sheet_gid_web']}."); return
            worksheet.append_row(data_to_append, value_input_option='USER_ENTERED')
            log("✅ Đã ghi dữ liệu thành công vào Google Sheets.")
        except FileNotFoundError:
            log("\n⚠️ LỖI: Không tìm thấy tệp 'credentials.json'.")
        except Exception as e:
            log(f"\n❌ LỖI GOOGLE SHEETS: {e}")

    driver = None
    try:
        genai.configure(api_key=config['gemini_api_key'])
        log("Đang khởi tạo trình duyệt Chrome...")
        chrome_options = Options()
        chrome_options.add_experimental_option('excludeSwitches', ['enable-automation', 'enable-logging'])
        chrome_options.add_argument('--disable-gpu'); chrome_options.add_argument('--log-level=3')
        if config['headless']:
            log("-> Chế độ chạy ẩn (Headless) đã được kích hoạt.")
            chrome_options.add_argument('--headless')
        driver = webdriver.Chrome(options=chrome_options)
        
        login_successful = False
        driver.get(config['web_url'])
        driver.maximize_window()

        for login_attempt in range(config['max_login_attempts']):
            if stop_event.is_set(): raise InterruptedException("Dừng trong lúc đăng nhập.")
            log(f"Lần thử đăng nhập #{login_attempt + 1}/{config['max_login_attempts']}")
            WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.ID, "macskcb"))).send_keys(config['web_ma_cskcb'])
            driver.find_element(By.ID, "username").send_keys(config['web_username'])
            driver.find_element(By.ID, "password").send_keys(config['web_password'])
            
            captcha_img_element = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "Captcha_IMG1")))
            image_base64_data = captcha_img_element.get_attribute("src").split(",")[1]
            
            log("Đang gửi ảnh CAPTCHA đến Gemini API...")
            solved_captcha = get_gemini_response_for_image(base64.b64decode(image_base64_data), "Chuyển hình ảnh CAPTCHA trên thành văn bản. Chỉ trả về các ký tự và đủ 4 ký tự, không giải thích gì thêm.")
            
            if solved_captcha:
                log(f"✅ Gemini đã giải CAPTCHA: {solved_captcha}")
                driver.find_element(By.ID, "Captcha_TB_I").send_keys(solved_captcha)
                driver.find_element(By.CLASS_NAME, "btn_dangNhap").click()
                try:
                    WebDriverWait(driver, 10).until(EC.url_to_be(config['dashboard_url']))
                    log("✅ ĐĂNG NHẬP THÀNH CÔNG!")
                    login_successful = True; break
                except TimeoutException:
                    log(f"❌ Đăng nhập thất bại. CAPTCHA hoặc thông tin không đúng.")
                    if login_attempt < config['max_login_attempts'] - 1:
                        driver.get(config['web_url']); responsive_sleep(3)
            else:
                log("❌ Gemini không giải được CAPTCHA. Thử lại...")
                if login_attempt < config['max_login_attempts'] - 1:
                    driver.get(config['web_url']); responsive_sleep(3)

        if not login_successful:
            raise Exception(f"Không thể đăng nhập sau {config['max_login_attempts']} lần thử.")
        
        responsive_sleep(5)
        driver.get("https://gdbhyt.baohiemxahoi.gov.vn/DanhSachKetQuaGuiHoSoQD130/Index")

        log("Đang chọn 'Từ ngày'..."); WebDriverWait(driver, 20).until(EC.element_to_be_clickable((By.ID, "dt_TuNgay_B-1Img"))).click()
        date_input = WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.ID, "dt_TuNgay_I")))
        date_input.send_keys(Keys.CONTROL + "a"); date_input.send_keys(config['start_date']); date_input.send_keys(Keys.ENTER)
        log(f"-> Đã chọn 'Từ ngày' là: {config['start_date']}")
        responsive_sleep(1)

        log("Đang chọn 'Đến ngày'..."); WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "dt_DenNgay_B-1Img"))).click()
        date_input = WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.ID, "dt_DenNgay_I")))
        date_input.send_keys(Keys.CONTROL + "a"); date_input.send_keys(config['end_date']); date_input.send_keys(Keys.ENTER)
        log(f"-> Đã chọn 'Đến ngày' là: {config['end_date']}")
        responsive_sleep(1)
        
        log("Đang nhấn nút 'Tìm kiếm'..."); WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "btnTimKiem"))).click()
        log(f"Đã nhấn tìm kiếm. Đang chờ {config['search_wait']} giây..."); responsive_sleep(config['search_wait'])
        
        log("Bước 1: Lọc theo Trạng thái 'Hồ sơ khám chữa bệnh'..."); WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "gvDSKetQuaGuiHoso_DXFREditorcol3"))).click()
        WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "gvDSKetQuaGuiHoso_DXFREditorcol3_DDD_L_LBI0T0"))).click()
        log(f"-> Đã lọc. Đang chờ {config['status_filter_wait']} giây..."); responsive_sleep(config['status_filter_wait'])

        log(f"Bước 2: Lọc theo Số lượng = {config['quantity_filter']}..."); 
        quantity_input = WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.ID, "gvDSKetQuaGuiHoso_DXFREditorcol5_I")))
        quantity_input.clear(); quantity_input.send_keys(config['quantity_filter']); quantity_input.send_keys(Keys.ENTER)
        log(f"-> Đã lọc. Đang chờ {config['quantity_filter_wait']} giây..."); responsive_sleep(config['quantity_filter_wait'])
        
        try:
            log("Bước 3: Chỉnh số lượng hiển thị lên 50 hồ sơ mỗi trang..."); 
            page_size_dropdown_arrow = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "gvDSKetQuaGuiHoso_DXPagerBottom_DDB")))
            page_size_dropdown_arrow.click()
            page_size_option = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "gvDSKetQuaGuiHoso_DXPagerBottom_PSP_DXI3_T"))) 
            page_size_option.click()
            log(f"-> Đã chọn. Đang chờ {config['set_page_size_wait']} giây..."); responsive_sleep(config['set_page_size_wait'])
        except TimeoutException:
            log(f"-> Không tìm thấy tùy chọn hiển thị 50 hồ sơ hoặc đã được chọn. Bỏ qua.")

        row_index = 0
        while True:
            if stop_event.is_set(): raise InterruptedException("Dừng trong lúc xử lý hồ sơ.")
            log(f"Bắt đầu xử lý hồ sơ ở dòng #{row_index + 1}")
            
            details_link_xpath = f"//td[@id='gvDSKetQuaGuiHoso_tccell{row_index}_5']/a"
            try:
                WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.XPATH, details_link_xpath))).click()
            except (TimeoutException, NoSuchElementException):
                log(f"Không tìm thấy hồ sơ ở dòng #{row_index + 1}. Kết thúc."); break
            
            WebDriverWait(driver, 20).until(EC.visibility_of_element_located((By.ID, "gvNhanChiTietLoiHS_DXMainTable")))
            
            # Lấy thông tin từ popup chi tiết
            ma_hs, xml_files_set, error_descs_list, thoi_gian_phat_sinh = "", set(), [], ""
            try:
                # Lấy thời gian phát sinh từ dòng đầu tiên trong popup
                date_cell_xpath = "//tr[@id='gvNhanChiTietLoiHS_DXDataRow0']/td[3]"
                date_cell = driver.find_element(By.XPATH, date_cell_xpath)
                thoi_gian_phat_sinh = date_cell.text.strip()
                log(f"-> Lấy được Thời gian phát sinh từ chi tiết lỗi: {thoi_gian_phat_sinh}")
            except NoSuchElementException:
                log("-> Không tìm thấy cột 'Thời gian phát sinh' trong chi tiết lỗi. Ô ngày sẽ để trống.")

            detail_rows_popup = driver.find_elements(By.XPATH, "//tr[starts-with(@id, 'gvNhanChiTietLoiHS_DXDataRow')]")
            for i, row in enumerate(detail_rows_popup):
                if i == 0: ma_hs = row.find_element(By.XPATH, "./td[2]").text.strip()
                try:
                    xml_file = row.find_element(By.XPATH, "./td[4]").text.strip()
                    if xml_file: xml_files_set.add(xml_file)
                except NoSuchElementException: pass
                try:
                    error_desc = row.find_element(By.XPATH, "./td[5]").text.strip()
                    if error_desc: error_descs_list.append(error_desc)
                except NoSuchElementException: pass
            
            row_for_sheet = [ma_hs, '', ", ".join(sorted(list(xml_files_set))), ", ".join(error_descs_list), '', thoi_gian_phat_sinh, "Kiểm Tra Chỉnh Sửa"]
            update_google_sheet_web(row_for_sheet)
            
            WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "PopupNhanChiTietLoiHS_HCB-1"))).click()
            WebDriverWait(driver, 10).until(EC.invisibility_of_element_located((By.ID, "PopupNhanChiTietLoiHS_HCB-1")))
            
            row_index += 1; responsive_sleep(2)

    except InterruptedException as e:
        log(f"!!! {e}")
        raise
    except Exception as e:
        log(f"❌ Lỗi không xác định: {e}")
        raise
    finally:
        if driver:
            log("Đang đóng trình duyệt...")
            driver.quit()

# ==============================================================================
# TÁC VỤ 2: TỰ ĐỘNG HÓA DESKTOP (PYAUTOGUI)
# ==============================================================================
def run_desktop_automation(config, log_queue, stop_event):
    """
    Chứa logic tự động hóa desktop (cập nhật eHospital).
    """
    def log(message):
        log_queue.put(f"[DESKTOP] {message}")

    def check_stop_event():
        if stop_event.is_set():
            raise InterruptedException("Tác vụ đã bị dừng bởi người dùng.")

    def get_sheets_service():
        creds = None
        token_path = os.path.join(script_dir, 'token.json')
        credentials_path = os.path.join(script_dir, 'credentials1.json')
        if not os.path.exists(credentials_path):
            raise FileNotFoundError(f"Không tìm thấy tệp '{os.path.basename(credentials_path)}'")
        if os.path.exists(token_path):
            creds = UserCredentials.from_authorized_user_file(token_path, SCOPES)
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(credentials_path, SCOPES)
                creds = flow.run_local_server(port=0)
            with open(token_path, 'w') as token:
                token.write(creds.to_json())
        return build("sheets", "v4", credentials=creds)

    def tim_va_click(image_path, confidence=0.8, timeout=10):
        log(f"Đang tìm hình ảnh: '{os.path.basename(image_path)}'...")
        start_time = time.time()
        while time.time() - start_time < timeout:
            check_stop_event()
            try:
                location = pyautogui.locateCenterOnScreen(image_path, confidence=confidence)
                if location:
                    pyautogui.click(location)
                    log(f"-> Đã click vào '{os.path.basename(image_path)}'.")
                    return True
            except pyautogui.ImageNotFoundException: pass
            time.sleep(0.5)
        raise Exception(f"Không tìm thấy hình ảnh '{os.path.basename(image_path)}'")

    def tim_va_click_vao_o_nhap(image_path, confidence=0.8, timeout=10, offset_x=150):
        log(f"Đang tìm nhãn '{os.path.basename(image_path)}'...")
        start_time = time.time()
        while time.time() - start_time < timeout:
            check_stop_event()
            try:
                location = pyautogui.locateOnScreen(image_path, confidence=confidence)
                if location:
                    pyautogui.click(location.left + offset_x, location.top + location.height / 2)
                    log(f"-> Đã click vào ô nhập liệu bên cạnh '{os.path.basename(image_path)}'.")
                    return True
            except pyautogui.ImageNotFoundException: pass
            time.sleep(0.5)
        raise Exception(f"Không tìm thấy nhãn '{os.path.basename(image_path)}'")
    
    def xoa_va_dan(text_to_paste, backspace_count=40):
        """
        Hàm hỗ trợ để xóa sạch ô nhập liệu và dán nội dung mới.
        Di chuyển con trỏ về cuối, sau đó nhấn backspace nhiều lần để đảm bảo xóa hết.
        """
        time.sleep(0.3)  # Chờ một chút để ô nhập liệu được focus
        pyautogui.press('end') # Di chuyển con trỏ về cuối dòng
        time.sleep(0.1)
        for _ in range(backspace_count):
            pyautogui.press('backspace')
        time.sleep(0.2)
        pyperclip.copy(text_to_paste)
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(0.5)

    def get_text_from_image_region(label_image_path, prompt, confidence=0.8, timeout=5, region_height=30, width_multiplier=3.0, x_offset=-10):
        log(f"Đang tìm nhãn '{os.path.basename(label_image_path)}' để đọc văn bản...")
        start_time = time.time()
        while time.time() - start_time < timeout:
            check_stop_event()
            try:
                location = pyautogui.locateOnScreen(label_image_path, confidence=confidence)
                if location:
                    screenshot_region = (int(location.left + x_offset), int(location.top + location.height), int(location.width * width_multiplier), int(region_height))
                    screenshot = pyautogui.screenshot(region=screenshot_region)
                    
                    buffered = io.BytesIO()
                    screenshot.save(buffered, format="PNG")
                    image_bytes = buffered.getvalue()
                    
                    log("-> Gửi ảnh đến Gemini API...")
                    extracted_text = get_gemini_response_for_image(image_bytes, prompt)
                    
                    if extracted_text:
                         log(f"-> Gemini đã trả lời: '{extracted_text}'")
                         return extracted_text
                    else:
                         log("-> Gemini không trả về kết quả.")
            except Exception as e:
                log(f"-> Lỗi trong lúc xử lý ảnh: {e}")
            time.sleep(0.5)
        return "Không tìm thấy hình ảnh"

    try:
        genai.configure(api_key=config['gemini_api_key'])
        start_date = datetime.strptime(config['start_date'], "%d/%m/%Y").date()
        end_date = datetime.strptime(config['end_date'], "%d/%m/%Y").date()

        log("Bắt đầu quy trình đăng nhập eHospital...")
        subprocess.Popen(config['exe_path'])
        log(f"✅ Đã khởi chạy. Chờ 10 giây...")
        time.sleep(10)

        tim_va_click_vao_o_nhap(hinh_ten_truy_cap, offset_x=100)
        xoa_va_dan(config['desktop_username'])

        tim_va_click_vao_o_nhap(hinh_mat_khau, offset_x=100)
        xoa_va_dan(config['desktop_password'])
        
        tim_va_click(hinh_nut_dong_y)
        log("🎉 Đăng nhập thành công! Chờ 8 giây...")
        time.sleep(8)

        log("Bắt đầu xử lý dữ liệu từ Google Sheets...")
        service = get_sheets_service()
        result = service.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=SHEET_NAME_Desktop).execute()
        all_values = result.get("values", [])
        if not all_values or len(all_values) <= 1:
            log("Không tìm thấy dữ liệu trong Google Sheet."); return

        rows_to_process_non_tn, rows_to_process_tn = [], []
        for i, row in enumerate(all_values[1:]):
            if len(row) > 6 and row[6]:
                try:
                    row_date_str = row[6].strip().split(' ')[0] # Lấy phần ngày
                    row_date = datetime.strptime(row_date_str, "%d/%m/%Y").date()
                    if start_date <= row_date <= end_date:
                        item = {'data': row, 'original_index': i + 2}
                        col_b = row[1] if len(row) > 1 else ""
                        if col_b and col_b.strip().startswith("TN") and not (row[2] if len(row) > 2 else ""):
                            rows_to_process_tn.append(item)
                        elif col_b and not (row[5] if len(row) > 5 else ""):
                            rows_to_process_non_tn.append(item)
                except (ValueError, IndexError): continue
        
        if not rows_to_process_non_tn and not rows_to_process_tn:
            log("✅ Không có dữ liệu nào cần xử lý trong khoảng thời gian đã chọn."); return

        log("Điều hướng đến màn hình tìm kiếm chung...")
        tim_va_click(hinh_tiep_nhan); time.sleep(3)
        tim_va_click(hinh_tim_thong_tin_chung); time.sleep(3)

        phase1_ran = False
        if rows_to_process_non_tn:
            phase1_ran = True
            log(f"Bắt đầu Giai đoạn 1: Xử lý {len(rows_to_process_non_tn)} Bệnh án")
            tim_va_click_vao_o_nhap(hinh_nguon_du_lieu, offset_x=120)
            xoa_va_dan("Danh sách bệnh án nội trú")
            
            tim_va_click_vao_o_nhap(hinh_dieu_kien_1, offset_x=120)
            xoa_va_dan("Số Bệnh Án")

            for item in rows_to_process_non_tn:
                check_stop_event()
                col_b_value = item['data'][1].strip()
                log(f"Dòng {item['original_index']}: Đang xử lý '{col_b_value}'")
                tim_va_click_vao_o_nhap(hinh_gia_tri, offset_x=120)
                xoa_va_dan(col_b_value)
                
                tim_va_click(hinh_tim_kiem); time.sleep(5) 
                
                ten_khoa_prompt = "Đọc dòng văn bản trong ảnh có chứa chữ 'KHOA'. Trả về kết quả với các từ được ngăn cách bởi dấu cách. Ví dụ: KHOA HỒI SỨC CẤP CỨU. Không thêm bất kỳ văn bản nào khác."
                ten_khoa = get_text_from_image_region(hinh_khoa, ten_khoa_prompt)
                
                update_range = f"'Lỗi XML người dùng'!F{item['original_index']}"
                service.spreadsheets().values().update(spreadsheetId=SPREADSHEET_ID, range=update_range, valueInputOption="USER_ENTERED", body={"values": [[ten_khoa]]}).execute()
                log(f"-> Đã cập nhật Khoa '{ten_khoa}'.")
                time.sleep(2) # Thêm độ trễ để ổn định

        if rows_to_process_tn:
            log(f"Bắt đầu Giai đoạn 2: Xử lý {len(rows_to_process_tn)} hồ sơ Tiếp nhận (TN)")
            nguon_du_lieu_img = hinh_nguon_du_lieu_1 if phase1_ran else hinh_nguon_du_lieu
            dieu_kien_img = hinh_dieu_kien_2 if phase1_ran else hinh_dieu_kien_1
            
            tim_va_click_vao_o_nhap(nguon_du_lieu_img, offset_x=120)
            xoa_va_dan("Danh Sách Tiếp Nhận")
            
            tim_va_click_vao_o_nhap(dieu_kien_img, offset_x=120)
            xoa_va_dan("Số tiếp nhận")

            for item in rows_to_process_tn:
                check_stop_event()
                col_b_value = item['data'][1].strip()
                log(f"Dòng {item['original_index']}: Đang xử lý '{col_b_value}'")
                tim_va_click_vao_o_nhap(hinh_gia_tri, offset_x=120)
                xoa_va_dan(col_b_value)
                
                tim_va_click(hinh_tim_kiem); time.sleep(5) 
                
                ma_y_te_prompt = "Chỉ trích xuất và trả về dãy số từ hình ảnh. Ví dụ: 25012328. Không thêm bất kỳ văn bản nào khác."
                ma_y_te_full = get_text_from_image_region(hinh_ma_y_te, ma_y_te_prompt, width_multiplier=4.0, x_offset=-5)
                ma_y_te = ''.join(filter(str.isdigit, ma_y_te_full)) # Lọc để chỉ giữ lại số
                
                update_range = f"'Lỗi XML người dùng'!C{item['original_index']}"
                service.spreadsheets().values().update(spreadsheetId=SPREADSHEET_ID, range=update_range, valueInputOption="USER_ENTERED", body={"values": [[ma_y_te]]}).execute()
                log(f"-> Đã cập nhật Mã y tế '{ma_y_te}'.")
                time.sleep(2) # Thêm độ trễ để ổn định

    except InterruptedException as e:
        log(f"!!! {e}")
        raise
    except Exception as e:
        log(f"❌ Lỗi không xác định: {e}")
        import traceback
        traceback.print_exc()
        raise

# ==============================================================================
# GIAO DIỆN NGƯỜI DÙNG (TKINTER)
# ==============================================================================
class CombinedApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Công cụ tự động hóa BHXH & eHospital v1.6")
        self.geometry("900x700")

        self.automation_thread = None
        self.stop_event = None
        self.log_queue = queue.Queue()
        self.rerun_timer_id = None
        self.last_run_was_full = False

        self.create_widgets()
        self.process_log_queue()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- KHUNG CẤU HÌNH CHUNG ---
        config_frame = ttk.LabelFrame(main_frame, text="Cấu hình", padding="10")
        config_frame.pack(fill=tk.X, pady=5)
        
        # Cấu hình grid để các cột co giãn
        config_frame.columnconfigure(1, weight=1)
        config_frame.columnconfigure(3, weight=1)

        # --- Hàng 0: API Key ---
        ttk.Label(config_frame, text="Gemini API Key:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.gemini_api_key_var = tk.StringVar()
        ttk.Entry(config_frame, textvariable=self.gemini_api_key_var, show="*").grid(row=0, column=1, columnspan=3, padx=5, pady=5, sticky="ew")

        # --- Hàng 1: Lọc ngày ---
        ttk.Label(config_frame, text="Từ ngày (dd/mm/yyyy):").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.start_date_var = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        ttk.Entry(config_frame, textvariable=self.start_date_var).grid(row=1, column=1, padx=5, pady=5, sticky="ew")
        ttk.Label(config_frame, text="Đến ngày (dd/mm/yyyy):").grid(row=1, column=2, padx=5, pady=5, sticky="w")
        self.end_date_var = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        ttk.Entry(config_frame, textvariable=self.end_date_var).grid(row=1, column=3, padx=5, pady=5, sticky="ew")

        # --- Dòng kẻ phân cách ---
        ttk.Separator(config_frame, orient='horizontal').grid(row=2, column=0, columnspan=4, sticky='ew', pady=10)

        # --- Cấu hình Tác vụ 1 (Web) ---
        ttk.Label(config_frame, text="Tác vụ 1: Lấy lỗi BHXH (Web)", font=("Segoe UI", 10, "bold")).grid(row=3, column=0, columnspan=4, sticky='w', padx=5, pady=(5,0))
        
        ttk.Label(config_frame, text="Mã CSKCB:").grid(row=4, column=0, sticky="w", pady=2, padx=5)
        self.web_ma_cskcb_var = tk.StringVar(value="84007")
        ttk.Entry(config_frame, textvariable=self.web_ma_cskcb_var).grid(row=4, column=1, sticky="ew", pady=2)
        
        ttk.Label(config_frame, text="Tên đăng nhập Web:").grid(row=5, column=0, sticky="w", pady=2, padx=5)
        self.web_username_var = tk.StringVar(value="084200009134")
        ttk.Entry(config_frame, textvariable=self.web_username_var).grid(row=5, column=1, sticky="ew", pady=2)
        
        ttk.Label(config_frame, text="Mật khẩu Web:").grid(row=6, column=0, sticky="w", pady=2, padx=5)
        self.web_password_var = tk.StringVar(value="Huy2000@")
        ttk.Entry(config_frame, textvariable=self.web_password_var, show="*").grid(row=6, column=1, sticky="ew", pady=2)

        self.headless_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(config_frame, text="Chạy ẩn trình duyệt (Headless)", variable=self.headless_var).grid(row=6, column=2, columnspan=2, sticky='w', padx=5)
        
        # Thời gian chờ Web
        timing_frame = ttk.Frame(config_frame)
        timing_frame.grid(row=7, column=0, columnspan=4, sticky='w', padx=5, pady=5)
        ttk.Label(timing_frame, text="Thời gian chờ (giây):").pack(side=tk.LEFT, anchor='w')
        self.timing_vars = {}
        timings = {"search_wait": "Tìm kiếm", "status_filter_wait": "Lọc trạng thái", "quantity_filter_wait": "Lọc số lượng", "set_page_size_wait": "Chọn trang"}
        for key, text in timings.items():
            ttk.Label(timing_frame, text=f"{text}:").pack(side=tk.LEFT, anchor='w', padx=(10, 0))
            self.timing_vars[key] = tk.StringVar(value="60")
            ttk.Entry(timing_frame, textvariable=self.timing_vars[key], width=5).pack(side=tk.LEFT, anchor='w', padx=(2, 5))

        # --- Dòng kẻ phân cách ---
        ttk.Separator(config_frame, orient='horizontal').grid(row=8, column=0, columnspan=4, sticky='ew', pady=10)

        # --- Cấu hình Tác vụ 2 (Desktop) ---
        ttk.Label(config_frame, text="Tác vụ 2: Cập nhật eHospital (Desktop)", font=("Segoe UI", 10, "bold")).grid(row=9, column=0, columnspan=4, sticky='w', padx=5, pady=(5,0))

        ttk.Label(config_frame, text="Đường dẫn eHospital:").grid(row=10, column=0, padx=5, pady=5, sticky="w")
        self.exe_path_var = tk.StringVar()
        entry_path = ttk.Entry(config_frame, textvariable=self.exe_path_var, state="readonly")
        entry_path.grid(row=10, column=1, columnspan=2, padx=5, pady=5, sticky="ew")
        ttk.Button(config_frame, text="Chọn File...", command=self.select_exe_path).grid(row=10, column=3, padx=5, pady=5)
        
        ttk.Label(config_frame, text="Tên truy cập Desktop:").grid(row=11, column=0, padx=5, pady=5, sticky="w")
        self.desktop_username_var = tk.StringVar(value="TQHUY")
        ttk.Entry(config_frame, textvariable=self.desktop_username_var).grid(row=11, column=1, padx=5, pady=5, sticky="ew")
        
        ttk.Label(config_frame, text="Mật khẩu Desktop:").grid(row=12, column=0, padx=5, pady=5, sticky="w")
        self.desktop_password_var = tk.StringVar(value="huy2000@")
        ttk.Entry(config_frame, textvariable=self.desktop_password_var, show="*").grid(row=12, column=1, padx=5, pady=5, sticky="ew")

        # --- KHUNG ĐIỀU KHIỂN & LOG ---
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=10)
        self.run_all_button = ttk.Button(control_frame, text="Chạy Cả 2 Tác Vụ", command=self.run_full_automation, width=20)
        self.run_all_button.pack(side=tk.LEFT, padx=5)
        
        self.run_desktop_button = ttk.Button(control_frame, text="Chỉ Chạy Tác Vụ 2", command=self.run_desktop_only, width=20)
        self.run_desktop_button.pack(side=tk.LEFT, padx=5)
        
        self.stop_button = ttk.Button(control_frame, text="Dừng", command=self.stop_automation, state="disabled", width=15)
        self.stop_button.pack(side=tk.LEFT, padx=5)

        # Tùy chọn tự động chạy lại
        rerun_frame = ttk.Frame(main_frame)
        rerun_frame.pack(fill=tk.X, pady=5)
        self.rerun_enabled_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(rerun_frame, text="Tự động chạy lại (toàn bộ quy trình) sau:", variable=self.rerun_enabled_var).pack(side=tk.LEFT, padx=(0, 5))
        self.rerun_interval_var = tk.StringVar(value="60")
        ttk.Entry(rerun_frame, textvariable=self.rerun_interval_var, width=10).pack(side=tk.LEFT)
        ttk.Label(rerun_frame, text="phút").pack(side=tk.LEFT, padx=5)
        self.rerun_status_var = tk.StringVar(value="")
        ttk.Label(rerun_frame, textvariable=self.rerun_status_var, foreground="blue").pack(side=tk.LEFT, padx=10)

        log_frame = ttk.LabelFrame(main_frame, text="Nhật ký làm việc", padding="10")
        log_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        self.log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD, height=15, bg="#f0f0f0")
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def select_exe_path(self):
        filepath = filedialog.askopenfilename(title="Chọn file eHospital.Launcher.exe", filetypes=(("Executable files", "*.exe"),))
        if filepath: self.exe_path_var.set(filepath)

    def _prepare_to_run(self):
        """Hàm helper để chuẩn bị môi trường trước khi chạy tác vụ."""
        if not self.gemini_api_key_var.get():
            messagebox.showerror("Lỗi", "Vui lòng nhập Gemini API Key.")
            return None

        if self.rerun_timer_id:
            self.after_cancel(self.rerun_timer_id)
            self.rerun_timer_id = None
        self.rerun_status_var.set("")
        
        self.run_all_button.config(state="disabled")
        self.run_desktop_button.config(state="disabled")
        self.stop_button.config(state="normal")
        self.log_text.delete('1.0', tk.END)
        
        config = {
            # Chung
            'gemini_api_key': self.gemini_api_key_var.get(),
            'start_date': self.start_date_var.get(), 'end_date': self.end_date_var.get(),
            'spreadsheet_url': f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit",
            # Web
            'web_ma_cskcb': self.web_ma_cskcb_var.get(), 'web_username': self.web_username_var.get(), 'web_password': self.web_password_var.get(),
            'headless': self.headless_var.get(),
            'search_wait': int(self.timing_vars['search_wait'].get()), 
            'status_filter_wait': int(self.timing_vars['status_filter_wait'].get()),
            'quantity_filter_wait': int(self.timing_vars['quantity_filter_wait'].get()),
            'set_page_size_wait': int(self.timing_vars['set_page_size_wait'].get()),
            'web_url': "https://gdbhyt.baohiemxahoi.gov.vn/", 'dashboard_url': "https://gdbhyt.baohiemxahoi.gov.vn/DashboardXml1",
            'max_login_attempts': 10, 'quantity_filter': '1', 'sheet_gid_web': SHEET_Gid_Web,
            # Desktop
            'exe_path': self.exe_path_var.get(), 'desktop_username': self.desktop_username_var.get(), 'desktop_password': self.desktop_password_var.get(),
        }
        return config

    def run_full_automation(self):
        self.last_run_was_full = True
        config = self._prepare_to_run()
        if not config: 
            self._on_automation_finished(reset_buttons=True)
            return
        
        self.log_queue.put("--- BẮT ĐẦU QUY TRÌNH ĐẦY ĐỦ ---\n")
        self.stop_event = threading.Event()
        self.automation_thread = threading.Thread(target=self.run_combined_process, args=(config, self.log_queue, self.stop_event), daemon=True)
        self.automation_thread.start()

    def run_desktop_only(self):
        self.last_run_was_full = False
        config = self._prepare_to_run()
        if not config: 
            self._on_automation_finished(reset_buttons=True)
            return
        
        if not config['exe_path']:
            messagebox.showerror("Lỗi", "Vui lòng chọn đường dẫn đến file eHospital.Launcher.exe.")
            self._on_automation_finished(reset_buttons=True)
            return
        if not self.check_desktop_images():
            messagebox.showerror("Lỗi", "Thiếu tệp hình ảnh cho Tác vụ 2. Vui lòng kiểm tra nhật ký.")
            self._on_automation_finished(reset_buttons=True)
            return
            
        self.log_queue.put("--- BẮT ĐẦU CHỈ TÁC VỤ 2 (DESKTOP) ---\n")
        self.stop_event = threading.Event()
        self.automation_thread = threading.Thread(target=self.run_desktop_process_only, args=(config, self.log_queue, self.stop_event), daemon=True)
        self.automation_thread.start()

    def run_combined_process(self, config, log_queue, stop_event):
        try:
            log_queue.put("\n" + "="*20 + " BẮT ĐẦU TÁC VỤ 1: LẤY LỖI BHXH (WEB) " + "="*20)
            run_web_automation(config, log_queue, stop_event)
            log_queue.put("\n" + "✅ HOÀN THÀNH TÁC VỤ 1: LẤY LỖI BHXH (WEB)")
            
            if stop_event.is_set(): raise InterruptedException("Dừng sau khi hoàn thành tác vụ 1.")

            log_queue.put("\n" + "="*20 + " BẮT ĐẦU TÁC VỤ 2: CẬP NHẬT EHOSPITAL (DESKTOP) " + "="*20)
            run_desktop_automation(config, log_queue, stop_event)
            log_queue.put("\n" + "✅ HOÀN THÀNH TÁC VỤ 2: CẬP NHẬT EHOSPITAL (DESKTOP)")

        except InterruptedException as e:
            log_queue.put(f"\n--- {e} ---")
        except Exception as e:
            log_queue.put(f"\n--- LỖI NGHIÊM TRỌNG: {e} ---")
        finally:
            log_queue.put("---THREAD DONE---")
            
    def run_desktop_process_only(self, config, log_queue, stop_event):
        try:
            log_queue.put("\n" + "="*20 + " BẮT ĐẦU TÁC VỤ 2: CẬP NHẬT EHOSPITAL (DESKTOP) " + "="*20)
            run_desktop_automation(config, log_queue, stop_event)
            log_queue.put("\n" + "✅ HOÀN THÀNH TÁC VỤ 2: CẬP NHẬT EHOSPITAL (DESKTOP)")
        except InterruptedException as e:
            log_queue.put(f"\n--- {e} ---")
        except Exception as e:
            log_queue.put(f"\n--- LỖI NGHIÊM TRỌNG: {e} ---")
        finally:
            log_queue.put("---THREAD DONE---")

    def stop_automation(self):
        if self.rerun_timer_id:
            self.after_cancel(self.rerun_timer_id)
            self.rerun_timer_id = None
            self.rerun_status_var.set("Đã hủy tự động chạy lại.")
        if self.stop_event: 
            self.log_queue.put("!!! Đang gửi yêu cầu dừng tác vụ...")
            self.stop_event.set()
        self.stop_button.config(state="disabled")

    def _on_automation_finished(self, reset_buttons=False):
        """Hàm helper để reset UI sau khi tác vụ hoàn thành hoặc bị dừng."""
        if reset_buttons:
            self.run_all_button.config(state="normal")
            self.run_desktop_button.config(state="normal")
            self.stop_button.config(state="disabled")
            return

        self.run_all_button.config(state="normal")
        self.run_desktop_button.config(state="normal")
        self.stop_button.config(state="disabled")
        
        if self.rerun_enabled_var.get() and self.last_run_was_full and (not self.stop_event or not self.stop_event.is_set()):
            self.start_rerun_countdown()
        else:
            self.log_text.insert(tk.END, "\n--- QUY TRÌNH ĐÃ HOÀN TẤT HOẶC BỊ DỪNG ---\n")

    def process_log_queue(self):
        try:
            while True:
                message = self.log_queue.get_nowait()
                if message == "---THREAD DONE---":
                    self._on_automation_finished()
                else:
                    self.log_text.insert(tk.END, message + "\n")
                self.log_text.see(tk.END)
        except queue.Empty:
            pass
        finally:
            self.after(100, self.process_log_queue)

    def start_rerun_countdown(self):
        try:
            interval_minutes = int(self.rerun_interval_var.get())
            if interval_minutes <= 0:
                self.rerun_status_var.set("Lỗi: Thời gian chờ phải > 0 phút."); return
            interval_seconds = interval_minutes * 60
            self.log_text.insert(tk.END, f"\n--- Tự động chạy lại được kích hoạt. Bắt đầu đếm ngược {interval_minutes} phút. ---\n")
            self.countdown(interval_seconds)
        except (ValueError, TypeError):
            self.rerun_status_var.set("Lỗi: Thời gian chạy lại không hợp lệ.")

    def countdown(self, remaining_seconds):
        if remaining_seconds > 0:
            mins, secs = divmod(remaining_seconds, 60)
            timer_str = f"Sẽ chạy lại sau: {mins:02d}:{secs:02d}"
            self.rerun_status_var.set(timer_str)
            self.rerun_timer_id = self.after(1000, self.countdown, remaining_seconds - 1)
        else:
            self.rerun_status_var.set("Đang bắt đầu lượt chạy mới...")
            self.run_full_automation()

    def check_desktop_images(self):
        self.log_queue.put("--- Kiểm tra các tệp hình ảnh cho Tác vụ 2 ---")
        hinh_anh_can_thiet = [hinh_ten_truy_cap, hinh_mat_khau, hinh_nut_dong_y, hinh_tiep_nhan, hinh_tim_thong_tin_chung, hinh_nguon_du_lieu, hinh_dieu_kien_1, hinh_gia_tri, hinh_tim_kiem, hinh_khoa, hinh_ma_y_te, hinh_nguon_du_lieu_1, hinh_dieu_kien_2]
        missing_files = [os.path.basename(p) for p in hinh_anh_can_thiet if not os.path.exists(p)]
        if missing_files:
            self.log_queue.put(f"❌ LỖI: Không tìm thấy các tệp: {', '.join(missing_files)}")
            return False
        self.log_queue.put("✅ Tất cả hình ảnh cần thiết đã tồn tại.")
        return True

    def on_closing(self):
        if self.automation_thread and self.automation_thread.is_alive():
            if messagebox.askokcancel("Thoát", "Quy trình đang chạy. Bạn có chắc muốn thoát?"):
                if self.stop_event: self.stop_event.set()
                self.destroy()
        else:
            self.destroy()

if __name__ == '__main__':
    app = CombinedApp()
    app.mainloop()
