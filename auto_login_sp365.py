import os
import time
import requests
from dotenv import load_dotenv
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver import ActionChains
import unicodedata
from datetime import datetime, time as dt_time
import time  # thư viện time chuẩn của Python
import unicodedata
from datetime import datetime, timezone, timedelta
import time as time_module   # để dùng time_module.sleep(...)
import unicodedata
from datetime import datetime, timezone, timedelta
from decimal import Decimal, ROUND_HALF_UP
load_dotenv()
SP365_URL = "https://thf.sp365.vn/"
USERNAME = os.getenv("SP365_USER") or "cbnv@thanhhoaford.com.vn"
PASSWORD = os.getenv("SP365_PASS") or "Thf@2301"
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbx0eyF0A32QmvxU6q6EcWI7MVVLmti90_AZmDifTgP-Yh57ajck-JXhPXY1gxq5THuLYQ/exec"
def normalize_key(k):
    """Loại bỏ dấu, trim, lower, remove ':' và mọi khoảng trắng"""
    if k is None:
        return ""
    s = str(k)
    s = unicodedata.normalize("NFKD", s).encode("ASCII", "ignore").decode("utf-8")
    s = s.strip().lower().rstrip(":")
    s = "".join(s.split())   # xóa mọi khoảng trắng
    return s

def get_value(row: dict, expected_key: str, default=""):
    """Tìm key trong row mà normalize_key(key) == normalize_key(expected_key)"""
    target = normalize_key(expected_key)
    for k, v in row.items():
        if normalize_key(k) == target:
            return v
    return default

from datetime import datetime, timedelta

from datetime import datetime, timedelta

def convert_time(value):
    """Chuẩn hóa giờ từ Google Sheet về HH:MM:SS (giờ Việt Nam), mặc định cộng thêm 6 phút 30 giây."""
    if not value:
        return ""

    try:
        delta = timedelta(minutes=6, seconds=30)  # ✅ giá trị cộng thêm

        # 1️⃣ Excel serial time
        if isinstance(value, (int, float)):
            seconds = float(value) * 86400
            seconds = int(seconds) % 86400
            seconds += int(delta.total_seconds())
            seconds = seconds % 86400
            h, m = divmod(seconds, 3600)
            m, s = divmod(m, 60)
            return f"{int(h):02}:{int(m):02}:{int(s):02}"

        # 2️⃣ Chuỗi ISO datetime UTC
        if isinstance(value, str) and "T" in value and "Z" in value:
            dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
            dt_vn = dt + timedelta(hours=7) + delta  # +7h + 6m30s
            return dt_vn.strftime("%H:%M:%S")

        # 3️⃣ Chuỗi HH:MM:SS hoặc HH:MM
        if isinstance(value, str):
            value = value.strip()
            for fmt in ("%H:%M:%S", "%H:%M"):
                try:
                    t = datetime.strptime(value, fmt)
                    t_full = datetime.combine(datetime.today(), t.time()) + delta
                    return t_full.time().strftime("%H:%M:%S")
                except ValueError:
                    continue

        return str(value)

    except Exception as e:
        print(f"⚠️ convert_time error: {e} | value={value} - auto_login_sp365.py:85")
        return str(value)
# ------- parse ISO datetime (nếu cột Ngày chứa ISO UTC) ----------
def parse_iso_datetime(iso_str, tz_offset_hours=7):
    """Trả về (date_ddmmyyyy, time_HHMMSS) hoặc ('','') nếu không parse được"""
    if not iso_str:
        return "", ""
    s = str(iso_str).strip()
    if s.endswith("Z"):
        s2 = s.replace("Z", "+00:00")
    else:
        s2 = s
    try:
        dt = datetime.fromisoformat(s2)
    except Exception:
        # fallback: tách bằng 'T'
        try:
            date_part, time_part = s.split("T", 1)
            time_part = time_part.split(".")[0].replace("Z", "")
            dt = datetime.fromisoformat(f"{date_part}T{time_part}")
        except Exception:
            return "", ""
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    target_tz = timezone(timedelta(hours=tz_offset_hours))
    dt_local = dt.astimezone(target_tz)
    return dt_local.strftime("%d/%m/%Y"), dt_local.strftime("%H:%M:%S")

# Hàm xử lý cột Ngày (ISO string -> dd/MM/yyyy)
def convert_date(cell_value, tz_offset_hours=7):
    if not cell_value:
        return ""
    s = str(cell_value).strip()
    if s.endswith("Z"):
        s = s.replace("Z", "+00:00")
    try:
        dt = datetime.fromisoformat(s)
    except:
        return s  # nếu không parse được thì trả nguyên
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    dt_local = dt.astimezone(timezone(timedelta(hours=tz_offset_hours)))
    return dt_local.strftime("%d/%m/%Y")

# ----- Lấy dữ liệu từ Sheet -----
def get_sheet_data():
    try:
        response = requests.get(WEB_APP_URL)
        if response.status_code == 200:
            data = response.json()
            if data and isinstance(data, list) and isinstance(data[0], dict):
                for idx, row in enumerate(data, start=2):
                    row['row_index'] = idx
                return data
            else:
                print("Cảnh báo: Web App trả về không phải list of dict - auto_login_sp365.py:140")
        else:
            print(f"Lỗi Web App GET: {response.status_code} - auto_login_sp365.py:142")
    except Exception as e:
        print("Lỗi gọi Web App GET: - auto_login_sp365.py:144", e)
    return []

def get_pending_rows():
    data = get_sheet_data()
    pending = []
    for row in data:
        value = row.get("Trạng Thái", "")
        if isinstance(row, dict) and not str(value).strip():
            pending.append(row)
    return pending

# ----- Cập nhật trạng thái vào Sheet -----
def update_note(row_index, note="Bước xử lý"):
    payload = {"row": row_index, "Trạng Thái": note}
    try:
        response = requests.post(WEB_APP_URL, json=payload)
        if response.status_code == 200:
            result = response.json()
            if result.get("success"):
                print(f"✅ Đã update Note row {row_index} - auto_login_sp365.py:164")
                return True
            else:
                print(f"❌ Không update được row {row_index} - auto_login_sp365.py:167")
        else:
            print(f"Lỗi POST: {response.status_code} - auto_login_sp365.py:169")
    except Exception as e:
        print("Lỗi khi POST: - auto_login_sp365.py:171", e)
    return False
# ----- Cập nhật trạng thái + ID vào Sheet -----
def update_id(row_index, id_value):
    payload = {"row": row_index, "ID": id_value}
    try:
        response = requests.post(WEB_APP_URL, json=payload)
        if response.status_code == 200:
            result = response.json()
            if result.get("success"):
                print(f"✅ Đã update ID row {row_index} = {id_value} - auto_login_sp365.py:181")
                return True
        print(f"❌ Không update được ID row {row_index} - auto_login_sp365.py:183")
    except Exception as e:
        print("Lỗi khi POST: - auto_login_sp365.py:185", e)
    return False
def update_row(row_index, id_value=None, status=None):
    payload = {"row": row_index}
    if id_value is not None:
        payload["ID"] = id_value
    if status is not None:
        payload["Trạng Thái"] = status

    try:
        response = requests.post(WEB_APP_URL, json=payload)
        if response.status_code == 200:
            result = response.json()
            if result.get("success"):
                print(f"✅ Đã update row {row_index} | ID={id_value} | Trạng Thái={status} - auto_login_sp365.py:199")
                return True
            else:
                print(f"❌ Không update được row {row_index} - auto_login_sp365.py:202")
        else:
            print(f"Lỗi POST: {response.status_code} - auto_login_sp365.py:204")
    except Exception as e:
        print("Lỗi khi POST: - auto_login_sp365.py:206", e)
    return False

# ----- Chrome driver config -----
chrome_opts = Options()
chrome_opts.add_argument("--start-maximized")
chrome_opts.add_argument("--ignore-ssl-errors")
chrome_opts.add_argument("--ignore-certificate-errors")
# Tắt log GCM deprecated

driver = webdriver.Chrome(options=chrome_opts)
wait = WebDriverWait(driver, 20)

try:
    # ================== LOGIN ==================
    driver.get(SP365_URL)

    first_button = wait.until(EC.element_to_be_clickable(
        (By.XPATH, '//*[@id="sp365"]/div/div/div/div/button')))
    first_button.click()
    print("Đã click nút mở đầu - auto_login_sp365.py:226")

    time.sleep(3)
    tabs = driver.window_handles
    if len(tabs) > 1:
        driver.switch_to.window(tabs[-1])
        print("Đã chuyển sang tab login: - auto_login_sp365.py:232", driver.current_url)

    wait.until(EC.url_contains("login.microsoftonline.com"))
    username_el = wait.until(EC.visibility_of_element_located((By.ID, "i0116")))
    username_el.clear()
    username_el.send_keys(USERNAME)
    driver.find_element(By.ID, "idSIButton9").click()
    print("Đã nhập username - auto_login_sp365.py:239")

    password_el = wait.until(EC.visibility_of_element_located((By.ID, "i0118")))
    password_el.clear()
    password_el.send_keys(PASSWORD)
    driver.find_element(By.ID, "idSIButton9").click()
    print("Đã nhập password - auto_login_sp365.py:245")
    time.sleep(5)

    try:
        stay_btn = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.ID, "idSIButton9"))
        )
        driver.execute_script("arguments[0].click();", stay_btn)
        print("Đã chọn 'Yes' ở Stay signed in - auto_login_sp365.py:253")
    except:
        print("Không thấy Stay signed in, bỏ qua - auto_login_sp365.py:255")

    time.sleep(3)
    driver.switch_to.window(driver.window_handles[-1])
    print("Đang ở tab SP365 sau login: - auto_login_sp365.py:259", driver.current_url)

    target_url = "https://thf.sp365.vn/v2/mass/workflow/18/list"
    driver.get(target_url)
    time.sleep(2)

    # ================== XỬ LÝ ROW PENDING ==================
    pending_rows = get_pending_rows()
    print(f"🔹 Số row cần xử lý: {len(pending_rows)} - auto_login_sp365.py:267")



    for row in pending_rows:
        row_index = row['row_index']
        print(f"Row {row_index}: Giờ Bắt Đầu = {row.get('Giờ Bắt Đầu')}, Giờ Kết Thúc = {row.get('Giờ Kết Thúc')} - auto_login_sp365.py:273")

        # try:
        #     button = WebDriverWait(driver, 10).until(
        #         EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Thêm mới')]"))
        #     )
        #     driver.execute_script("arguments[0].click();", button)
        #     print(f"✅ Đã click nút 'Thêm mới' row {row_index}")
        #     time.sleep(3)

        #     ten_yeu_cau = wait.until(EC.visibility_of_element_located(
        #         (By.XPATH, "//label[contains(., 'Tên yêu cầu')]/following::input[1]")))
        #     driver.execute_script("arguments[0].scrollIntoView(true);", ten_yeu_cau)
        #     ten_yeu_cau.clear()
        #     for ch in "Đơn Xin Nghỉ Phép":
        #         ten_yeu_cau.send_keys(ch)
        #         time.sleep(0.05)
        #     print(f"✅ Đã gõ Tên yêu cầu row {row_index}")
    

        try:
            button = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Thêm mới')]"))
            )
            driver.execute_script("arguments[0].click();", button)
            print(f"✅ Đã click nút 'Thêm mới' row {row_index} - auto_login_sp365.py:298")
            time.sleep(3)
    
            ten_yeu_cau = wait.until(EC.visibility_of_element_located(
                (By.XPATH, "//label[contains(., 'Tên yêu cầu')]/following::input[1]")))
            driver.execute_script("arguments[0].scrollIntoView(true);", ten_yeu_cau)
            ten_yeu_cau.clear()

        # Lấy giá trị từ row (mặc định rỗng nếu không có)
            value_to_type = " ".join(filter(None, [row.get("Loại Đơn Phép", ""),"-", row.get("Tên Nhân Viên", "")]))

            for ch in value_to_type:
                ten_yeu_cau.send_keys(ch)
                time.sleep(0.05)

       


            raw_ngay_bd = get_value(row, "Ngày Bắt Đầu", "")
            raw_gio_bd  = get_value(row, "Giờ Bắt Đầu", "")
            raw_ngay_kt = get_value(row, "Ngày Kết Thúc", "")
            raw_gio_kt  = get_value(row, "Giờ Kết Thúc", "")

# Parse ngày & giờ
            date_bd_from_iso, time_bd_from_iso = parse_iso_datetime(raw_ngay_bd, tz_offset_hours=7)
            date_kt_from_iso, time_kt_from_iso = parse_iso_datetime(raw_ngay_kt, tz_offset_hours=7)

            time_bd_from_col = convert_time(raw_gio_bd)
            time_kt_from_col = convert_time(raw_gio_kt)

# Ưu tiên giờ trong cột riêng, nếu trống thì lấy từ ISO
            final_time_bd = time_bd_from_col or time_bd_from_iso or ""
            final_time_kt = time_kt_from_col or time_kt_from_iso or ""

# Ngày ưu tiên parse từ ISO, nếu không thì giữ nguyên convert_date
            final_date_bd = date_bd_from_iso or convert_date(raw_ngay_bd)
            final_date_kt = date_kt_from_iso or convert_date(raw_ngay_kt)

# Gán vào dict điền form
            fields_to_fill = {
                "Phòng Ban": row.get("Phòng Ban", ""),
                "Tên nhân viên": row.get("Tên Nhân Viên", ""),
                "Xác nhận từ ngày": final_date_bd,
                "Giờ bắt đầu": final_time_bd,
                "Đến ngày": final_date_kt,
                "Giờ kết thúc": final_time_kt,
                "Loại nghỉ phép": row.get("Loại Xác nhận\n", ""),
                "Lý do": row.get("Lý Do", ""),
                "Mã chấm công":row.get("Mã chấm công","")
                }
            print("📌 Giá trị lấy từ Google Sheet: - auto_login_sp365.py:348")
            print("Ngày bắt đầu : - auto_login_sp365.py:349", fields_to_fill["Xác nhận từ ngày"])
            print("Giờ bắt đầu  : - auto_login_sp365.py:350", fields_to_fill["Giờ bắt đầu"])
            print("Ngày kết thúc: - auto_login_sp365.py:351", fields_to_fill["Đến ngày"])
            print("Giờ kết thúc : - auto_login_sp365.py:352", fields_to_fill["Giờ kết thúc"])

            for label_text, value in fields_to_fill.items():
                if not value:
                    continue

                try:
                    print()
        # Tìm label có span = label_text
                    label_el = wait.until(
                        EC.presence_of_element_located(
                            (By.XPATH, f"//label[span[normalize-space(text())='{label_text}']]")
                        )
                    )

        # Lấy id từ label (nằm trong thuộc tính for)
                    input_id = label_el.get_attribute("for")

        # Tìm input theo id
                    input_el = driver.find_element(By.ID, input_id)
                    input_el.clear()
                    input_el.send_keys(value)

                    print(f"✅ Điền thành công: {label_text} = {value} - auto_login_sp365.py:375")

                except Exception as e:
                 print(f"⚠️ Không tìm thấy field: {label_text}  {e} - auto_login_sp365.py:378")



              

                chuyen_den_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Chuyển đến')]"))
            )
            driver.execute_script("arguments[0].click();", chuyen_den_btn)
            time.sleep(1)


            # ----- CHỌN NGƯỜI DUYỆT -----
              # Chọn người duyệt
            mapping_name = {
            "kinh doanh": "Đỗ Đình Giáp",
            "dịch vụ": "Mai Văn Thịnh",
            "kế toán": "Phan Thị Khuyên",
            "hcns": "Trịnh Thị Huệ",
            "it-mkt": "Trịnh Đình Nguyên",
            "CSKH":"Mai Thị Quyên"
            }

            phong_ban = row.get("Phòng Ban", "").strip().lower()
            target_name = mapping_name.get(phong_ban)

            if target_name:
                try:
                    WebDriverWait(driver, 10).until(
                        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "div.fui-TagPickerOption"))
                    )
                    options = driver.find_elements(By.CSS_SELECTOR, "div.fui-TagPickerOption")
                    for opt in options:
                        if target_name.lower() in opt.get_attribute("title").strip().lower():
                            driver.execute_script("arguments[0].scrollIntoView(true);", opt)
                            driver.execute_script("arguments[0].click();", opt)
                            print(f"✅ Đã chọn người duyệt: {target_name} - auto_login_sp365.py:415")
                            break
                except Exception as e:
                    print("❌ Lỗi khi chọn người duyệt: - auto_login_sp365.py:418", e)
            else:
             print(f"⚠️ Không có mapping cho phòng ban: {phong_ban} - auto_login_sp365.py:420")
            time.sleep(3)
            # accordion_btn = WebDriverWait(driver, 10).until(
            #     EC.element_to_be_clickable((
            #         By.CSS_SELECTOR, 
            #                 "body > div:nth-child(5) > div.fui-DialogSurface..."
            #     ))
            # )
    # confirm nằm ở đây ❌
            confirm_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Xác nhận')]"))
            )
            confirm_btn.click()
            print(f"✅ Đã click nút Xác nhận cho row {row_index} - auto_login_sp365.py:433")
                # confirm nằm ở đây ❌
            confirm_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Xác nhận')]"))
            )
            confirm_btn.click()
            print(f"✅ Đã click nút Xác nhận cho row {row_index} - auto_login_sp365.py:439")


            WebDriverWait(driver, 15).until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.fui-DialogSurface"))
            )
            
            element = driver.find_element(By.CSS_SELECTOR, "#app-workflow > div > div.___11ev4z7.fpzvzei.f22iagw.f1vx9l62.fz7g6wx.f1oy3dpc > div.___rwt6tl0.f22iagw.f1063pyq.fz7g6wx.f1p9o1ba > div.___11mglnq.f22iagw.f1vx9l62.fz7g6wx.f5zp4f > div.___196fkzs.f22iagw.fz7g6wx.f1oy3dpc.f1vx9l62.f12lm4oi > div > div:nth-child(2) > div > div.fui-Table.table.___4cqkv60.fgkb47j.fhovq9v.ftgm304.famjcw1.f1001jzr.f12sh2x5.f1r98azr.f1acs6jw.fuzzvh5.f19aehnd.f180phum.f1w00nmf.f14oqhab.f1dx818q.f1wsmvp2.fxv2tmp.f1spsqmh > div.fui-TableBody.___oeyxrt0.ftgm304 > div:nth-child(1) > div:nth-child(2) > div > div")
            id_value = element.text.strip()
            # update_id(row_index,id_value)
            # update_note(row_index, "Bước Xử Lí")
            update_row(row_index, id_value=id_value, status="Bước xử lý")

            # element = driver.find_element(By.CSS_SELECTOR, "#app-workflow > div > div.___11ev4z7.fpzvzei.f22iagw.f1vx9l62.fz7g6wx.f1oy3dpc > div.___rwt6tl0.f22iagw.f1063pyq.fz7g6wx.f1p9o1ba > div.___11mglnq.f22iagw.f1vx9l62.fz7g6wx.f5zp4f > div.___196fkzs.f22iagw.fz7g6wx.f1oy3dpc.f1vx9l62.f12lm4oi > div > div:nth-child(2) > div > div.fui-Table.table.___4cqkv60.fgkb47j.fhovq9v.ftgm304.famjcw1.f1001jzr.f12sh2x5.f1r98azr.f1acs6jw.fuzzvh5.f19aehnd.f180phum.f1w00nmf.f14oqhab.f1dx818q.f1wsmvp2.fxv2tmp.f1spsqmh > div.fui-TableBody.___oeyxrt0.ftgm304 > div:nth-child(1) > div:nth-child(2) > div > div")
            # id_value = element.text.strip()
            print("🔹 ID lấy được: - auto_login_sp365.py:454", id_value)
            #   update_id(row_index, id_value)
      
        except Exception as e:
            print(f"❌ Lỗi row {row_index}: - auto_login_sp365.py:458", e)
      

finally:
    driver.quit()
