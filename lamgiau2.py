# coding: utf-8
from asyncio import log
import time, traceback, threading, sys, os
from datetime import datetime

# ---- Selenium ----
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import \
    TimeoutException, NoSuchElementException, ElementClickInterceptedException, NoSuchWindowException

# ---- Tkinter GUI ----
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# ---- Excel Import ----
try:
    import openpyxl
    from openpyxl.styles import PatternFill
except ImportError:
    openpyxl = None

# ================== UI & LOGGING ==================
class UILogger:
    def __init__(self, text_widget):
        self.text_widget = text_widget

    def log(self, msg):
        try:
            print(msg)
        except UnicodeEncodeError:
            print(msg.encode(sys.stdout.encoding, errors='replace').decode(sys.stdout.encoding))
        if self.text_widget:
            self.text_widget.after(0, lambda: self._append(msg))

    def _append(self, msg):
        self.text_widget.configure(state="normal")
        self.text_widget.insert("end", str(msg) + "\n")
        self.text_widget.see("end")
        self.text_widget.configure(state="disabled")

# ================== HELPERS ==================
# ================== TRA CỨU & XỬ LÝ BẢN GHI ==================

def wait_tracuu_module_ready(driver, timeout=60):
    WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, "#donDangKyTraCuuModule"))
    )
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".jquery-loading-modal__bg"))
        )
    except:
        pass

def wait_tracuu_section_ready(driver, timeout=60):
    selector = "#donDangKyTraCuuModule > div.panel-body > div > div:nth-child(3)"
    WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, selector))
    )

def wait_and_count_tblTraCuu(driver, timeout=60):
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "#tblTraCuuTinhHinhDangKy"))
    )
    return driver.execute_script("""
        let rows = document.querySelectorAll("#tblTraCuuTinhHinhDangKy tbody tr");
        let count = 0;
        rows.forEach(r => { if (!r.querySelector('.dataTables_empty')) count++; });
        return count;
    """)

def search_and_process_plot(driver, wait, logger, ma_phat_hanh, ho_ten_moi, nam_sinh, so_cccd):
    # === Ô nhập Mã phát hành (Mã số phát hành) — SELECTOR CHUẨN ===
    input_msp = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR,
        "#dvTraCuuTinhHinhDangKyChiTiet > div:nth-child(1) > div.col-md-8.col-sm-12 > fieldset > div:nth-child(3) > div:nth-child(1) > div > input"
    )))
    
    input_msp.clear()
    input_msp.send_keys(str(ma_phat_hanh), Keys.ENTER)

    wait_tracuu_section_ready(driver)
    wait_query_done(driver)
    auto_close_all_jconfirm(driver)

    total_records = wait_and_count_tblTraCuu(driver)
    logger.log(f"🔎 Tìm thấy {total_records} bản ghi")

    if total_records == 0:
        return False, "Không có bản ghi"

    process_all_records_in_search_table(
        driver, wait, total_records, logger, ho_ten_moi, nam_sinh, so_cccd
    )

    return True, f"Có {total_records} bản ghi"
    input_msp.clear()
    input_msp.send_keys(str(ma_phat_hanh), Keys.ENTER)

    wait_tracuu_section_ready(driver)
    wait_query_done(driver)
    auto_close_all_jconfirm(driver)

    total_records = wait_and_count_tblTraCuu(driver)
    logger.log(f"🔎 Tìm thấy {total_records} bản ghi")

    if total_records == 0:
        return False, "Không có bản ghi"

    process_all_records_in_search_table(
        driver, wait, total_records, logger, ho_ten_moi, nam_sinh, so_cccd
    )

    return True, f"Có {total_records} bản ghi"


YELLOW_FILL = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")

def row_is_highlighted(row):
    for cell in row:
        if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color.rgb == "FFFFFF00":
            return True
    return False

def auto_close_all_jconfirm(driver):
    try:
        buttons = driver.find_elements(By.CSS_SELECTOR, "div.jconfirm.jconfirm-open .jconfirm-buttons button")
        for btn in reversed(buttons):
            if btn.is_displayed():
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(0.2)
    except Exception:
        pass

def wait_all_jconfirm_closed(driver, timeout=10):
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: not d.find_elements(By.CSS_SELECTOR, "div.jconfirm.jconfirm-open")
        )
    except:
        auto_close_all_jconfirm(driver)

def wait_query_done(driver, timeout=30):
    # Đợi jQuery tải xong
    try:
        WebDriverWait(driver, 3).until(lambda d: d.execute_script("return !!window.jQuery"))
        WebDriverWait(driver, timeout).until(lambda d: d.execute_script("return jQuery.active === 0"))
    except:
        pass

def wait_record_and_tree_ready(driver, timeout=20):
    """
    Chờ:
    1. Bản ghi đầu tiên trong bảng có class 'selected'
    2. #treeChuSuDung aria-busy='false'
    """
    end = time.time() + timeout

    while time.time() < end:
        ok_row = ok_tree = False

        try:
            first_row = driver.find_element(By.CSS_SELECTOR, "#tblTraCuuTinhHinhDangKy tbody tr")
            if "selected" in first_row.get_attribute("class"):
                ok_row = True
        except:
            pass

        try:
            tree = driver.find_element(By.ID, "treeChuSuDung")
            if tree.get_attribute("aria-busy") == "false":
                ok_tree = True
        except:
            pass

        if ok_row and ok_tree:
            return True

        time.sleep(0.15)

    raise TimeoutException("❌ Tree hoặc bản ghi chưa sẵn sàng")

def open_chu_su_dung_edit_modal(driver, wait, logger=None):
    """
    Nhấn nút 'Sửa chủ sử dụng'
    Trả về:
        ("canhan", form_canhan)
        ("conlai", modal_vochong)
    """

    try:
        btn_edit = wait.until(EC.element_to_be_clickable((By.ID, "btnSuaChuSuDung")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn_edit)
        btn_edit.click()

        time.sleep(0.3)

        # 1) Kiểm tra form Cá nhân
        try:
            form_canhan = WebDriverWait(driver, 2).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, "div[id^='frmThongTinCoBanCaNhan-']"))
            )
            if logger:
                logger.log("🟩 PHÂN LOẠI: Cá nhân (mở thẳng form).")
            return "canhan", form_canhan
        except:
            pass

        # 2) Kiểm tra modal vợ chồng / nhiều chủ
        try:
            modal = WebDriverWait(driver, 2).until(
                EC.visibility_of_element_located(
                    (By.CSS_SELECTOR, "div.modal.top-left-menu__child-modal-popup.in")
                )
            )
            if logger:
                logger.log("🟦 PHÂN LOẠI: Khác cá nhân (phải chọn người).")
            return "conlai", modal
        except:
            pass

        if logger:
            logger.log("❌ Không xác định được loại chủ sử dụng.")
        return None, None

    except Exception as e:
        if logger:
            logger.log(f"❌ Lỗi khi mở sửa chủ sử dụng: {e}")
        return None, None
# ================== CHỌN CHỦ SỞ HỮU ==================

def select_owner(driver, wait, logger, full_name):
    full_name = full_name.strip().upper()

    modal = wait.until(
        EC.visibility_of_element_located((
            By.CSS_SELECTOR, "div.modal.top-left-menu__child-modal-popup.in"
        ))
    )

    li_list = modal.find_elements(By.CSS_SELECTOR, "li[name='canhan']")
    if not li_list:
        logger.log("❌ Không có danh sách cá nhân.")
        return False

    target = None
    for li in li_list:
        if full_name in li.text.upper():
            target = li
            break

    if not target:
        logger.log("❌ Không tìm thấy tên trong modal.")
        return False

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", target)
    try:
        target.click()
    except:
        driver.execute_script("arguments[0].click();", target)

    logger.log(f"👉 Đã chọn chủ sử dụng: {full_name}")
    return True

# ================== EDIT THÔNG TIN CÁ NHÂN ==================

def edit_person_info(driver, wait, logger, nam_sinh, so_cccd):

    form_canhan = wait.until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, "div[id^='frmThongTinCoBanCaNhan-']"))
    )

    # Năm sinh
    try:
        ip = form_canhan.find_element(By.CSS_SELECTOR, "form > div:nth-child(1) > div:nth-child(4) > div > input")
        ip.clear()
        ip.send_keys(nam_sinh)
        logger.log(f"📝 Đã nhập năm sinh: {nam_sinh}")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập năm sinh: {e}")

    # CCCD trong form cá nhân
    try:
        ip = form_canhan.find_element(By.CSS_SELECTOR, "form > div:nth-child(2) > div:nth-child(2) > div > input")
        ip.clear()
        ip.send_keys(so_cccd)
        logger.log(f"🆔 Đã nhập CCCD cá nhân: {so_cccd}")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập CCCD: {e}")

    # CCCD trong giấy tờ
    try:
        form_gt = wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "div[id^='frmGiayToTuyThan-']")))
        ip2 = form_gt.find_element(
            By.CSS_SELECTOR,
            "form > div.form-wrapper > div.content > div:nth-child(2) > div.col-sm-2 > div > input"
        )
        ip2.clear()
        ip2.send_keys(so_cccd)
        logger.log(f"🆔 Đã nhập CCCD giấy tờ: {so_cccd}")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập CCCD giấy tờ: {e}")

    return True

# ================== LƯU CÁ NHÂN / LƯU VỢ CHỒNG ==================

def save_canhan(driver, wait, logger):
    try:
        btn = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "button[id^='btnSaveCaNhan-']")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        btn.click()
        logger.log("💾 Đã LƯU cá nhân.")
        return True
    except Exception as e:
        logger.log(f"❌ Không thể lưu cá nhân: {e}")
        return False

def save_vochong(driver, wait, logger):
    try:
        btn = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "button[id^='btnSaveVoChong-']")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        btn.click()
        logger.log("💾 Đã LƯU vợ chồng.")
        return True
    except Exception as e:
        logger.log(f"❌ Không thể lưu vợ chồng: {e}")
        return False
# ================== BỎ ĐƠN ==================

def perform_bo_don(driver, wait, logger):
    try:
        btn = wait.until(EC.element_to_be_clickable((By.ID, "btnBoDonDangKy")))
        btn.click()

        popup = wait.until(EC.visibility_of_element_located((
            By.CSS_SELECTOR, "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open"
        )))

        btn_ok = wait.until(EC.element_to_be_clickable((
            By.CSS_SELECTOR,
            "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open .jconfirm-buttons button.btn.btn-orange"
        )))
        btn_ok.click()

        wait.until(EC.invisibility_of_element(popup))
        logger.log("✅ ĐÃ BỎ ĐƠN.")
        return True
    except Exception as e:
        logger.log(f"❌ Lỗi bỏ đơn: {e}")
        return False


# ================== XỬ LÝ TỪNG BẢN GHI ==================
def process_all_records_in_search_table(driver, wait, total, logger, ho_ten_moi, nam_sinh, so_cccd):

    for idx in range(1, total + 1):
        logger.log(f"➡️ Xử lý bản ghi {idx}/{total}")

        try:
            row_css = f"#tblTraCuuTinhHinhDangKy tbody tr:nth-child({idx}) td.select-checkbox"
            cb = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, row_css)))
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", cb)
            cb.click()

            wait_query_done(driver)
            btn_chon = wait.until(EC.element_to_be_clickable((By.ID, "btnLuuChonTinhHinhDangKy")))
            btn_chon.click()

            wait.until(EC.invisibility_of_element_located((By.ID, "donDangKyTraCuuModule")))
            wait_record_and_tree_ready(driver)

            # -------------------------
            #     PHÂN LOẠI & EDIT
            # -------------------------

            mode, obj = open_chu_su_dung_edit_modal(driver, wait, logger)

            if mode == "canhan":
                edit_person_info(driver, wait, logger, nam_sinh, so_cccd)
                save_canhan(driver, wait, logger)
                wait_query_done(driver)

            elif mode == "conlai":
                select_owner(driver, wait, logger, ho_ten_moi)
                wait_query_done(driver)

                # 🔥 THÊM ĐOẠN NÀY – bắt buộc phải có
                edit_btn = wait.until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "a[name='editcanhan'].btn.btn-orange"))
                )
                driver.execute_script("arguments[0].click();", edit_btn)
                logger.log("✏️ Đã nhấn nút Cập nhật sau khi chọn người.")

                edit_person_info(driver, wait, logger, nam_sinh, so_cccd)
                save_canhan(driver, wait, logger)
                wait_query_done(driver)

                save_vochong(driver, wait, logger)
                wait_query_done(driver)

            else:
                logger.log("❌ Không xác định được chế độ sửa chủ sử dụng.")
                continue

            perform_bo_don(driver, wait, logger)

        except Exception as e:
            logger.log(f"❌ Lỗi khi xử lý bản ghi {idx}: {e}")
            logger.log(traceback.format_exc())

    return True
# ================== UI & MAIN ==================
def main_ui():
    global logger, btn_run # Make btn_run global to access it in runner
    root = tk.Tk()
    root.title("Tự động CẬP NHẬT THÔNG TIN - MPLIS")
    root.geometry("800x650")

    excel_file_path = tk.StringVar()

    main_frm = ttk.Frame(root, padding=12)
    main_frm.pack(fill="both", expand=True)
    main_frm.columnconfigure(1, weight=1)

    # --- Input Fields ---
    ttk.Label(main_frm, text="Username:").grid(row=0, column=0, sticky="e", padx=4, pady=4)
    ent_user = ttk.Entry(main_frm, width=40)
    ent_user.grid(row=0, column=1, sticky="ew", padx=4, pady=4)

    ttk.Label(main_frm, text="Password:").grid(row=1, column=0, sticky="e", padx=4, pady=4)
    ent_pass = ttk.Entry(main_frm, width=40, show="•")
    ent_pass.grid(row=1, column=1, sticky="ew", padx=4, pady=4)

    ttk.Label(main_frm, text="Tỉnh/Thành phố:").grid(row=2, column=0, sticky="e", padx=4, pady=4)
    province_cb = ttk.Combobox(main_frm, state="readonly", values=["Phú Yên", "Đắk Lắk", "Long An"])
    province_cb.grid(row=2, column=1, sticky="w", padx=4, pady=4)
    province_cb.set("Phú Yên")

    ttk.Label(main_frm, text="Mã xã:").grid(row=3, column=0, sticky="e", padx=4, pady=4)
    ent_ma_xa = ttk.Entry(main_frm, width=40)
    ent_ma_xa.grid(row=3, column=1, sticky="w", padx=4, pady=4)

    # --- Excel Config ---
    excel_frm = ttk.LabelFrame(main_frm, text="Cấu hình Excel", padding=10)
    excel_frm.grid(row=4, column=0, columnspan=2, sticky="ew", padx=4, pady=10)
    excel_frm.columnconfigure(1, weight=1)
    excel_frm.columnconfigure(3, weight=1)

    btn_browse = ttk.Button(excel_frm, text="Chọn file Excel")
    btn_browse.grid(row=0, column=0, padx=4, pady=4)
    lbl_file_path = ttk.Label(excel_frm, textvariable=excel_file_path, relief="sunken", padding=2)
    lbl_file_path.grid(row=0, column=1, columnspan=3, sticky="ew", padx=4, pady=4)

    # Column name entries
    ttk.Label(excel_frm, text="Cột Số phát hành:").grid(row=1, column=0, sticky="e", padx=4, pady=4)
    ent_sohathanh = ttk.Entry(excel_frm, width=25)
    ent_sohathanh.grid(row=1, column=1, sticky="w", padx=4, pady=4)
    ent_sohathanh.insert(0, "Số phát hành")
    
    ttk.Label(excel_frm, text="Cột Họ tên mới:").grid(row=1, column=2, sticky="e", padx=4, pady=4)
    ent_hoten = ttk.Entry(excel_frm, width=25)
    ent_hoten.grid(row=1, column=3, sticky="w", padx=4, pady=4)
    ent_hoten.insert(0, "Họ tên chủ mới")

    ttk.Label(excel_frm, text="Cột Số định danh:").grid(row=2, column=0, sticky="e", padx=4, pady=4)
    ent_sodinhdanh = ttk.Entry(excel_frm, width=25)
    ent_sodinhdanh.grid(row=2, column=1, sticky="w", padx=4, pady=4)
    ent_sodinhdanh.insert(0, "Số định danh")
    
    ttk.Label(excel_frm, text="Cột Ngày sinh:").grid(row=2, column=2, sticky="e", padx=4, pady=4)
    ent_ngaysinh = ttk.Entry(excel_frm, width=25)
    ent_ngaysinh.grid(row=2, column=3, sticky="w", padx=4, pady=4)
    ent_ngaysinh.insert(0, "Năm sinh")

    # --- Run Button & Log ---
    btn_run = ttk.Button(main_frm, text="Chạy tự động")
    btn_run.grid(row=5, column=1, sticky="w", padx=4, pady=8)

    log_frm = ttk.LabelFrame(main_frm, text="Nhật ký", padding=5)
    log_frm.grid(row=6, column=0, columnspan=2, sticky="nsew")
    log_frm.columnconfigure(0, weight=1)
    log_frm.rowconfigure(0, weight=1)
    main_frm.rowconfigure(6, weight=1)

    txt_log = tk.Text(log_frm, state="disabled", bg="#1e1e1e", fg="#d4d4d4", height=15, wrap="word")
    txt_log.grid(row=0, column=0, sticky="nsew")
    scrollbar = ttk.Scrollbar(log_frm, orient="vertical", command=txt_log.yview)
    scrollbar.grid(row=0, column=1, sticky="ns")
    txt_log['yscrollcommand'] = scrollbar.set

    logger = UILogger(txt_log)

    def select_excel_file():
        if openpyxl is None:
            messagebox.showerror("Thiếu thư viện", "Cần 'openpyxl'. Chạy: pip install openpyxl")
            return
        filepath = filedialog.askopenfilename(filetypes=(("Excel files", "*.xlsx"), ("All files", "*.*")))
        if filepath:
            excel_file_path.set(filepath)

    def on_run():
        params = {
            "username": ent_user.get().strip(),
            "password": ent_pass.get(),
            "province": province_cb.get(),
            "ma_xa": ent_ma_xa.get().strip(),
            "file_path": excel_file_path.get(),
            "col_sophathanh": ent_sohathanh.get().strip(),
            "col_hoten": ent_hoten.get().strip(),
            "col_sodinhdanh": ent_sodinhdanh.get().strip(),
            "col_ngaysinh": ent_ngaysinh.get().strip(),
        }
        
        # Check for presence of all params except password (can be empty)
        if not all(params[k] for k in params if k != 'password'):
            messagebox.showerror("Thiếu thông tin", "Vui lòng nhập đầy đủ thông tin.")
            return

        urls = {
            "Phú Yên": "https://phy.mplis.gov.vn/dc/DonDangKy/KeKhaiDangKyV2",
            "Đắk Lắk": "https://dla.mplis.gov.vn/dc/DonDangKy/KeKhaiDangKyV2",
            "Long An": "https://lan.mplis.gov.vn/dc/DonDangKy/KeKhaiDangKyV2",
        }
        params["base_url"] = urls.get(params["province"])

        btn_run.config(state="disabled")
        logger.log(f"=== BẮT ĐẦU CHẠY ({params['province']} - Mã xã: {params['ma_xa']}) ===")
        
        threading.Thread(target=runner, args=(params,), daemon=True).start()

    def runner(params):
        # --- Excel Processing Setup ---
        logger.log(f"📄 Đang mở file Excel: {params['file_path']}")
        try:
            workbook = openpyxl.load_workbook(params['file_path'])
            sheet = workbook.active
        except Exception as e:
            logger.log(f"❌ Lỗi không mở được file Excel: {e}")
            btn_run.config(state="normal")
            return

        header = [cell.value for cell in sheet[1]]
        try:
            col_indices = {
                "sph": header.index(params['col_sophathanh']),
                "hoten": header.index(params['col_hoten']),
                "sdd": header.index(params['col_sodinhdanh']),
                "ns": header.index(params['col_ngaysinh'])
            }
        except ValueError as e:
            logger.log(f"❌ Lỗi: Không tìm thấy cột trong file Excel: {e}. Tên cột phải khớp chính xác.")
            btn_run.config(state="normal")
            return

        # --- Selenium Start ---
        logger.log("🚀 Khởi động Chrome…")
        options = Options()
        options.add_argument("--start-maximized")
        options.add_experimental_option("detach", True)
        driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        wait = WebDriverWait(driver, 20)

        try:
            driver.get(params['base_url'])
            logger.log(f"🌐 Mở trang: {params['base_url']}")

            wait.until(EC.presence_of_element_located((By.NAME, "username"))).send_keys(params['username'])
            driver.find_element(By.NAME, "password").send_keys(params['password'])
            driver.find_element(By.NAME, "password").send_keys(Keys.ENTER)
            logger.log("🔐 Đang đăng nhập...")
            messagebox.showinfo("Xác minh", "Nếu có xác minh thủ công (captcha), hãy hoàn tất trên trình duyệt rồi bấm OK.")

            logger.log(f"✅ Chọn xã có mã: {params['ma_xa']}")
            option_xpath = f"//select[@id='ddlPhuongXaKeKhai']/option[@value='{params['ma_xa']}']"
            wait.until(EC.element_to_be_clickable((By.XPATH, option_xpath))).click()
            logger.log("✅ Đã chọn xã.")

            # --- Main Loop ---
            rows_to_process = list(sheet.iter_rows(min_row=2))
            total_rows = len(rows_to_process)
            processed_since_save = 0

            for i, row in enumerate(rows_to_process):
                current_row_idx = i + 2 # Excel is 1-based, plus header
                if row_is_highlighted(row):
                    logger.log(f"⏭️ Bỏ qua dòng {current_row_idx} đã được tô màu.")
                    continue
                
                row_values = [cell.value for cell in row]
                ma_phat_hanh = row_values[col_indices["sph"]]
                ho_ten_moi = row_values[col_indices["hoten"]]
                so_cccd = row_values[col_indices["sdd"]]
                nam_sinh_raw = row_values[col_indices["ns"]]

                if not ma_phat_hanh:
                    continue

                logger.log(f"--- 🔹 Bắt đầu xử lý dòng {current_row_idx}/{total_rows+1}: MSPH={ma_phat_hanh} ---")

                # --- Mở cửa sổ tra cứu cho mỗi bản ghi ---
                logger.log("🔎 Mở cửa sổ tra cứu…")
                tra_cuu_button = wait.until(EC.element_to_be_clickable((By.ID, "btnChonDonDangKy")))
                driver.execute_script("arguments[0].click();", tra_cuu_button)
                wait_tracuu_module_ready(driver, timeout=60)
        
                search_and_process_plot(driver, wait, logger, ma_phat_hanh, ho_ten_moi, nam_sinh_raw, so_cccd)
                
                # Đánh dấu đã xử lý
                processed_since_save += 1
                for cell in sheet[current_row_idx]:
                    cell.fill = YELLOW_FILL

                # Lưu file sau mỗi 20 bản ghi
                if processed_since_save > 0 and processed_since_save % 20 == 0:
                    save_path = params['file_path'].replace('.xlsx', f'_processed.xlsx')
                    logger.log(f"💾 Đã xử lý {processed_since_save} bản ghi. Lưu tiến độ vào: {save_path}")
                    try:
                        workbook.save(save_path)
                    except Exception as e:
                        logger.log(f"❌ Lỗi khi lưu file Excel: {e}")

            # --- Final Save ---
            if processed_since_save > 0:
                save_path = params['file_path'].replace('.xlsx', f'_processed.xlsx')
                logger.log(f"💾 Xử lý hoàn tất. Lưu file cuối cùng vào: {save_path}")
                try:
                    workbook.save(save_path)
                except Exception as e:
                    logger.log(f"❌ Lỗi khi lưu file Excel: {e}")

        except Exception as e:
            logger.log(f"❌ LỖI NGHIÊM TRỌNG TRONG QUÁ TRÌNH CHẠY: {e}")
            logger.log(traceback.format_exc())
        finally:
            logger.log("✅ HOÀN TẤT.")
            btn_run.config(state="normal")
            if 'driver' in locals():
                driver.quit()
                logger.log("👍 Đã đóng trình duyệt.")

            
    btn_browse.configure(command=select_excel_file)
    btn_run.configure(command=on_run)
    root.mainloop()

if __name__ == "__main__":
    main_ui()