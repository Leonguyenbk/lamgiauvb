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
import tempfile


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
def close_blocking_jconfirm_vbdlis(driver, timeout=5):
    """
    Đóng bất kỳ popup jConfirm-vbdlis nào đang mở (OK / Đồng ý).
    Dùng khi click bị ElementClickIntercepted do popup che.
    """
    try:
        popup = WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR, "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open")
            )
        )
        try:
            btn = popup.find_element(
                By.CSS_SELECTOR,
                ".jconfirm-buttons button.btn.btn-orange"
            )
        except NoSuchElementException:
            btn = popup.find_element(
                By.CSS_SELECTOR,
                ".jconfirm-buttons button"
            )

        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        driver.execute_script("arguments[0].click();", btn)

        wait_all_jconfirm_closed(driver, timeout=timeout)
        return True
    except Exception:
        return False

YELLOW_FILL = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")

def row_is_highlighted(row):
    for cell in row:
        if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color.rgb == "FFFFFF00":
            return True
    return False

def wait_query_done(driver, timeout=30):
    try:
        WebDriverWait(driver, 3).until(lambda d: d.execute_script("return window.jQuery !== undefined;"))
        WebDriverWait(driver, timeout).until(lambda d: d.execute_script("return jQuery.active === 0;"))
    except Exception:
        pass

def auto_close_all_jconfirm(driver):
    try:
        buttons = driver.find_elements(By.CSS_SELECTOR, "div.jconfirm.jconfirm-open .jconfirm-buttons button")
        for btn in reversed(buttons):
            if btn.is_displayed():
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(0.2)
    except Exception:
        pass

def wait_all_jconfirm_closed(driver, timeout=15):
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: not d.find_elements(By.CSS_SELECTOR, "div.jconfirm.jconfirm-open")
        )
    except TimeoutException:
        auto_close_all_jconfirm(driver)

def wait_click_vbdlis_jconfirm(driver, wait, button_css, log_msg_start, log_msg_success):
    logger.log(log_msg_start)
    popup = wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "body > div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open")))
    
    confirm_button = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, button_css)))
    confirm_button.click()
    logger.log(log_msg_success)

    wait.until(EC.invisibility_of_element(popup))

def wait_tracuu_module_ready(driver, timeout=60):
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "#donDangKyTraCuuModule"))
    )
    WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, "#donDangKyTraCuuModule"))
    )
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".jquery-loading-modal__bg"))
        )
    except:
        pass
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("""
            let el = document.querySelector("#donDangKyTraCuuModule");
            if (!el) return false;
            return el.offsetHeight > 0 && el.offsetWidth > 0;
        """)
    )
    print("✅ Module tra cứu (#donDangKyTraCuuModule) đã load xong!")

def wait_tracuu_section_ready(driver, timeout=60):
    selector = "#donDangKyTraCuuModule > div.panel-body > div > div:nth-child(3)"
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, selector))
    )
    WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, selector))
    )
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".jquery-loading-modal__bg"))
        )
    except:
        pass
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("""
            let el = document.querySelector(arguments[0]);
            if (!el) return false;
            let rect = el.getBoundingClientRect();
            return rect.width > 0 && rect.height > 0;
        """, selector)
    )
    print("✅ Vùng tra cứu (div:nth-child(3)) đã load xong!")

def wait_and_count_tblTraCuu(driver, timeout=60):
    table_selector = "#tblTraCuuTinhHinhDangKy"

    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, table_selector))
    )
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".jquery-loading-modal__bg"))
        )
    except:
        pass
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("""
            let p = document.querySelector("#tblTraCuuTinhHinhDangKy_processing");
            if (p && p.offsetParent !== null) return false;
            return true;
        """)
    )
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("""
            let tb = document.querySelector("#tblTraCuuTinhHinhDangKy tbody");
            return tb && tb.children.length >= 0;
        """)
    )

    count = driver.execute_script("""
        let table = document.querySelector("#tblTraCuuTinhHinhDangKy");
        if (!table) return -1;

        let rows = table.querySelectorAll("tbody tr");
        if (!rows || rows.length === 0) return 0;

        let count = 0;
        rows.forEach(r => {
            let td = r.querySelector("td");
            if (td && td.classList.contains("dataTables_empty")) return;
            count++;
        });

        return count;
    """)

    print("➡️ Số bản ghi:", count)
    return count

def search_and_process_plot(driver, wait, logger, ma_phat_hanh, ho_ten_moi, nam_sinh, so_cccd):
    try:
        # --- Nhập Mã số phát hành ---
        input_msp = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR,
            "#dvTraCuuTinhHinhDangKyChiTiet > div:nth-child(1) > div.col-md-8.col-sm-12 > fieldset > div:nth-child(3) > div:nth-child(1) > div > input"
        )))
        input_msp.clear()
        input_msp.send_keys(str(ma_phat_hanh))
        input_msp.send_keys(Keys.ENTER)

        # Chờ bảng load
        wait_tracuu_section_ready(driver)
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "tblTraCuuTinhHinhDangKy_info"))
        )
        wait_query_done(driver)
        auto_close_all_jconfirm(driver)

        # Đếm số bản ghi
        total_records = wait_and_count_tblTraCuu(driver)
        logger.log(f"🔎 Tìm thấy {total_records} bản ghi cho MSPH {ma_phat_hanh}.")

        if total_records == 0:
            return False, "Không tìm thấy bản ghi"

        process_all_records_in_search_table(driver, wait, total_records, logger, ho_ten_moi, nam_sinh, so_cccd)       

        final_note = f"Có: {total_records} bản ghi"
        return True, final_note

    except NoSuchWindowException:
        error_message = "Lỗi: Cửa sổ trình duyệt đã bị đóng đột ngột."
        logger.log(f"❌ {error_message} (MSPH {ma_phat_hanh})")
        return True, "Lỗi (Cửa sổ đóng)"

    except Exception as ex:
        logger.log(
            f"❌ Có lỗi xảy ra khi xử lý mã số phát hành {ma_phat_hanh}: {ex}"
        )
        logger.log(traceback.format_exc())
        return True, f"Lỗi khi xử lý MSPH {ma_phat_hanh}"
    
def chon_ban_ghi_dau_tien(driver, timeout=30, logger: UILogger = None):
    wait = WebDriverWait(driver, timeout)
    first_row = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "#tblTraCuuTinhHinhDangKy tbody tr")
        )
    )
    if "Không tìm thấy" in first_row.text:
        return False

    checkbox = wait.until(
        EC.element_to_be_clickable(
            (By.CSS_SELECTOR,
             "#tblTraCuuTinhHinhDangKy tbody tr:nth-child(1) td.select-checkbox")
        )
    )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", checkbox)

    try:
        checkbox.click()
    except ElementClickInterceptedException as e:
        # Bị popup jConfirm che (jconfirm-scrollpane)
        if "jconfirm-scrollpane" in str(e):
            if logger:
                logger.log("⚠️ Click checkbox bị chặn bởi popup jConfirm. Đang cố gắng đóng popup...")

            closed = close_blocking_jconfirm_vbdlis(driver, timeout=10)
            if not closed:
                if logger:
                    logger.log("⚠️ Không đóng được popup jConfirm-vbdlis. Bỏ qua thửa này.")
                return False

            if logger:
                logger.log("✅ Đã đóng popup, thử chọn lại dòng đầu...")

            first_row = wait.until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "#tblTraCuuTinhHinhDangKy tbody tr")
                )
            )
            if "Không tìm thấy" in first_row.text:
                return False

            checkbox = wait.until(
                EC.element_to_be_clickable(
                    (By.CSS_SELECTOR,
                     "#tblTraCuuTinhHinhDangKy tbody tr:nth-child(1) td.select-checkbox")
                )
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", checkbox)
            # dùng JS click cho chắc
            driver.execute_script("arguments[0].click();", checkbox)
        else:
            raise

    wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "#tblTraCuuTinhHinhDangKy tbody tr.selected")
        )
    )

    btn_chon = wait.until(
        EC.element_to_be_clickable((By.ID, "btnLuuChonTinhHinhDangKy"))
    )
    btn_chon.click()

    wait.until(
        EC.invisibility_of_element_located((By.ID, "donDangKyTraCuuModule"))
    )
    return True
   
def open_chu_su_dung_edit_modal(driver, wait, logger=None):
    """
    Chọn bản ghi đầu tiên trong treeChuSuDung, nhấn nút Sửa chủ sử dụng,
    và chờ modal chi tiết chủ sử dụng mở ra (ID thay đổi).
    """

    try:
        # 1️⃣ Chờ tree load
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "#treeChuSuDung")))

        # 2️⃣ Chọn node đầu tiên
        first_node = wait.until(EC.element_to_be_clickable((
            By.CSS_SELECTOR,
            "#treeChuSuDung li[role='treeitem'] > a.jstree-anchor"
        )))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", first_node)
        first_node.click()
        wait_query_done(driver, timeout=30)
        # Chờ jsTree set aria-selected="true"
        wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            "#treeChuSuDung li[aria-selected='true']"
        )))

        if logger:
            logger.log("🌳 Đã chọn bản ghi đầu tiên trong treeChuSuDung.")

        # 3️⃣ Nhấn nút Sửa chủ sử dụng
        btn_edit = wait.until(EC.element_to_be_clickable((By.ID, "btnSuaChuSuDung")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn_edit)
        btn_edit.click()

        if logger:
            logger.log("🟦 Đã nhấn nút Sửa chủ sử dụng.")

        # 4️⃣ Chờ modal hiển thị (không dùng ID vì ID luôn thay đổi)
        modal = wait.until(
            EC.visibility_of_element_located((
                By.CSS_SELECTOR,
                "div.modal.top-left-menu__child-modal-popup.in"
            ))
        )

        if logger:
            logger.log("🟩 Modal chi tiết chủ sử dụng đã mở thành công.")

        return modal

    except Exception as e:
        if logger:
            logger.log(f"❌ Lỗi khi mở modal chủ sử dụng: {e}")
        return None
    
def select_owner(driver, wait, logger, full_name):

    full_name = full_name.strip().upper()
    # 1️⃣ Modal vợ chồng / chủ sử dụng đang mở
    modal = wait.until(
        EC.visibility_of_element_located(
            (By.CSS_SELECTOR, "div.modal.top-left-menu__child-modal-popup.in")
        )
    )
    logger.log(f"🔎 Đang tìm tên chủ sử dụng: {full_name}")

    # 2️⃣ Tìm tất cả <li name='canhan'>
    li_list = modal.find_elements(By.CSS_SELECTOR, "li[name='canhan']")
    target_li = None

    for li in li_list:
        text = li.text.upper()
        if full_name in text:
            target_li = li
            logger.log(f"✅ Tìm thấy chủ sử dụng: {text}")
            break

    if not target_li:
        logger.log("❌ Không tìm thấy họ tên cần chọn trong danh sách.")
        return False

    # 3️⃣ Scroll + click chọn dòng
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", target_li)

    try:
        target_li.click()
    except Exception:
        try:
            b = target_li.find_element(By.TAG_NAME, "b")
            driver.execute_script("arguments[0].click();", b)
        except Exception:
            logger.log("⚠️ Không click được vào dòng chủ sử dụng.")
            return False

    logger.log("👉 Đã click chọn bản ghi chủ sử dụng.")

    # 4️⃣ Chờ nút EDIT hiện & click
    try:
        edit_button = wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "a[name='editcanhan'].btn.btn-orange")
            )
        )

        # Chờ style: display != none
        wait.until(
            lambda d: d.execute_script(
                "return window.getComputedStyle(arguments[0]).display != 'none';",
                edit_button
            )
        )
        logger.log("🔧 Nút 'Cập nhật' đã hiển thị, chuẩn bị click...")

        try:
            edit_button.click()
        except Exception:
            driver.execute_script("arguments[0].click();", edit_button)

        logger.log("✏️ Đã nhấn nút 'Cập nhật' (editcanhan).")
        return True

    except Exception as e:
        logger.log(f"❌ Không thấy hoặc không click được nút editcanhan: {e}")
        return False
    
def wait_person_modal(driver, wait, logger):

    try:
        # We are looking for the modal that CONTAINS the person info form.
        # The form ID seems to be prefixed with 'frmThongTinCoBanCaNhan'.
        # The modal itself is a div with class 'modal' and is visible.
        modal = wait.until(
            lambda d: next(
                (
                    m for m in d.find_elements(By.CSS_SELECTOR, "div.modal")
                    if m.value_of_css_property("display") == "block"
                    and m.find_elements(By.CSS_SELECTOR, "form[id^='frmThongTinCoBanCaNhan']")
                ),
                None
            )
        )
        logger.log(f"📌 Modal cá nhân mở: {modal.get_attribute('id')}")
        return modal

    except Exception as e:
        logger.log(f"❌ Không tìm thấy modal cá nhân mở: {e}")
        return None
    
def get_active_form(driver, prefix):
    return driver.execute_script("""
        let prefix = arguments[0];
        let forms = [...document.querySelectorAll('div[id^="' + prefix + '"]')];
        let best = null, bestZ = 0;

        for (let f of forms) {
            let cs = window.getComputedStyle(f);
            let z = parseInt(cs.zIndex || "0");
            let bf = window.getComputedStyle(f, "::before");
            let hasBefore = bf && bf.content && bf.content !== "none";

            if (hasBefore || z > bestZ) {
                best = f;
                bestZ = z;
            }
        }
        return best;
    """, prefix)

def edit_person_info(driver, wait, logger, nam_sinh, so_cccd):

    # ⭐ Tìm đúng form đang mở theo prefix
    form_canhan = get_active_form(driver, "frmThongTinCoBanCaNhan")
    if not form_canhan:
        logger.log("❌ Không tìm thấy form thông tin cá nhân")
        return False
    
    form_canhan_id = form_canhan.get_attribute("id")
    logger.log(f"📄 Form thông tin cá nhân đã mở: #{form_canhan_id}")

    # 2️⃣ Năm sinh
    try:
        selector = f"#{form_canhan_id} form > div:nth-child(1) > div:nth-child(4) > div > input"
        ip_namsinh = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selector)))
        driver.execute_script("arguments[0].value = '';", ip_namsinh)
        driver.execute_script("arguments[0].value = arguments[1];", ip_namsinh, nam_sinh)
        logger.log(f"📝 Đã nhập Năm sinh: {nam_sinh}")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập Năm sinh: {e}")

    # 3️⃣ CCCD cá nhân
    try:
        selector = f"#{form_canhan_id} form > div:nth-child(2) > div:nth-child(2) > div > input"
        ip_cccd = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selector)))
        driver.execute_script("arguments[0].value = '';", ip_cccd)
        driver.execute_script("arguments[0].value = arguments[1];", ip_cccd, so_cccd)
        logger.log(f"🆔 Đã nhập CCCD cá nhân: {so_cccd}")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập CCCD cá nhân: {e}")

    # 4️⃣ Form giấy tờ tùy thân
    try:
        form_gt = get_active_form(driver, "frmGiayToTuyThan")
        if form_gt:
            form_gt_id = form_gt.get_attribute("id")
            selector = f"#{form_gt_id} form > div.form-wrapper > div.content > div:nth-child(2) > div.col-sm-2 > div > input"
            ip_gt = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selector)))
            driver.execute_script("arguments[0].value = '';", ip_gt)
            driver.execute_script("arguments[0].value = arguments[1];", ip_gt, so_cccd)
            logger.log(f"🆔 Đã nhập CCCD Giấy tờ: {so_cccd}")
        else:
            logger.log("⚠️ Không tìm thấy form Giấy tờ tùy thân, bỏ qua.")
    except Exception as e:
        logger.log(f"❌ Lỗi nhập CCCD giấy tờ: {e}")


    return True
    
def wait_record_and_tree_ready(driver, timeout=20):
    """
    Chờ:
    1. Bản ghi đầu tiên trong bảng có class 'selected'
    2. #treeChuSuDung aria-busy = false
    """

    end = time.time() + timeout

    while time.time() < end:
        row_ok = tree_ok = False

        # 1️⃣ Kiểm tra bản ghi đầu tiên đã selected
        try:
            first_row = driver.find_element(
                By.CSS_SELECTOR,
                "#tblTraCuuTinhHinhDangKy tbody tr"
            )
            if "selected" in first_row.get_attribute("class"):
                row_ok = True
        except:
            pass

        # 2️⃣ Kiểm tra tree đã load xong (aria-busy='false')
        try:
            tree = driver.find_element(By.ID, "treeChuSuDung")
            if tree.get_attribute("aria-busy") == "false":
                tree_ok = True
        except:
            pass

        # Khi cả hai đều OK thì thoát
        if row_ok and tree_ok:
            return True

        time.sleep(0.15)

    raise TimeoutException("❌ Chưa load đủ 2 điều kiện trong thời gian cho phép.")

def save_canhan(driver, wait, logger):
    """
    Nhấn nút LƯU cá nhân trong popup thông tin cá nhân.
    ID thay đổi nên dùng selector id^='btnSaveCaNhan-'
    """

    try:
        btn = wait.until(
            EC.element_to_be_clickable((
                By.CSS_SELECTOR,
                "button[id^='btnSaveCaNhan-']"
            ))
        )

        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)

        try:
            btn.click()
        except:
            driver.execute_script("arguments[0].click();", btn)

        logger.log("💾 Đã nhấn nút LƯU (cá nhân).")
        return True

    except Exception as e:
        logger.log(f"❌ Không thể nhấn Lưu cá nhân: {e}")
        return False

def save_vochong(driver, wait, logger):
    """
    Nhấn nút LƯU thông tin Vợ chồng trong popup vợ chồng.
    Selector: id^='btnSaveVoChong-'    """

    try:
        btn = wait.until(
            EC.element_to_be_clickable((
                By.CSS_SELECTOR,
                "button[id^='btnSaveVoChong-']"
            ))
        )

        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)

        try:
            btn.click()
        except:
            driver.execute_script("arguments[0].click();", btn)

        logger.log("💾 Đã nhấn nút LƯU (vợ chồng).")
        return True

    except Exception as e:
        logger.log(f"❌ Không thể nhấn LƯU vợ chồng: {e}")
        return False
    
def perform_bo_don(driver, wait, logger: UILogger):
    try:
        btn_bo_don = wait.until(EC.element_to_be_clickable((By.ID, "btnBoDonDangKy")))
        btn_bo_don.click()

        wait.until(
            EC.visibility_of_element_located((
                By.CSS_SELECTOR,
                "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open"
            ))
        )
        print("👉 Popup xác nhận 'Bỏ đơn' đã xuất hiện")

        btn_orange = wait.until(
            EC.element_to_be_clickable((
                By.CSS_SELECTOR,
                "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open .jconfirm-buttons button.btn.btn-orange"
            ))
        )
        print("👉 Nút cam 'Đồng ý' đã sẵn sàng")
        btn_orange.click()
        print("👉 Đã nhấn nút cam 'Đồng ý'")

        wait.until(
            EC.invisibility_of_element_located((
                By.CSS_SELECTOR,
                "div.jconfirm.jconfirm-vbdlis-theme.jconfirm-open"
            ))
        )
        print("✅ Tất cả popup đã đóng – Bỏ đơn thành công!")
        logger.log("✅ Thao tác 'Bỏ đơn' hoàn tất.")
        return True

    except Exception as e:
        logger.log(f"❌ Lỗi trong quá trình 'Bỏ đơn': {e}")
        print(f"❌ Lỗi trong quá trình 'Bỏ đơn': {e}")
        return False

def process_all_records_in_search_table(driver, wait, total, logger: UILogger, ho_ten_moi, nam_sinh, so_cccd):
    auto_close_all_jconfirm(driver)

    if total == 0:
        return 0

    processed = 0
    notes = []

    for idx in range(1, total + 1):
        logger.log(f"➡️  Đang xử lý bản ghi {idx}/{total}")

        try:
            # Chọn dòng tương ứng trong bảng
            row_css = f"#tblTraCuuTinhHinhDangKy tbody tr:nth-child({idx})"
            checkbox = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, row_css + " td.select-checkbox")))
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", checkbox)
            checkbox.click()

            # Nhấn nút "Chọn"
            btn_chon = wait.until(EC.element_to_be_clickable((By.ID, "btnLuuChonTinhHinhDangKy")))
            driver.execute_script("arguments[0].click();", btn_chon)

            # Đợi modal tra cứu đóng lại
            wait.until(EC.invisibility_of_element_located((By.ID, "donDangKyTraCuuModule")))
            wait_query_done(driver, timeout=60)
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "#treeChuSuDung")))
            wait_record_and_tree_ready(driver, timeout=60)
            wait_query_done(driver, timeout=60)
            first_anchor = wait.until(
                EC.presence_of_element_located((
                    By.CSS_SELECTOR,
                    "#treeChuSuDung li[role='treeitem'] > a.jstree-anchor"
                ))
            )
            note_text = first_anchor.text.strip()
            print("➡️ Note text:", note_text)
            open_chu_su_dung_edit_modal(driver, wait, logger)
            wait_query_done(driver, timeout=60)
            if "Cá nhân" in note_text:
                logger.log("⚠️ Bản ghi là Cá nhân, tiến hành chỉnh sửa.")
                wait_person_modal(driver, wait, logger)
                edit_person_info(driver, wait, logger, nam_sinh, so_cccd)
                save_canhan(driver, wait, logger)
                wait_query_done(driver, timeout=60)
            else:
                logger.log("⚠️ Bản ghi là khác Cá nhân, tiến hành chỉnh sửa.")
                select_owner(driver, wait, logger, ho_ten_moi)
                wait_query_done(driver, timeout=60)
                wait_person_modal(driver, wait, logger)
                edit_person_info(driver, wait, logger, nam_sinh, so_cccd)
                save_canhan(driver, wait, logger)
                wait_query_done(driver, timeout=60)
                save_vochong(driver, wait, logger)
                wait_query_done(driver, timeout=60)
            perform_bo_don(driver, wait, logger)                          
            
        except (NoSuchWindowException, Exception) as e:
            logger.log(f"❌ Lỗi nghiêm trọng khi xử lý bản ghi {idx}: {e}")
            notes.append(f"Bản ghi {idx}: Lỗi nghiêm trọng - {e}")
            continue

    return processed, " | ".join(notes)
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
        options.add_argument(r"--user-data-dir=D:\Python\chrome_profile")


        # 💥 Tạo profile tạm để tránh lỗi failed to write prefs
        temp_dir = tempfile.mkdtemp()
        options.add_argument(f"--user-data-dir={temp_dir}")

        driver = webdriver.Chrome(options=options)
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
                
                # Convert năm sinh thành chuỗi sạch
                if nam_sinh_raw is None:
                    nam_sinh = ""
                else:
                    nam_sinh = str(nam_sinh_raw).strip()
                    # Loại 1975.0 → 1975
                    if nam_sinh.endswith(".0"):
                        nam_sinh = nam_sinh.replace(".0", "")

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
