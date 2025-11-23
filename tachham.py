def click_owner_and_edit(driver, wait, logger, full_name, nam_sinh, so_cccd):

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

    except Exception as e:
        logger.log(f"❌ Không thấy hoặc không click được nút editcanhan: {e}")
        return False

    # 5️⃣ Đợi FORM THÔNG TIN CÁ NHÂN mở
    try:
        form_canhan = wait.until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR, "div[id^='frmThongTinCoBanCaNhan-']")
            )
        )
        logger.log("📄 Form thông tin cá nhân đã mở.")
    except Exception as e:
        logger.log(f"❌ Không tìm thấy form thông tin cá nhân: {e}")
        return False

    # 6️⃣ Nhập NĂM SINH
    try:
        nam_sinh_input = form_canhan.find_element(
            By.CSS_SELECTOR, "form > div:nth-child(1) > div:nth-child(4) > div > input"
        )
        nam_sinh_input.clear()
        nam_sinh_input.send_keys(nam_sinh)
        logger.log(f"📝 Đã nhập Năm sinh: {nam_sinh}")
    except Exception as e:
        logger.log(f"❌ Không nhập được Năm sinh: {e}")

    # 7️⃣ Nhập CCCD vào form cá nhân
    try:
        cccd_input_personal = form_canhan.find_element(
            By.CSS_SELECTOR, "form > div:nth-child(2) > div:nth-child(2) > div > input"
        )
        cccd_input_personal.clear()
        cccd_input_personal.send_keys(so_cccd)
        logger.log(f"🆔 Đã nhập CCCD (form cá nhân): {so_cccd}")
    except Exception as e:
        logger.log(f"❌ Không nhập được CCCD (form cá nhân): {e}")

    # 8️⃣ Nhập CCCD vào form Giấy tờ tùy thân
    try:
        form_giayto = wait.until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR, "div[id^='frmGiayToTuyThan-']")
            )
        )
        cccd_input_giayto = form_giayto.find_element(
            By.CSS_SELECTOR,
            "form > div.form-wrapper > div.content > div:nth-child(2) > div.col-sm-2 > div > input"
        )
        cccd_input_giayto.clear()
        cccd_input_giayto.send_keys(so_cccd)
        logger.log(f"🆔 Đã nhập CCCD (Giấy tờ tùy thân): {so_cccd}")
    except Exception as e:
        logger.log(f"❌ Không nhập được CCCD (Giấy tờ tùy thân): {e}")

    return True
