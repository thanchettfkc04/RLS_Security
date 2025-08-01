from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import logging
import time



def clear_all_silers(driver):
    logging.info(f"Trying to clear all slicers!")
    wait = WebDriverWait(driver, 20)
    buttons = wait.until(EC.presence_of_all_elements_located(
        (By.XPATH, "//div[contains(@class, 'visual-actionButton')]")
    ))
    found = False
    for btn in buttons:
        try:
            label = btn.find_element(By.XPATH, ".//div[contains(@class, 'ui-role-button-text')]")
            if "CLEAR ALL SLICERS" in label.text or "CLEAR ALL SLICER" in label.text:
                logging.info("!!! Correct button found!!!")
                #scroll to button
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                actions = ActionChains(driver)
                time.sleep(5)
                actions.move_to_element(btn).pause(0.5).click().perform()
                time.sleep(5)
                logging.info("!!! Button clicked!!!")
                actions.move_by_offset(300,0).perform()
                found = True
                break
        except Exception as e:
            logging.info(f"Skip button cause: {e}")
            continue
    if not found:
        logging.info("!!! Button not found !!!")

def select_filter_value(driver, filter_name, value_to_select):
    wait = WebDriverWait(driver, 10)

    # Tìm container chứa các filter
    filter_container = wait.until(EC.presence_of_element_located(
        (By.CSS_SELECTOR, "div.filterPaneModern.isInOutspacePane")
    ))
    filter_cards = filter_container.find_elements(
        By.CSS_SELECTOR, "div.card.categorical.filterOutspaceModern.unselectable.ng-star-inserted"
    )

    # Tìm filter cần thao tác
    target_card = None
    for card in filter_cards:
        try:
            title_element = card.find_element(
                By.CSS_SELECTOR, ".title.trimmedTextWithEllipsis.unselectable.pbi-menu-trigger"
            )
            if filter_name.strip().upper() in title_element.text.strip().upper():
                target_card = card
                break
        except:
            continue

    if not target_card:
        logging.info(f"Filter '{filter_name}' not found.")
        return

    # Mở filter dropdown
    title_element = target_card.find_element(
        By.CSS_SELECTOR, ".title.trimmedTextWithEllipsis.unselectable.pbi-menu-trigger"
    )
    title_element.click()
    logging.info(f"Opened filter: {filter_name}")
    time.sleep(1)

    # Xử lý từng giá trị trong danh sách
    values = [v.strip() for v in value_to_select.split(",") if v.strip()]
    for val in values:
        try:
            # Tìm ô tìm kiếm
            search_box = WebDriverWait(target_card, 10).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search']"))
            )
            search_box.clear()
            search_box.send_keys(val)
            logging.info(f"Searching for: {val}")
        except Exception as e:
            logging.error(f"Could not find search box for value '{val}'")
            continue

        time.sleep(1)  # Cho kết quả hiện ra

        try:
            checkbox_label = wait.until(
                EC.element_to_be_clickable((By.XPATH, f"//span[text()='{val}']/ancestor::div[contains(@class,'slicerItemContainer')]"))
            )
            checkbox_label.click()
            time.sleep(3)
            logging.info(f"Selected value: {val}")
        except:
            try:
                checkbox_container = driver.find_element(By.XPATH,f"//span[text()='{val}']/ancestor::div[contains(@class,'slicerItemContainer')]")
                driver.execute_script("arguments[0].click;",checkbox_container)
                logging.info(f"JS Clicked on value: {val}")
            except:
                logging.error(f"Could not click on value: {val}")

    # (Optional) Đóng dropdown sau khi chọn xong
    try:
        body = driver.find_element(By.TAG_NAME, "body")
        body.click()  # Click vào ngoài để đóng dropdown
    except:
        pass

def select_multiple_filters(driver, filter_string):
    """
    Get filter string type: "VUNG_KHDN=DHMT,HCM;KHOI_KHDN_SME,VIP"
    Then call select filter_value for each filter
    """
    if not filter_string or not isinstance(filter_string, str):
        logging.info("Empty or invalid filter string")
        return
    filter_items = filter_string.split(";")
    for item in filter_items:
        if "=" not in item:
            logging.info(f"Invalid filter format: '{item}'")
            continue
        filter_name, values_str = item.split("=", 1)
        filter_name= filter_name.strip()
        values_str= values_str.strip()
        if filter_name and values_str:
            logging.info(f"Applying filter: '{item}'")
            select_filter_value(driver, filter_name,values_str)
        else:
            logging.warning(f"Skipping incomplete filter entry: '{item}'")
