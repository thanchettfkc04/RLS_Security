from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from selenium_tasks.slicer_handler import clear_all_silers, select_multiple_filters
from datetime import datetime
from PIL import Image
import time
import math
import logging
import io


def fullpage_screenshot(iframe_link, filter_string, slicer, report_height, report_width, report_code):
    try:
        logging.info(f"Start capture report screenshot link for report - {iframe_link}!")
        # please note that we MUST use headless mode
        chrome_options = Options()
        chrome_options.add_argument('--headless')
        chrome_options.add_argument('--start-maximized')
        service = Service('chromedriver-win64/chromedriver.exe')
        driver = webdriver.Chrome(service=service, options=chrome_options)
        driver.get(iframe_link)
        time.sleep(30)
        if slicer == 1 and not math.isnan(slicer):
            clear_all_silers(driver)
        select_multiple_filters(driver, filter_string)
        # height = driver.execute_script('return document.documentElement.scrollHeight')
        # width  = driver.execute_script('return document.documentElement.scrollWidth')
        driver.set_window_size(report_width, report_height) 
        
        time.sleep(5)
        # driver.save_screenshot("screenshot1.png")

        # element = driver.find_element_by_css_selector(".displayAreaViewport")
        element = driver.find_element(By.CSS_SELECTOR, ".displayAreaViewport")
        scale = driver.execute_script("return window.devicePixelRatio")
        logging.info(f"devicePixelRatio ={scale}")

        location = element.location
        size = element.size
        left = int(location['x'] * scale)
        top = int(location['y'] * scale)
        right = int((location['x'] + size['width']) * scale)
        bottom = int((location['y'] + size['height']) * scale)

        screenshot_png = driver.get_screenshot_as_png()
        # driver.save_screenshot("display_area.png", x=left, y=top, width=size['width'], height=size['height'])
        image = Image.open(io.BytesIO(screenshot_png))
        # image = Image.open(io.BytesIO(screenshot_png))
        cropped = image.crop((left, top, right, bottom))
        current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
        screenshot_path = f"screenshot/{report_code}/screenshot_{current_time}.png"
        cropped.save(screenshot_path)
        logging.info(f"Finish capture report screenshot at {screenshot_path} for report - {iframe_link}!")
        # driver.save_screenshot("display_area.png", x=left, y=top, width=size['width'], height=size['height'])
        driver.quit()
        return screenshot_path
    except Exception as e:
        logging.error(f"Can not get fullpage_screenshot cause: {e}")
        raise