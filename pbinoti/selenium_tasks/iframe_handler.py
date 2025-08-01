from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
import logging


def get_iframe_src(url, iframe_selector):
    """
    Gets the src attribute of an iframe element.

    Args:
        driver: The Selenium WebDriver instance.
        iframe_selector: The CSS selector of the iframe.

    Returns:
        The src attribute of the iframe, or None if the iframe is not found.
    """
    try:
        logging.info(f"Start get source link for report - {url}!")
        # Thiết lập các tùy chọn cho Chrome
        # chrome_options = Options()
        # chrome_options.add_argument("--start-maximized")  # Mở trình duyệt ở chế độ toàn màn hình
        chrome_options = Options()
        chrome_options.add_argument('--headless')
        chrome_options.add_argument('--start-maximized')
        # Khởi tạo dịch vụ ChromeDriver
        service = Service('chromedriver-win64/chromedriver.exe') 
        driver = webdriver.Chrome(service=service, options=chrome_options)
        driver.get(url)
        # Wait for the iframe to be present in the DOM
        iframe = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, iframe_selector))
        )

        # Wait for the iframe to be visible
        iframe = WebDriverWait(driver, 10).until(
            EC.visibility_of_element_located((By.CSS_SELECTOR, iframe_selector))
        )

        # scrollable_element = driver.find_element(By.CSS_SELECTOR, iframe_selector)  # hoặc thử class khác

        # In ra kích thước thật
        scroll_height = driver.execute_script("return arguments[0].scrollHeight;", iframe)
        scroll_width = driver.execute_script("return arguments[0].scrollWidth;", iframe)
        logging.info(f"scroll_height={scroll_height}, scroll_width={scroll_width}")

        # Get the src attribute
        iframe_src = iframe.get_attribute("src")
        iframe_link=iframe_src.replace('http://', '', 1)
        driver.quit()
        return iframe_link
    except TimeoutException:
        logging.info(f"Timeout: Iframe with selector '{iframe_selector}' not found or not visible within 10 seconds.")
        return None
    except Exception as e:
        logging.info(f"An error occurred: {e}")
        return None