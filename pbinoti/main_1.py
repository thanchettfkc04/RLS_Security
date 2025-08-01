import smtplib
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from datetime import datetime
import schedule
import time
import os

import logging
import sys
from config_manager import ConfigManager
# from powerbi_api import PowerBIAPI
from utils import get_file_path

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)

env_path = get_file_path("PBI.env")
config_file = "TEST"
config_manager = ConfigManager(env_path, config_file)
# power_bi_api = PowerBIAPI(config_manager.report_server_url, config_manager.username, config_manager.password)



def take_screenshot_and_send_email():
    # Cấu hình trình duyệt
    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--window-size=1920,1080")

    driver_path = "/path/to/chromedriver"  # ví dụ: /usr/bin/chromedriver
    driver = webdriver.Chrome(executable_path=driver_path, options=chrome_options)

    try:
        # Mở báo cáo Power BI
        powerbi_url = "https://app.powerbi.com/view?r=your_report_url"
        driver.get(powerbi_url)
        time.sleep(10)  # Đợi báo cáo tải xong

        # Chụp màn hình
        screenshot_path = "powerbi_screenshot.png"
        driver.save_screenshot(screenshot_path)

        # Gửi email bằng SMTP server
        smtp_server = "smtp.yourmailserver.com"
        smtp_port = 587  # hoặc 465 nếu dùng SSL
        smtp_user = "your_username@yourdomain.com"
        smtp_pass = "your_password"

        from_email = smtp_user
        to_email = "receiver@example.com"

        # Tạo email
        msg = MIMEMultipart()
        msg["From"] = from_email
        msg["To"] = to_email
        msg["Subject"] = f"Báo cáo Power BI hàng ngày - {datetime.now().strftime('%Y-%m-%d')}"

        body = "Chào anh/chị,\n\nĐây là báo cáo Power BI được gửi tự động vào lúc 7h sáng.\n\nTrân trọng."
        msg.attach(MIMEText(body, "plain"))

        # Đính kèm ảnh chụp
        with open(screenshot_path, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(screenshot_path)}")
            msg.attach(part)

        # Gửi email
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(smtp_user, smtp_pass)
        server.send_message(msg)
        server.quit()

        print(">>> Đã gửi email báo cáo thành công.")

    finally:
        driver.quit()

# Lên lịch chạy mỗi ngày lúc 7:00 sáng
schedule.every().day.at("07:00").do(take_screenshot_and_send_email)

# Vòng lặp đợi chạy theo lịch
while True:
    schedule.run_pending()
    time.sleep(60)
