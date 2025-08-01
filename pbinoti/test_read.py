import pandas as pd
import schedule
import time
from config_manager import ConfigManager
from utils import get_file_path
from datetime import datetime, timedelta


env_path = get_file_path("PBI.env")
config_manager = ConfigManager(env_path)

# Thông tin đăng nhập và URL
username = config_manager.username
password = config_manager.password
base_url = config_manager.report_server_url
iframe_selector = config_manager.frame_crop
report_path = "/powerbi/SANBOX/Dashboard/KHDN-sanbox/TEST_robotic/TEST_ROBOTIC_KHDN.DSH.002-FD.daily.report"  # Đường dẫn đến báo cáo cụ thể
# Tạo URL với thông tin đăng nhập
# url = f"http://{username}:{password}@{base_url}{report_path}"

# iframe_link = get_iframe_src(url, iframe_selector)
# iframe_url = f"http://{username}:{password}@{iframe_link}"

rpconfigs = config_manager.config_data()

for rpconfig in rpconfigs:
    report_link = rpconfig["REPORT_LINK"]
    email_list = [e.strip() for e in rpconfig["EMAIL"].split(",") if e.strip()]
    body_html = rpconfig["BODY_MAIL"]
    full_rul = f"http://{username}:{password}@{base_url}{report_link}"
    
    print(rpconfig)
    current_time = datetime.now()
    config_manager.update_last_run(rpconfig["REPORT_CODE"],  current_time)
    