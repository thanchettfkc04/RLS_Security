from config.config_manager import ConfigManager
from utils.file_helper import get_file_path
from utils.logger import setup_logger
from utils.mail_sender import send_mail
from selenium_tasks.iframe_handler import get_iframe_src
from selenium_tasks.screenshot import fullpage_screenshot
from datetime import datetime
import logging
import os


def main():
    setup_logger()
    logging.info("=== Starting Sending PBI Reports!!! ===")
    env_path = get_file_path("config/PBI.env")
    config_manager = ConfigManager(env_path)
    # Thông tin đăng nhập và URL
    username = config_manager.username
    password = config_manager.password
    base_url = config_manager.report_server_url
    iframe_selector = config_manager.frame_crop
    rpconfigs = config_manager.config_data()
    # smtp config
    smtp_server = config_manager.smtp_server
    smtp_port = config_manager.smtp_port
    smtp_user = config_manager.smtp_user


    for rpconfig in rpconfigs:
        report_link = rpconfig["REPORT_LINK"]
        logging.info(f"!!! Start process for report: {report_link}!!!")   
        email_list = [e.strip() for e in rpconfig["EMAIL"].split(",") if e.strip()]
        body_html = rpconfig["BODY_MAIL"]
        full_rul = f"http://{username}:{password}@{base_url}{report_link}"
        iframe_link = get_iframe_src(full_rul, iframe_selector)
        screenshot_folder = f"screenshot/{rpconfig["REPORT_CODE"]}/"
        os.makedirs(screenshot_folder, exist_ok=True)
        if not iframe_link:
            continue
        iframe_url = f"http://{username}:{password}@{iframe_link}"
        screenshot_path = fullpage_screenshot(iframe_url, rpconfig["REPORT_FILTER"]
                        , rpconfig["SLICER"],rpconfig["HEIGHT"]
                        ,rpconfig["WIDTH"],rpconfig["REPORT_CODE"])
        send_mail(screenshot_path, smtp_server, smtp_port, smtp_user
                , email_list, body_html
                , rpconfig["REPORT_FILTER"], rpconfig["SUBJECT"])
        current_time = datetime.now()
        config_manager.update_last_run(rpconfig["REPORT_CODE"],  current_time)

if __name__ == "__main__":
    try:
        main()
        logging.info("=== Finish sending PBI Report ===")
    except Exception as e:
            logging.error(f"!!! Error when process: {e}") 