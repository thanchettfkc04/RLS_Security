import os
import sys
import logging

logger = logging.getLogger(__name__)

def get_file_path(filename):
    # if getattr(sys, 'frozen', False):  # Nếu đang chạy trong file .exe
    #     base_path = os.getcwd()
    # else:  # Khi chạy Python script bình thường
    #     base_path = os.path.dirname(__file__)
    # base_path = os.path.dirname(__file__)
    base_path = os.path.dirname(os.path.abspath(sys.argv[0]))
    # print(base_path)
    logger.info(f"File name is...{filename}")
    logger.info(f"Base path is...{base_path}")
    return os.path.join(base_path, filename)