import logging
import os
from datetime import datetime

def setup_logger():
    #config logging
    log_dir = "logs/"
    os.makedirs(log_dir, exist_ok=True)
    log_file = os.path.join(log_dir, f"rerport_log_{datetime.now().strftime('%Y%m%d')}.log")
    logging.basicConfig(
        filename=log_file,
        filemode="a",
        format="%(asctime)s - %(levelname)s - %(message)s",
        level=logging.INFO
    )
    return logging