import os
import sys
from dotenv import load_dotenv
import logging

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)

def get_file_path(filename):
    if getattr(sys, 'frozen', False):  # If running in .exe
        base_path = os.getcwd()
    else:  # When running Python script normally
        base_path = os.path.dirname(os.path.dirname(__file__))
    
    logger.info(f"File name is...{filename}")
    logger.info(f"Base path is...{base_path}")
    return os.path.join(base_path, filename)

# Load environment variables
env_path = get_file_path("PBI.env")
load_dotenv(env_path)

# Configuration information
class Config:
    # Power BI Report Server settings
    REPORT_SERVER_URL = os.getenv("PBI_URL")
    USERNAME = os.getenv("PBI_USER")
    PASSWORD = os.getenv("PBI_PWD")
    
    # File paths
    CONFIG_ENV = os.getenv("PBI_CONFIG")
    TEMP_ENV = os.getenv("PBI_CONFIG_TEMP")
    CONFIG_FILE = get_file_path(CONFIG_ENV)
    TEMP_FILE = get_file_path(TEMP_ENV)
    
    # Excel sheet names
    CONFIG_SECURITY_SHEET = os.getenv("PBI_SC_SHEET")
    CONFIG_RLS_SHEET = os.getenv("PBI_RLS_SHEET")
    
    # Policy mapping
    POLICY_MAPPING = {
        "BROWSER": {"Name": "Browser", "Description": os.getenv("BROWSER")},
        "CONTENT_MANAGER": {"Name": "Content Manager", "Description": os.getenv("CONTENT_MANAGER")},
        "MY_REPORTS": {"Name": "My Reports", "Description": os.getenv("MY_REPORTS")},
        "PUBLISHER": {"Name": "Publisher", "Description": os.getenv("PUBLISHER")},
        "REPORT_BUILDER": {"Name": "Report Builder", "Description": os.getenv("REPORT_BUILDER")}
    } 