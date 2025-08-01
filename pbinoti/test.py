from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
import re
import time
import smtplib 
import os
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from datetime import datetime
import schedule
from email.mime.image import MIMEImage
from PIL import Image
import io
import pandas as pd
import oracledb


conn = oracledb.connect(
    user="LDZ"
    , password="TtDlLp@2024"
    , dsn="landingzone-scan.lpbank.com.vn:1521/ldzdb"
)


df = pd.read_sql("SELECT * FROM STG.PAR_PBI_EMAIL_CONFIG",conn)
print(df.head())
conn.close()