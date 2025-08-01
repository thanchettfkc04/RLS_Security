import pandas as pd
import shutil
import os
from dotenv import load_dotenv
import logging
from datetime import datetime, timedelta, time
import oracledb
import pandas as pd

logger = logging.getLogger(__name__)

class ConfigManager:
    def __init__(self, env_path):
        load_dotenv(env_path)
        self.report_server_url = os.getenv("PBI_URL")
        self.username = os.getenv("PBI_USER")
        self.password = os.getenv("PBI_PWD")
        self.config_email_sheet = os.getenv("PBI_EMAIL_SHEET")
        self.frame_crop = os.getenv("PBI_FRAME_CROP")
        self.config_file = os.getenv("PBI_CONFIG")
        self.temp_file = os.getenv("PBI_CONFIG_TEMP") # Fixed temp file name
        self.smtp_server = os.getenv("SMTP_SERVER")
        self.smtp_port = os.getenv("SMTP_PORT")
        self.smtp_user = os.getenv("SMTP_USER")
        self.db_user = os.getenv("LDZ_USER")
        self.db_password = os.getenv("LDZ_PASSWORD")
        self.db_dsn = os.getenv("LDZ_DSN")
        self.df_recipient = None
        self.load_config_data()

    def _get_db_connection(self):
        """Config and return the connection"""
        try:
            conn = oracledb.connect(
            user=self.db_user
            , password= self.db_password
            , dsn=self.db_dsn
            )
            return conn
        except oracledb.Error as e:
            logger.critical(f"Can not connect to Oracle Database Landingzone: {e}")
            raise

    def load_config_data(self):
        conn = None
        try:
            conn = self._get_db_connection()

            self.df_recipient = pd.read_sql("SELECT * FROM STG.PAR_PBI_EMAIL_CONFIG",conn)
            logger.info("Loaded config from Oracle Database Landingzone.")

            if "RUN_TIME_CONFIG" in self.df_recipient.columns:
                self.df_recipient['RUN_TIME_CONFIG_OBJ']=pd.to_datetime(self.df_recipient["RUN_TIME_CONFIG"],format='%H:%M',errors='coerce').dt.time
            else:
                logger.warning("Column RUN_TIME_CONFIG does not exists. Skip filter time run!!!")
                self.df_recipient['RUN_TIME_CONFIG_OBJ']=None
            
            if "LAST_RUN" not in self.df_recipient.columns:
                self.df_recipient['LAST_RUN']=pd.NaT
            
            if "STATUS" in self.df_recipient.columns:
                self.df_recipient['STATUS'] = self.df_recipient['STATUS'].fillna(0).astype(int)
            else:
                self.df_recipient['STATUS'] = 0
        except Exception as e:
            logger.error(f"Error loading config data: {e}")
            self.df_recipient=pd.DataFrame()
        finally:
            try:
                conn.close()
            except Exception as e:
                logger.warning(f"Can not close connection cause: {e}")
        
    
    def config_data(self):
        if self.df_recipient is None or self.df_recipient.empty:
            self.load_config_data()
        if self.df_recipient.empty:
            logger.warning("No data found for run!!!")
            return []
        df_filtered = self.df_recipient.copy()
        df_filtered = df_filtered[df_filtered['STATUS']==1]

        #hungnv17 add logic run_time in 02/06/2025
        current_datetime = datetime.now()
        current_time_only = current_datetime.time()
        current_date_only = current_datetime.date()
        def should_run(row):
            run_time_config_obj = row.get('RUN_TIME_CONFIG_OBJ')
            last_run_dt = row.get('LAST_RUN')

            if run_time_config_obj is None:
                return False
            run_config_datetime_today = datetime.combine(current_date_only, run_time_config_obj)

            if current_time_only < run_time_config_obj:
                #Chưa tới giờ cấu hình
                return False
            
            if pd.isna(last_run_dt) or last_run_dt.date() != current_date_only:
                #Chưa chạy hôm nay
                return True
            
            if last_run_dt >= run_config_datetime_today:
                #Trong ngày đã chạy bằng tự động/cấu hình rồi, không chạy lại
                return False
            return True #Đã chạy trong cùng ngày nhưng có thể do test / trước giờ cấu hình, thì giờ chạy tự động

        df_filtered = df_filtered[df_filtered.apply(should_run, axis=1)]
        return df_filtered.to_dict("records")
    
    def update_last_run(self, report_code,  current_time:datetime):
        conn=None
        try:
            conn = oracledb.connect(
            user=self.db_user
            , password= self.db_password
            , dsn=self.db_dsn
            )
            cursor = conn.cursor()

            cursor.execute(
                "UPDATE STG.PAR_PBI_EMAIL_CONFIG SET LAST_RUN = :last_run WHERE REPORT_CODE = :report_code",
                last_run = current_time,
                report_code = report_code
            )
            conn.commit()
            logger.info(f"Updated last_run for report in Database Oracle: {report_code}")

            if self.df_recipient is not None and not self.df_recipient.empty:
                self.df_recipient.loc[self.df_recipient['REPORT_CODE'] == report_code, 'LAST_RUN'] = current_time
                logger.info(f"Updated last_run for report in DataFrame: {report_code}")
        except oracledb.Error as e:
            logger.error(f"Error when update last_run for report: {report_code}")
        finally:
            if conn:
                conn.close()
