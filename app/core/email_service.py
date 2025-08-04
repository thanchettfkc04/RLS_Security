import smtplib
import logging
import os
import json
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email import encoders
from typing import List, Dict, Optional
import pandas as pd

logger = logging.getLogger(__name__)

class EmailService:
    def __init__(self):
        # Use absolute paths for better Linux compatibility
        base_dir = os.path.dirname(os.path.dirname(os.path.dirname(__file__)))
        self.config_file = os.path.join(base_dir, "email_config.json")
        self.reports_file = os.path.join(base_dir, "email_reports.json")
        self.history_file = os.path.join(base_dir, "email_history.json")
        self.screenshot_dir = os.path.join(base_dir, "screenshots")
        
        # Create directories if they don't exist
        os.makedirs(self.screenshot_dir, exist_ok=True)
        
        # Load configurations
        self.email_config = self._load_email_config()
        self.reports_config = self._load_reports_config()
        self.execution_history = self._load_execution_history()
    
    def _load_email_config(self) -> Dict:
        """Load email configuration from file"""
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r') as f:
                    return json.load(f)
        except Exception as e:
            logger.error(f"Error loading email config: {e}")
        return {}
    
    def _save_email_config(self, config: Dict) -> bool:
        """Save email configuration to file"""
        try:
            with open(self.config_file, 'w') as f:
                json.dump(config, f, indent=2)
            return True
        except Exception as e:
            logger.error(f"Error saving email config: {e}")
            return False
    
    def _load_reports_config(self) -> List[Dict]:
        """Load reports configuration from file"""
        try:
            if os.path.exists(self.reports_file):
                with open(self.reports_file, 'r') as f:
                    return json.load(f)
        except Exception as e:
            logger.error(f"Error loading reports config: {e}")
        return []
    
    def _save_reports_config(self, reports: List[Dict]) -> bool:
        """Save reports configuration to file"""
        try:
            with open(self.reports_file, 'w') as f:
                json.dump(reports, f, indent=2)
            return True
        except Exception as e:
            logger.error(f"Error saving reports config: {e}")
            return False
    
    def _load_execution_history(self) -> List[Dict]:
        """Load execution history from file"""
        try:
            if os.path.exists(self.history_file):
                with open(self.history_file, 'r') as f:
                    return json.load(f)
        except Exception as e:
            logger.error(f"Error loading execution history: {e}")
        return []
    
    def _save_execution_history(self, history: List[Dict]) -> bool:
        """Save execution history to file"""
        try:
            with open(self.history_file, 'w') as f:
                json.dump(history, f, indent=2)
            return True
        except Exception as e:
            logger.error(f"Error saving execution history: {e}")
            return False
    
    def _add_execution_record(self, report_code: str, status: str, message: str):
        """Add execution record to history"""
        record = {
            "timestamp": datetime.now().isoformat(),
            "report_code": report_code,
            "status": status,
            "message": message
        }
        self.execution_history.insert(0, record)  # Add to beginning
        
        # Keep only last 100 records
        if len(self.execution_history) > 100:
            self.execution_history = self.execution_history[:100]
        
        self._save_execution_history(self.execution_history)
    
    def test_email_connection(self, smtp_server: str, smtp_port: int, 
                            smtp_user: str, smtp_password: str) -> bool:
        """Test SMTP connection"""
        try:
            with smtplib.SMTP(smtp_server, smtp_port) as server:
                server.starttls()
                server.login(smtp_user, smtp_password)
            return True
        except Exception as e:
            logger.error(f"SMTP connection test failed: {e}")
            return False
    
    def save_email_config(self, smtp_server: str, smtp_port: int, 
                         smtp_user: str, smtp_password: str) -> bool:
        """Save email configuration"""
        config = {
            "smtp_server": smtp_server,
            "smtp_port": smtp_port,
            "smtp_user": smtp_user,
            "smtp_password": smtp_password
        }
        
        if self._save_email_config(config):
            self.email_config = config
            return True
        return False
    
    def get_email_config(self) -> Dict:
        """Get current email configuration"""
        return self.email_config.copy()
    
    def add_report_config(self, report_data: Dict) -> bool:
        """Add new report configuration"""
        # Check if report code already exists
        existing_codes = [r.get('report_code') for r in self.reports_config]
        if report_data['report_code'] in existing_codes:
            return False
        
        # Add timestamp
        report_data['created_at'] = datetime.now().isoformat()
        report_data['last_run'] = None
        
        self.reports_config.append(report_data)
        return self._save_reports_config(self.reports_config)
    
    def get_reports_config(self) -> List[Dict]:
        """Get all reports configuration"""
        return self.reports_config.copy()
    
    def update_report_config(self, report_code: str, report_data: Dict) -> bool:
        """Update existing report configuration"""
        for i, report in enumerate(self.reports_config):
            if report.get('report_code') == report_code:
                # Preserve created_at and last_run
                report_data['created_at'] = report.get('created_at')
                report_data['last_run'] = report.get('last_run')
                
                self.reports_config[i] = report_data
                return self._save_reports_config(self.reports_config)
        return False
    
    def delete_report_config(self, report_code: str) -> bool:
        """Delete report configuration"""
        self.reports_config = [r for r in self.reports_config 
                              if r.get('report_code') != report_code]
        return self._save_reports_config(self.reports_config)
    
    def get_execution_history(self) -> List[Dict]:
        """Get execution history"""
        return self.execution_history.copy()
    
    def send_test_email(self) -> bool:
        """Send test email"""
        if not self.email_config:
            return False
        
        try:
            msg = MIMEMultipart("related")
            msg["From"] = self.email_config['smtp_user']
            msg["To"] = self.email_config['smtp_user']  # Send to self
            msg["Subject"] = "PBI Auto Email - Test Message"
            
            html = """
            <html>
            <body>
                <h2>PBI Auto Email Test</h2>
                <p>This is a test email from the PBI Auto Email system.</p>
                <p>If you received this email, the email configuration is working correctly.</p>
                <hr>
                <p><strong>Trân trọng!</strong></p>
                <p style="color: #a52a2a; font-weight: bold;">PHÒNG DỮ LIỆU VÀ PHÂN TÍCH</p>
            </body>
            </html>
            """
            
            msg_alternative = MIMEMultipart("alternative")
            msg.attach(msg_alternative)
            msg_alternative.attach(MIMEText(html, "html"))
            
            with smtplib.SMTP(self.email_config['smtp_server'], 
                            self.email_config['smtp_port']) as server:
                server.starttls()
                server.login(self.email_config['smtp_user'], 
                           self.email_config['smtp_password'])
                server.sendmail(self.email_config['smtp_user'], 
                              [self.email_config['smtp_user']], 
                              msg.as_string())
            
            self._add_execution_record("TEST", "success", "Test email sent successfully")
            return True
            
        except Exception as e:
            logger.error(f"Test email failed: {e}")
            self._add_execution_record("TEST", "error", f"Test email failed: {str(e)}")
            return False
    
    def send_report_email(self, report_config: Dict) -> bool:
        """Send email for a specific report"""
        if not self.email_config:
            return False
        
        try:
            # For now, we'll create a placeholder screenshot
            # In a real implementation, this would use Selenium to capture the report
            screenshot_path = self._create_placeholder_screenshot(report_config['report_code'])
            
            msg = MIMEMultipart("related")
            msg["From"] = self.email_config['smtp_user']
            msg["To"] = report_config['email']
            msg["Subject"] = f"{report_config['subject']} NGÀY - {datetime.now().strftime('%Y-%m-%d')}"
            
            # Add filter information to body if available
            body_html = report_config['body_mail']
            if report_config.get('report_filter'):
                body_html += f"\n Điều kiện lọc sử dụng cho báo cáo là: {report_config['report_filter']}"
            
            html = f"""
            <html>
            <body>
                <p>{body_html}</p>
                <img src="cid:powerbi_image" style="max-width:100%;">
                <hr>
                <p><strong>Trân trọng!</strong></p>
                <p style="color: #a52a2a; font-weight: bold;">PHÒNG DỮ LIỆU VÀ PHÂN TÍCH</p>
                <p>
                    <strong>T:</strong> 024 62 668 668 (ext: 63931) |
                    <strong>E:</strong> <a href="mailto:p.dlpt@lpbank.com.vn">p.dlpt@lpbank.com.vn</a><br>
                    <strong>W:</strong> <a href="https://www.lpbank.com.vn" target="_blank">www.lpbank.com.vn</a> |
                    <strong>A:</strong> LPB Tower, 210 Trần Quang Khải, Hoàn Kiếm, Hà Nội
                </p>
            </body>
            </html>
            """
            
            msg_alternative = MIMEMultipart("alternative")
            msg.attach(msg_alternative)
            msg_alternative.attach(MIMEText(html, "html"))
            
            # Attach screenshot
            if os.path.exists(screenshot_path):
                with open(screenshot_path, "rb") as img_file:
                    img = MIMEImage(img_file.read())
                    img.add_header("Content-ID", "<powerbi_image>")
                    img.add_header("Content-Disposition", "inline", 
                                 filename="powerbi_screenshot.png")
                    msg.attach(img)
            
            # Send email
            with smtplib.SMTP(self.email_config['smtp_server'], 
                            self.email_config['smtp_port']) as server:
                server.starttls()
                server.login(self.email_config['smtp_user'], 
                           self.email_config['smtp_password'])
                server.sendmail(self.email_config['smtp_user'], 
                              [report_config['email']], 
                              msg.as_string())
            
            # Update last run time
            self._update_last_run(report_config['report_code'])
            
            self._add_execution_record(report_config['report_code'], "success", 
                                     f"Email sent to {report_config['email']}")
            return True
            
        except Exception as e:
            logger.error(f"Failed to send email for report {report_config['report_code']}: {e}")
            self._add_execution_record(report_config['report_code'], "error", 
                                     f"Email failed: {str(e)}")
            return False
    
    def _create_placeholder_screenshot(self, report_code: str) -> str:
        """Create a placeholder screenshot for testing"""
        # Create report directory
        report_dir = os.path.join(self.screenshot_dir, report_code)
        os.makedirs(report_dir, exist_ok=True)
        
        # Create a simple placeholder image using PIL
        try:
            from PIL import Image, ImageDraw, ImageFont
            
            # Create a simple image
            img = Image.new('RGB', (800, 600), color='white')
            draw = ImageDraw.Draw(img)
            
            # Add text
            text = f"Power BI Report\n{report_code}\n\nScreenshot Placeholder\n\nThis is a placeholder image for testing purposes.\nIn production, this would be an actual screenshot\nof the Power BI report."
            
            # Try to use a default font, fallback to basic if not available
            try:
                font = ImageFont.truetype("arial.ttf", 20)
            except:
                font = ImageFont.load_default()
            
            # Calculate text position (center)
            bbox = draw.textbbox((0, 0), text, font=font)
            text_width = bbox[2] - bbox[0]
            text_height = bbox[3] - bbox[1]
            x = (800 - text_width) // 2
            y = (600 - text_height) // 2
            
            # Draw text
            draw.text((x, y), text, fill='black', font=font)
            
            # Save image
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"screenshot_{timestamp}.png"
            filepath = os.path.join(report_dir, filename)
            img.save(filepath)
            
            return filepath
            
        except ImportError:
            # If PIL is not available, create a text file instead
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"screenshot_{timestamp}.txt"
            filepath = os.path.join(report_dir, filename)
            
            with open(filepath, 'w') as f:
                f.write(f"Power BI Report Screenshot Placeholder\n")
                f.write(f"Report Code: {report_code}\n")
                f.write(f"Generated: {datetime.now().isoformat()}\n")
                f.write(f"This is a placeholder for the actual screenshot.\n")
            
            return filepath
    
    def _update_last_run(self, report_code: str):
        """Update last run time for a report"""
        for report in self.reports_config:
            if report.get('report_code') == report_code:
                report['last_run'] = datetime.now().isoformat()
                break
        self._save_reports_config(self.reports_config)
    
    def send_all_active_reports(self) -> Dict:
        """Send emails for all active reports"""
        if not self.email_config:
            return {"success": False, "message": "Email configuration not set", 
                   "sent_count": 0, "failed_count": 0}
        
        active_reports = [r for r in self.reports_config if r.get('status') == 1]
        
        if not active_reports:
            return {"success": True, "message": "No active reports found", 
                   "sent_count": 0, "failed_count": 0}
        
        sent_count = 0
        failed_count = 0
        
        for report in active_reports:
            if self.send_report_email(report):
                sent_count += 1
            else:
                failed_count += 1
        
        message = f"Sent {sent_count} emails, {failed_count} failed"
        return {"success": True, "message": message, 
               "sent_count": sent_count, "failed_count": failed_count}

# Global email service instance
email_service = EmailService() 