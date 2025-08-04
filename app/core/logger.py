import logging
import os
from datetime import datetime
from logging.handlers import RotatingFileHandler
import json

class WebAppLogger:
    """Centralized logging system for RLS Security WebApp"""
    
    def __init__(self, log_dir="logs"):
        self.log_dir = log_dir
        self.setup_logging()
    
    def setup_logging(self):
        """Setup logging configuration"""
        # Create logs directory if it doesn't exist
        os.makedirs(self.log_dir, exist_ok=True)
        
        # Configure root logger
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S',
            handlers=[
                # Console handler
                logging.StreamHandler(),
                # File handler for general logs
                RotatingFileHandler(
                    os.path.join(self.log_dir, 'webapp.log'),
                    maxBytes=10*1024*1024,  # 10MB
                    backupCount=5,
                    encoding='utf-8'
                )
            ]
        )
        
        # Create specific loggers
        self.app_logger = logging.getLogger('webapp')
        self.powerbi_logger = logging.getLogger('powerbi')
        self.email_logger = logging.getLogger('email')
        self.security_logger = logging.getLogger('security')
        self.rls_logger = logging.getLogger('rls')
        self.upload_logger = logging.getLogger('upload')
        
        # Set levels for specific loggers
        for logger in [self.app_logger, self.powerbi_logger, self.email_logger, 
                      self.security_logger, self.rls_logger, self.upload_logger]:
            logger.setLevel(logging.INFO)
            
            # Add file handlers for each logger
            handler = RotatingFileHandler(
                os.path.join(self.log_dir, f'{logger.name}.log'),
                maxBytes=5*1024*1024,  # 5MB
                backupCount=3,
                encoding='utf-8'
            )
            handler.setFormatter(logging.Formatter(
                '%(asctime)s - %(levelname)s - %(message)s',
                datefmt='%Y-%m-%d %H:%M:%S'
            ))
            logger.addHandler(handler)
    
    def log_activity(self, activity_type: str, user: str, action: str, details: dict = None):
        """Log user activities"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'activity_type': activity_type,
            'user': user,
            'action': action,
            'details': details or {}
        }
        
        # Log to activity file
        activity_file = os.path.join(self.log_dir, 'activity.log')
        with open(activity_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        # Also log to console
        self.app_logger.info(f"ACTIVITY: {activity_type} - {user} - {action}")
    
    def log_security_operation(self, operation: str, report_name: str, user: str, 
                              permissions: dict, status: str, details: str = None):
        """Log security permission operations"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'operation': operation,
            'report_name': report_name,
            'user': user,
            'permissions': permissions,
            'status': status,
            'details': details
        }
        
        # Log to security file
        security_file = os.path.join(self.log_dir, 'security_operations.log')
        with open(security_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.security_logger.info(
            f"SECURITY: {operation} - Report: {report_name} - User: {user} - Status: {status}"
        )
    
    def log_rls_operation(self, operation: str, report_name: str, user: str, 
                         roles: list, status: str, details: str = None):
        """Log RLS operations"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'operation': operation,
            'report_name': report_name,
            'user': user,
            'roles': roles,
            'status': status,
            'details': details
        }
        
        # Log to RLS file
        rls_file = os.path.join(self.log_dir, 'rls_operations.log')
        with open(rls_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.rls_logger.info(
            f"RLS: {operation} - Report: {report_name} - User: {user} - Status: {status}"
        )
    
    def log_powerbi_connection(self, action: str, status: str, details: str = None):
        """Log Power BI connection attempts"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'action': action,
            'status': status,
            'details': details
        }
        
        # Log to Power BI file
        powerbi_file = os.path.join(self.log_dir, 'powerbi_connections.log')
        with open(powerbi_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.powerbi_logger.info(f"POWERBI: {action} - Status: {status}")
    
    def log_file_upload(self, filename: str, file_size: int, user: str, status: str, details: str = None):
        """Log file upload operations"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'filename': filename,
            'file_size': file_size,
            'user': user,
            'status': status,
            'details': details
        }
        
        # Log to upload file
        upload_file = os.path.join(self.log_dir, 'file_uploads.log')
        with open(upload_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.upload_logger.info(f"UPLOAD: {filename} - Size: {file_size} - User: {user} - Status: {status}")
    
    def log_email_operation(self, operation: str, recipient: str, subject: str, status: str, details: str = None):
        """Log email operations"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'operation': operation,
            'recipient': recipient,
            'subject': subject,
            'status': status,
            'details': details
        }
        
        # Log to email file
        email_file = os.path.join(self.log_dir, 'email_operations.log')
        with open(email_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.email_logger.info(f"EMAIL: {operation} - To: {recipient} - Subject: {subject} - Status: {status}")
    
    def log_error(self, error_type: str, error_message: str, stack_trace: str = None, context: dict = None):
        """Log errors with context"""
        log_entry = {
            'timestamp': datetime.now().isoformat(),
            'error_type': error_type,
            'error_message': error_message,
            'stack_trace': stack_trace,
            'context': context or {}
        }
        
        # Log to error file
        error_file = os.path.join(self.log_dir, 'errors.log')
        with open(error_file, 'a', encoding='utf-8') as f:
            f.write(json.dumps(log_entry, ensure_ascii=False) + '\n')
        
        self.app_logger.error(f"ERROR: {error_type} - {error_message}")
    
    def get_log_files(self):
        """Get list of available log files"""
        log_files = []
        if os.path.exists(self.log_dir):
            for file in os.listdir(self.log_dir):
                if file.endswith('.log'):
                    file_path = os.path.join(self.log_dir, file)
                    file_size = os.path.getsize(file_path)
                    modified_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                    log_files.append({
                        'filename': file,
                        'size': file_size,
                        'modified': modified_time.isoformat(),
                        'size_mb': round(file_size / (1024 * 1024), 2)
                    })
        return sorted(log_files, key=lambda x: x['modified'], reverse=True)
    
    def get_log_content(self, filename: str, lines: int = 100):
        """Get content of a specific log file"""
        file_path = os.path.join(self.log_dir, filename)
        if not os.path.exists(file_path):
            return []
        
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                content = f.readlines()
                return content[-lines:] if len(content) > lines else content
        except Exception as e:
            return [f"Error reading log file: {str(e)}"]

# Create global logger instance
webapp_logger = WebAppLogger() 