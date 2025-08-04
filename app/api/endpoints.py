from fastapi import APIRouter, Request, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, JSONResponse
from app.models.schemas import (
    ProcessRequest, ProcessResponse, LoginRequest, LoginResponse, UploadResponse,
    EmailConfigRequest, EmailConfigResponse, ReportConfigRequest, 
    ReportConfigResponse, ReportsListResponse, EmailSendResponse, 
    ExecutionHistoryResponse, SessionRestoreRequest
)
from app.core.powerbi_service import PowerBIService
from app.core.email_service import email_service
from app.core.logger import webapp_logger
from app.core.session_manager import session_manager
from app.core.processing_history import processing_history
from typing import Optional
import logging
import shutil
import os

logger = logging.getLogger(__name__)
router = APIRouter()

# Initialize Power BI service
powerbi_service = PowerBIService()

@router.get("/", response_class=HTMLResponse)
async def index(request: Request):
    """Serve the main HTML page"""
    return request.app.state.templates.TemplateResponse("index.html", {"request": request})

@router.post("/api/login", response_model=LoginResponse)
async def login(request: LoginRequest):
    """Test login to Power BI Report Server with provided credentials"""
    try:
        # Test login with provided credentials
        powerbi_service.check_login_with_credentials(
            server_url=request.server_url,
            username=request.username,
            password=request.password
        )
        
        # Get session info
        session_info = powerbi_service.get_current_session_info()
        
        return LoginResponse(
            success=True,
            message="Login successful!",
            session_id=powerbi_service.current_session_id,
            session_info=session_info
        )
    except Exception as e:
        logger.error(f"Login failed: {e}")
        raise HTTPException(status_code=401, detail=str(e))

@router.post("/api/process", response_model=ProcessResponse)
async def process_reports(request: ProcessRequest):
    """Process reports based on mode (security or rls)"""
    try:
        if request.mode not in ['security', 'rls']:
            raise HTTPException(status_code=400, detail="Mode must be 'security' or 'rls'")
        
        # Get current user from session
        user = "unknown"
        if powerbi_service.is_logged_in():
            session_info = powerbi_service.get_current_session_info()
            if session_info:
                user = session_info.get('user', 'unknown')
        
        # Process reports with history tracking
        result = powerbi_service.process_reports(request.mode, user)
        
        message = f"Processed {result['total_count']} reports. Success: {result['success_count']}, Errors: {result['error_count']}"
        
        return ProcessResponse(
            success=result['error_count'] == 0,
            message=message,
            details=result['results'],
            record_id=result['record_id'],
            processing_log=result['processing_log']
        )
        
    except Exception as e:
        logger.error(f"Error processing reports: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/status")
async def get_status():
    """Get application status"""
    status_info = {
        "status": "unknown",
        "message": "",
        "config_loaded": False,
        "powerbi_service": "unknown",
        "config_file_exists": False,
        "details": {}
    }
    
    try:
        # Check if config files exist
        config_file_exists = os.path.exists(powerbi_service.config.CONFIG_FILE)
        status_info["config_file_exists"] = config_file_exists
        
        # Check if Excel data is loaded
        security_loaded = powerbi_service.df_security is not None
        rls_loaded = powerbi_service.df_rls is not None
        status_info["config_loaded"] = security_loaded and rls_loaded
        
        if security_loaded and rls_loaded:
            status_info["details"]["security_records"] = len(powerbi_service.df_security)
            status_info["details"]["rls_records"] = len(powerbi_service.df_rls)
        
        # Test Power BI service connection
        try:
            powerbi_service.check_login()
            status_info["powerbi_service"] = "healthy"
            status_info["details"]["powerbi_message"] = "Power BI service is accessible"
        except Exception as e:
            status_info["powerbi_service"] = "unhealthy"
            status_info["details"]["powerbi_error"] = str(e)
        
        # Determine overall status
        if status_info["powerbi_service"] == "healthy" and status_info["config_loaded"]:
            status_info["status"] = "healthy"
            status_info["message"] = "All systems operational"
        elif status_info["powerbi_service"] == "healthy" and not status_info["config_loaded"]:
            status_info["status"] = "warning"
            status_info["message"] = "Power BI service OK, but configuration not loaded"
        elif status_info["powerbi_service"] == "unhealthy" and status_info["config_loaded"]:
            status_info["status"] = "unhealthy"
            status_info["message"] = "Power BI service unavailable, but configuration loaded"
        else:
            status_info["status"] = "unhealthy"
            status_info["message"] = "Multiple issues detected"
            
    except Exception as e:
        status_info["status"] = "error"
        status_info["message"] = f"System error: {str(e)}"
        status_info["details"]["system_error"] = str(e)
    
    return status_info

@router.get("/api/config")
async def get_config_info():
    """Get configuration information (without sensitive data)"""
    try:
        return {
            "report_server_url": powerbi_service.config.REPORT_SERVER_URL,
            "username": powerbi_service.config.USERNAME,
            "config_file": powerbi_service.config.CONFIG_FILE,
            "security_sheet": powerbi_service.config.CONFIG_SECURITY_SHEET,
            "rls_sheet": powerbi_service.config.CONFIG_RLS_SHEET,
            "security_records": len(powerbi_service.df_security) if powerbi_service.df_security is not None else 0,
            "rls_records": len(powerbi_service.df_rls) if powerbi_service.df_rls is not None else 0
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/upload", response_model=UploadResponse)
async def upload_config_file(file: UploadFile = File(...)):
    """Upload PBI_CONFIG.xlsx file"""
    try:
        # Check if file is Excel
        if not file.filename.endswith(('.xlsx', '.xls')):
            raise HTTPException(status_code=400, detail="Only Excel files (.xlsx, .xls) are allowed")
        
        # Save file to the config directory
        config_file_path = powerbi_service.config.CONFIG_FILE
        config_dir = os.path.dirname(config_file_path)
        
        # Create directory if it doesn't exist
        os.makedirs(config_dir, exist_ok=True)
        
        # Save uploaded file
        with open(config_file_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
        
        # Get file size
        file_size = os.path.getsize(config_file_path)
        
        # Get current session info for user tracking
        current_user = "web_interface"
        if powerbi_service.current_session_id:
            session_info = session_manager.get_session_info(powerbi_service.current_session_id)
            if session_info:
                current_user = session_info.get('user', 'web_interface')
                # Update session with uploaded file info
                session_manager.update_uploaded_file(
                    powerbi_service.current_session_id,
                    file.filename,
                    current_user
                )
        
        # Log file upload
        webapp_logger.log_file_upload(
            filename=file.filename,
            file_size=file_size,
            user=current_user,
            status="success",
            details=f"Config file uploaded and reloaded"
        )
        
        # Reload configuration
        powerbi_service.load_config()
        
        return UploadResponse(
            success=True,
            message=f"File {file.filename} uploaded successfully and configuration reloaded",
            filename=file.filename,
            security_records=len(powerbi_service.df_security) if powerbi_service.df_security is not None else 0,
            rls_records=len(powerbi_service.df_rls) if powerbi_service.df_rls is not None else 0
        )
        
    except Exception as e:
        logger.error(f"File upload failed: {e}")
        webapp_logger.log_file_upload(
            filename=file.filename if file else "unknown",
            file_size=0,
            user="web_interface",
            status="failed",
            details=str(e)
        )
        raise HTTPException(status_code=500, detail=str(e))

# ===== AUTO EMAIL ENDPOINTS =====

@router.post("/api/email/test", response_model=EmailConfigResponse)
async def test_email_config(request: EmailConfigRequest):
    """Test email configuration"""
    try:
        success = email_service.test_email_connection(
            request.smtp_server,
            request.smtp_port,
            request.smtp_user,
            request.smtp_password
        )
        
        if success:
            return EmailConfigResponse(
                success=True,
                message="Email configuration test successful!"
            )
        else:
            raise HTTPException(status_code=400, detail="Email configuration test failed")
            
    except Exception as e:
        logger.error(f"Email config test failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/email/config", response_model=EmailConfigResponse)
async def save_email_config(request: EmailConfigRequest):
    """Save email configuration"""
    try:
        success = email_service.save_email_config(
            request.smtp_server,
            request.smtp_port,
            request.smtp_user,
            request.smtp_password
        )
        
        if success:
            return EmailConfigResponse(
                success=True,
                message="Email configuration saved successfully!"
            )
        else:
            raise HTTPException(status_code=500, detail="Failed to save email configuration")
            
    except Exception as e:
        logger.error(f"Save email config failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/email/reports", response_model=ReportsListResponse)
async def get_reports_config():
    """Get all reports configuration"""
    try:
        reports = email_service.get_reports_config()
        return ReportsListResponse(
            success=True,
            reports=reports
        )
    except Exception as e:
        logger.error(f"Get reports config failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/email/reports", response_model=ReportConfigResponse)
async def add_report_config(request: ReportConfigRequest):
    """Add new report configuration"""
    try:
        report_data = request.dict()
        success = email_service.add_report_config(report_data)
        
        if success:
            return ReportConfigResponse(
                success=True,
                message="Report configuration added successfully!",
                report_code=request.report_code
            )
        else:
            raise HTTPException(status_code=400, detail="Report code already exists")
            
    except Exception as e:
        logger.error(f"Add report config failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.put("/api/email/reports/{report_code}", response_model=ReportConfigResponse)
async def update_report_config(report_code: str, request: ReportConfigRequest):
    """Update existing report configuration"""
    try:
        report_data = request.dict()
        success = email_service.update_report_config(report_code, report_data)
        
        if success:
            return ReportConfigResponse(
                success=True,
                message="Report configuration updated successfully!",
                report_code=report_code
            )
        else:
            raise HTTPException(status_code=404, detail="Report not found")
            
    except Exception as e:
        logger.error(f"Update report config failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.delete("/api/email/reports/{report_code}", response_model=ReportConfigResponse)
async def delete_report_config(report_code: str):
    """Delete report configuration"""
    try:
        success = email_service.delete_report_config(report_code)
        
        if success:
            return ReportConfigResponse(
                success=True,
                message="Report configuration deleted successfully!",
                report_code=report_code
            )
        else:
            raise HTTPException(status_code=404, detail="Report not found")
            
    except Exception as e:
        logger.error(f"Delete report config failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/email/send-all", response_model=EmailSendResponse)
async def send_all_reports():
    """Send emails for all active reports"""
    try:
        result = email_service.send_all_active_reports()
        return EmailSendResponse(
            success=result["success"],
            message=result["message"],
            sent_count=result["sent_count"],
            failed_count=result["failed_count"]
        )
    except Exception as e:
        logger.error(f"Send all reports failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/email/test-send", response_model=EmailConfigResponse)
async def send_test_email():
    """Send test email"""
    try:
        success = email_service.send_test_email()
        
        if success:
            return EmailConfigResponse(
                success=True,
                message="Test email sent successfully!"
            )
        else:
            raise HTTPException(status_code=500, detail="Failed to send test email")
            
    except Exception as e:
        logger.error(f"Send test email failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/email/history", response_model=ExecutionHistoryResponse)
async def get_execution_history():
    """Get execution history"""
    try:
        history = email_service.get_execution_history()
        return ExecutionHistoryResponse(
            success=True,
            history=history
        )
    except Exception as e:
        logger.error(f"Get execution history failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

# ===== LOGGING ENDPOINTS =====

@router.get("/api/logs/files")
async def get_log_files():
    """Get list of available log files"""
    try:
        log_files = webapp_logger.get_log_files()
        return {
            "success": True,
            "log_files": log_files
        }
    except Exception as e:
        logger.error(f"Error getting log files: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/logs/content/{filename}")
async def get_log_content(filename: str, lines: int = 100):
    """Get content of a specific log file"""
    try:
        # Validate filename to prevent directory traversal
        if not filename.endswith('.log') or '/' in filename or '\\' in filename:
            raise HTTPException(status_code=400, detail="Invalid filename")
        
        content = webapp_logger.get_log_content(filename, lines)
        return {
            "success": True,
            "filename": filename,
            "lines": lines,
            "content": content
        }
    except Exception as e:
        logger.error(f"Error getting log content: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/logs/activity")
async def get_activity_logs(lines: int = 100):
    """Get recent activity logs"""
    try:
        content = webapp_logger.get_log_content('activity.log', lines)
        return {
            "success": True,
            "filename": "activity.log",
            "lines": lines,
            "content": content
        }
    except Exception as e:
        logger.error(f"Error getting activity logs: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/logs/errors")
async def get_error_logs(lines: int = 100):
    """Get recent error logs"""
    try:
        content = webapp_logger.get_log_content('errors.log', lines)
        return {
            "success": True,
            "filename": "errors.log",
            "lines": lines,
            "content": content
        }
    except Exception as e:
        logger.error(f"Error getting error logs: {e}")
        raise HTTPException(status_code=500, detail=str(e))

# ===== SESSION MANAGEMENT ENDPOINTS =====

@router.post("/api/session/restore")
async def restore_session(request: SessionRestoreRequest):
    """Restore session from session ID"""
    try:
        success = powerbi_service.restore_session(request.session_id)
        if success:
            session_info = powerbi_service.get_current_session_info()
            return {
                "success": True,
                "message": "Session restored successfully",
                "session_info": session_info,
                "session_id": request.session_id
            }
        else:
            raise HTTPException(status_code=401, detail="Invalid or expired session")
    except Exception as e:
        logger.error(f"Session restore failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/api/session/logout")
async def logout():
    """Logout current session"""
    try:
        powerbi_service.logout()
        return {
            "success": True,
            "message": "Logged out successfully"
        }
    except Exception as e:
        logger.error(f"Logout failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/session/current")
async def get_current_session():
    """Get current session information"""
    try:
        if powerbi_service.current_session_id:
            session_info = session_manager.get_session_info(powerbi_service.current_session_id)
            if session_info:
                return {
                    "success": True,
                    "session_info": session_info,
                    "session_id": powerbi_service.current_session_id
                }
        
        return {
            "success": False,
            "message": "No active session"
        }
    except Exception as e:
        logger.error(f"Get current session failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

# ===== PROCESSING HISTORY ENDPOINTS =====

@router.get("/api/processing/history")
async def get_processing_history(mode: Optional[str] = None, limit: int = 50):
    """Get processing history"""
    try:
        if mode:
            history = processing_history.get_history_by_mode(mode)
        else:
            history = processing_history.get_recent_history(limit)
        
        return {
            "success": True,
            "history": history,
            "total_count": len(history)
        }
    except Exception as e:
        logger.error(f"Get processing history failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/processing/history/{record_id}")
async def get_processing_record(record_id: str):
    """Get specific processing record"""
    try:
        record = processing_history.get_record_by_id(record_id)
        if record:
            return {
                "success": True,
                "record": record
            }
        else:
            raise HTTPException(status_code=404, detail="Record not found")
    except Exception as e:
        logger.error(f"Get processing record failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.delete("/api/processing/history/{record_id}")
async def delete_processing_record(record_id: str):
    """Delete processing record"""
    try:
        success = processing_history.delete_record(record_id)
        if success:
            return {
                "success": True,
                "message": "Record deleted successfully"
            }
        else:
            raise HTTPException(status_code=404, detail="Record not found")
    except Exception as e:
        logger.error(f"Delete processing record failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.delete("/api/processing/history")
async def clear_processing_history(mode: Optional[str] = None):
    """Clear processing history"""
    try:
        processing_history.clear_history(mode)
        return {
            "success": True,
            "message": f"History cleared successfully" + (f" for mode: {mode}" if mode else "")
        }
    except Exception as e:
        logger.error(f"Clear processing history failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/processing/statistics")
async def get_processing_statistics():
    """Get processing statistics"""
    try:
        stats = processing_history.get_statistics()
        return {
            "success": True,
            "statistics": stats
        }
    except Exception as e:
        logger.error(f"Get processing statistics failed: {e}")
        raise HTTPException(status_code=500, detail=str(e))



 