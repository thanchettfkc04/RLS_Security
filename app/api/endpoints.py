from fastapi import APIRouter, Request, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, JSONResponse
from app.models.schemas import (
    ProcessRequest, ProcessResponse, LoginRequest, LoginResponse, UploadResponse,
    EmailConfigRequest, EmailConfigResponse, ReportConfigRequest, 
    ReportConfigResponse, ReportsListResponse, EmailSendResponse, 
    ExecutionHistoryResponse
)
from app.core.powerbi_service import PowerBIService
from app.core.email_service import email_service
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
        return LoginResponse(
            success=True,
            message="Login successful!"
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
        
        results = powerbi_service.process_reports(request.mode)
        
        # Count successes and failures
        success_count = sum(1 for r in results if r['status'] == 'success')
        error_count = sum(1 for r in results if r['status'] == 'error')
        
        message = f"Processed {len(results)} reports. Success: {success_count}, Errors: {error_count}"
        
        return ProcessResponse(
            success=error_count == 0,
            message=message,
            details=results
        )
        
    except Exception as e:
        logger.error(f"Error processing reports: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@router.get("/api/status")
async def get_status():
    """Get application status"""
    try:
        # Test login to check if service is working
        powerbi_service.check_login()
        return {
            "status": "healthy",
            "message": "Power BI service is accessible",
            "config_loaded": powerbi_service.df_security is not None and powerbi_service.df_rls is not None
        }
    except Exception as e:
        return {
            "status": "unhealthy",
            "message": f"Service error: {str(e)}",
            "config_loaded": powerbi_service.df_security is not None and powerbi_service.df_rls is not None
        }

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