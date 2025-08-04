from pydantic import BaseModel
from typing import List, Optional, Dict, Any

class SecurityPermission(BaseModel):
    BROWSER: int
    CONTENT_MANAGER: int
    MY_REPORTS: int
    PUBLISHER: int
    REPORT_BUILDER: int

class SecurityUser(BaseModel):
    userid: str
    permission: SecurityPermission

class RLSUser(BaseModel):
    userid: str
    permission: List[str]

class ReportConfig(BaseModel):
    report_name: str
    path: str
    users: List[SecurityUser | RLSUser]

class ProcessRequest(BaseModel):
    mode: str  # 'security' or 'rls'

class ProcessResponse(BaseModel):
    success: bool
    message: str
    details: Optional[List[Dict[str, Any]]] = None
    record_id: Optional[str] = None
    processing_log: Optional[List[str]] = None

class LoginRequest(BaseModel):
    server_url: str
    username: str
    password: str

class LoginResponse(BaseModel):
    success: bool
    message: str
    session_id: Optional[str] = None
    session_info: Optional[Dict[str, Any]] = None

class UploadResponse(BaseModel):
    success: bool
    message: str
    filename: str
    security_records: int
    rls_records: int

# Email Configuration Schemas
class EmailConfigRequest(BaseModel):
    smtp_server: str
    smtp_port: int
    smtp_user: str
    smtp_password: str

class EmailConfigResponse(BaseModel):
    success: bool
    message: str

class ReportConfigRequest(BaseModel):
    report_code: str
    report_link: str
    email: str
    subject: str
    body_mail: str
    report_filter: str = ""
    slicer: int = 0
    width: int = 1200
    height: int = 800
    run_time_config: str = "09:00"
    status: int = 1

class ReportConfigResponse(BaseModel):
    success: bool
    message: str
    report_code: str

class ReportsListResponse(BaseModel):
    success: bool
    reports: list

class EmailSendResponse(BaseModel):
    success: bool
    message: str
    sent_count: int = 0
    failed_count: int = 0

class ExecutionHistoryResponse(BaseModel):
    success: bool
    history: list

class DashboardMetadata(BaseModel):
    id: str
    name: str
    path: str
    type: str
    created_date: str
    modified_date: str
    size: int
    created_by: str
    modified_by: str

class SessionRestoreRequest(BaseModel):
    session_id: str 