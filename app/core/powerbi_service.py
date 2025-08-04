import requests
import shutil
import json
import pandas as pd
from typing import Dict, List, Any
from requests_ntlm import HttpNtlmAuth
from app.config import Config
from app.models.schemas import DashboardMetadata
from app.core.logger import webapp_logger
from app.core.session_manager import session_manager
from app.core.processing_history import processing_history
import logging

logger = logging.getLogger(__name__)

class PowerBIService:
    def __init__(self):
        self.config = Config()
        self.df_security = None
        self.df_rls = None
        self.current_credentials = None  # Store current login credentials
        self.current_session_id = None  # Store current session ID
        self._load_config_excel()
    
    def _load_config_excel(self):
        """Load configuration from Excel file"""
        try:
            # Copy config file to temp
            shutil.copy(self.config.CONFIG_FILE, self.config.TEMP_FILE)
            
            with pd.ExcelFile(self.config.TEMP_FILE) as xls:
                # Define schemas for better data handling
                security_schema = {
                    "User": str,
                    "Report": str,
                    "Path": str,
                    "Browser": int,
                    "Content Manager": int,
                    "My Reports": int,
                    "Publisher": int,
                    "Report Builder": int
                }
                
                rls_schema = {
                    "User": str,        
                    "Report": str,     
                    "Path": str,        
                    "Role": str       
                }
                
                # Load security sheet with validation
                try:
                    self.df_security = pd.read_excel(
                        xls, 
                        sheet_name=self.config.CONFIG_SECURITY_SHEET,
                        dtype=security_schema
                    )
                    # Fill NaN values with 0 for numeric columns
                    numeric_columns = ["Browser", "Content Manager", "My Reports", "Publisher", "Report Builder"]
                    self.df_security[numeric_columns] = self.df_security[numeric_columns].fillna(0).astype(int)
                    logger.info(f"Security sheet loaded: {len(self.df_security)} records")
                except Exception as e:
                    logger.error(f"Error loading security sheet: {e}")
                    raise
                
                # Load RLS sheet with validation
                try:
                    self.df_rls = pd.read_excel(
                        xls, 
                        sheet_name=self.config.CONFIG_RLS_SHEET, 
                        usecols=rls_schema.keys(), 
                        dtype=rls_schema
                    )
                    # Fill NaN values in Role column
                    self.df_rls["Role"] = self.df_rls["Role"].fillna("")
                    logger.info(f"RLS sheet loaded: {len(self.df_rls)} records")
                except Exception as e:
                    logger.error(f"Error loading RLS sheet: {e}")
                    raise
                
            logger.info("Configuration Excel loaded successfully")
            
            # Validate data
            if len(self.df_security) == 0:
                logger.warning("Security sheet is empty")
            if len(self.df_rls) == 0:
                logger.warning("RLS sheet is empty")
                
        except Exception as e:
            logger.error(f"Error loading config Excel: {e}")
            raise

    def load_config(self):
        """Load configuration from Excel file (public method for reloading)"""
        self._load_config_excel()
    
    def check_login(self):
        """Check login to Power BI Report Server using config credentials"""
        return self.check_login_with_credentials(
            server_url=self.config.REPORT_SERVER_URL,
            username=self.config.USERNAME,
            password=self.config.PASSWORD
        )
    
    def check_login_with_credentials(self, server_url: str, username: str, password: str):
        """Check login to Power BI Report Server with provided credentials"""
        try:
            # Clean up URL - remove trailing slash if present
            server_url = server_url.rstrip('/')
            url = f"{server_url}/SystemResources"
            
            logger.info(f"Attempting login to: {url}")
            logger.info(f"Username: {username}")
            logger.info(f"Password length: {len(password) if password else 0}")
            
            # Log connection attempt
            webapp_logger.log_powerbi_connection(
                action="login_attempt",
                status="started",
                details=f"URL: {url}, Username: {username}"
            )
            
            # Test different authentication methods
            auth_methods = [
                ("NTLM", HttpNtlmAuth(username, password)),
                ("Basic", (username, password))
            ]
            
            for auth_name, auth in auth_methods:
                try:
                    logger.info(f"Trying {auth_name} authentication...")
                    
                    response = requests.get(
                        url,
                        auth=auth,
                        headers={
                            "Content-Type": "application/json",
                            "Accept": "application/json"
                        },
                        timeout=30,
                        verify=True  # Set to False if SSL certificate issues
                    )
                    
                    logger.info(f"{auth_name} response status: {response.status_code}")
                    logger.info(f"{auth_name} response headers: {dict(response.headers)}")
                    
                    if response.status_code == 200:
                        logger.info(f"Login successful with {auth_name} authentication!")
                        
                        # Log successful connection
                        webapp_logger.log_powerbi_connection(
                            action="login_success",
                            status="success",
                            details=f"Method: {auth_name}, Status: {response.status_code}"
                        )
                        
                        # Store credentials for future use
                        self.current_credentials = {
                            'server_url': server_url,
                            'username': username,
                            'password': password,
                            'auth_method': auth_name
                        }
                        
                        # Create session
                        session_id = session_manager.create_session(username, self.current_credentials)
                        self.current_session_id = session_id
                        
                        return True
                    elif response.status_code == 401:
                        logger.warning(f"{auth_name} authentication failed: Unauthorized")
                        continue
                    elif response.status_code == 403:
                        logger.warning(f"{auth_name} authentication failed: Forbidden")
                        continue
                    else:
                        logger.warning(f"{auth_name} authentication failed: {response.status_code} - {response.text[:200]}")
                        continue
                        
                except requests.exceptions.SSLError as e:
                    logger.error(f"SSL Error with {auth_name}: {e}")
                    webapp_logger.log_error(
                        error_type="ssl_error",
                        error_message=str(e),
                        context={"auth_method": auth_name, "url": url}
                    )
                    continue
                except requests.exceptions.ConnectionError as e:
                    logger.error(f"Connection Error with {auth_name}: {e}")
                    webapp_logger.log_error(
                        error_type="connection_error",
                        error_message=str(e),
                        context={"auth_method": auth_name, "url": url}
                    )
                    continue
                except requests.exceptions.Timeout as e:
                    logger.error(f"Timeout Error with {auth_name}: {e}")
                    webapp_logger.log_error(
                        error_type="timeout_error",
                        error_message=str(e),
                        context={"auth_method": auth_name, "url": url}
                    )
                    continue
                except Exception as e:
                    logger.error(f"Unexpected error with {auth_name}: {e}")
                    webapp_logger.log_error(
                        error_type="unexpected_error",
                        error_message=str(e),
                        context={"auth_method": auth_name, "url": url}
                    )
                    continue
            
            # If we get here, all authentication methods failed
            webapp_logger.log_powerbi_connection(
                action="login_failed",
                status="failed",
                details="All authentication methods failed"
            )
            raise Exception("All authentication methods failed. Please check credentials and network connectivity.")
            
        except Exception as e:
            logger.error(f"Login check failed: {e}")
            webapp_logger.log_error(
                error_type="login_error",
                error_message=str(e),
                context={"url": url, "username": username}
            )
            raise Exception(f"Login check failed: {str(e)}")
    
    def _get_auth_credentials(self):
        """Get current authentication credentials (from form or config)"""
        if self.current_credentials:
            return (
                self.current_credentials['server_url'],
                self.current_credentials['username'],
                self.current_credentials['password'],
                self.current_credentials.get('auth_method', 'NTLM')
            )
        else:
            return (
                self.config.REPORT_SERVER_URL,
                self.config.USERNAME,
                self.config.PASSWORD,
                'NTLM'
            )
    
    def restore_session(self, session_id: str) -> bool:
        """Restore session from session ID"""
        try:
            session = session_manager.get_session(session_id)
            if session:
                self.current_credentials = session['credentials']
                self.current_session_id = session_id
                logger.info(f"Session restored for user: {session['user']}")
                return True
            return False
        except Exception as e:
            logger.error(f"Error restoring session: {e}")
            return False
    
    def get_current_session_info(self) -> dict:
        """Get current session information"""
        if self.current_session_id:
            return session_manager.get_session_info(self.current_session_id)
        return None
    
    def logout(self):
        """Logout current session"""
        if self.current_session_id:
            session_manager.delete_session(self.current_session_id)
            self.current_credentials = None
            self.current_session_id = None
            logger.info("User logged out")
    
    def is_logged_in(self) -> bool:
        """Check if user is currently logged in"""
        return self.current_session_id is not None and self.current_credentials is not None
    
    def check_access(self, dashboard_path: str):
        """Check access permissions"""
        server_url, username, password, auth_method = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        
        # Choose authentication method
        if auth_method == 'Basic':
            auth = (username, password)
        else:
            auth = HttpNtlmAuth(username, password)
        
        response = requests.get(
            url,
            auth=auth,
            headers={"Content-Type": "application/json"}
        )
        
        if response.status_code == 200:
            logger.info("Access check: Success!")
            return True
        elif response.status_code == 401:
            raise Exception("Access check failed: Account not authenticated (Unauthorized).")
        elif response.status_code == 403:
            raise Exception("Access check failed: Account not authorized (Forbidden).")
        else:
            raise Exception(f"Access check failed: {response.status_code} - {response.text}")
    
    def get_dashboard_metadata(self, dashboard_path: str) -> DashboardMetadata:
        """Get dashboard metadata"""
        server_url, username, password, auth_method = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        
        # Choose authentication method
        if auth_method == 'Basic':
            auth = (username, password)
        else:
            auth = HttpNtlmAuth(username, password)
        
        response = requests.get(
            url,
            auth=auth,
            headers={"Content-Type": "application/json"}
        )
        
        if response.status_code == 200:
            metadata = response.json()
            return DashboardMetadata(
                id=metadata.get('Id'),
                name=metadata.get('Name'),
                path=metadata.get('Path'),
                type=metadata.get('Type'),
                created_date=metadata.get('CreatedDate'),
                modified_date=metadata.get('ModifiedDate'),
                size=metadata.get('Size'),
                created_by=metadata.get('CreatedBy'),
                modified_by=metadata.get('ModifiedBy')
            )
        else:
            raise Exception(f"Cannot get metadata: {response.status_code} - {response.text}")
    
    def get_item_id(self, dashboard_path: str) -> str:
        """Get ItemID of dashboard"""
        server_url, username, password, auth_method = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        
        # Choose authentication method
        if auth_method == 'Basic':
            auth = (username, password)
        else:
            auth = HttpNtlmAuth(username, password)
        
        response = requests.get(
            url,
            auth=auth,
            headers={"Content-Type": "application/json"}
        )
        
        if response.status_code == 200:
            item_data = response.json()
            return item_data["Id"]
        else:
            raise Exception(f"Cannot get ItemID: {response.status_code} - {response.text}")
    
    def config_data(self, mode: str):
        """Process configuration data based on mode"""
        report_dict = {}
        
        if mode == 'security':
            df = self.df_security
        elif mode == 'rls':
            df = self.df_rls
        else:
            raise ValueError("Mode must be 'security' or 'rls'")
        
        # Validate dataframe
        if df is None or len(df) == 0:
            logger.warning(f"No data found for mode: {mode}")
            return []
        
        for index, row in df.iterrows():
            try:
                # Handle NaN values
                report_name = str(row["Report"]) if pd.notna(row["Report"]) else ""
                user_id = str(row["User"]) if pd.notna(row["User"]) else ""
                path = str(row["Path"]) if pd.notna(row["Path"]) else ""
                
                if not report_name or not user_id:
                    logger.warning(f"Skipping row {index}: missing report name or user")
                    continue
                
                if report_name not in report_dict:
                    report_dict[report_name] = {
                        "report_name": report_name,
                        "path": path,
                        "users": []
                    }
                
                if mode == 'security':
                    user_data = {
                        "userid": user_id,
                        "permission": {
                            "BROWSER": int(row["Browser"]) if pd.notna(row["Browser"]) else 0,
                            "CONTENT_MANAGER": int(row["Content Manager"]) if pd.notna(row["Content Manager"]) else 0,
                            "MY_REPORTS": int(row["My Reports"]) if pd.notna(row["My Reports"]) else 0,
                            "PUBLISHER": int(row["Publisher"]) if pd.notna(row["Publisher"]) else 0,
                            "REPORT_BUILDER": int(row["Report Builder"]) if pd.notna(row["Report Builder"]) else 0,
                        }
                    }
                elif mode == 'rls':
                    role_str = str(row["Role"]) if pd.notna(row["Role"]) else ""
                    permissions = role_str.split("#") if role_str else []
                    user_data = {
                        "userid": user_id,
                        "permission": permissions
                    }
                
                report_dict[report_name]["users"].append(user_data)
                
            except Exception as e:
                logger.error(f"Error processing row {index}: {e}")
                continue
        
        result = list(report_dict.values())
        logger.info(f"Processed {len(result)} reports for mode: {mode}")
        return result
    
    def assign_permissions(self, item_id: str, report: dict):
        """Assign security permissions"""
        logs = []
        logs.append(f"Starting security assignment for report: {report['report_name']}")
        
        # Log security operation start
        webapp_logger.log_activity(
            activity_type="security_operation",
            user="system",
            action="start_security_assignment",
            details={"report_name": report['report_name'], "item_id": item_id}
        )
        
        server_url, username, password, auth_method = self._get_auth_credentials()
        url = f"{server_url}/PowerBIReports({item_id})/Policies"
        
        # Choose authentication method
        if auth_method == 'Basic':
            auth = (username, password)
        else:
            auth = HttpNtlmAuth(username, password)
        
        # Get current policies
        logs.append(f"Fetching current policies from: {url}")
        response = requests.get(url, auth=auth)
        if response.status_code != 200:
            error_msg = f"Cannot get current policies: {response.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        
        policies_full = response.json()
        policies_full.pop('@odata.context', None)
        policies = response.json().get('Policies', [])
        logs.append(f"Retrieved {len(policies)} existing policies")
        
        list_user = report['users']
        logs.append(f"Processing {len(list_user)} users for security permissions")
        
        for user in list_user:
            group_name = "LPB\\" + user['userid']
            user_policies = user['permission']
            policy_list = [
                {"Name": self.config.POLICY_MAPPING[key]["Name"], 
                 "Description": self.config.POLICY_MAPPING[key]["Description"]}
                for key, value in user_policies.items() if value == 1
            ]
            
            has_group_name = any(policy['GroupUserName'] == group_name for policy in policies)
            
            if not policy_list and has_group_name:
                logs.append(f"Removing Security permissions for user: {group_name}")
                # Log security removal
                webapp_logger.log_security_operation(
                    operation="remove_permissions",
                    report_name=report['report_name'],
                    user=user['userid'],
                    permissions={},
                    status="removing",
                    details="No permissions specified, removing user"
                )
                policies = [policy for policy in policies if policy['GroupUserName'] != group_name]
                continue
            
            if not policy_list:
                continue
            
            payload_new = {"GroupUserName": group_name, "Roles": policy_list}
            
            if has_group_name:
                for policy in policies:
                    if policy['GroupUserName'] == group_name:
                        old_policy = policy['Roles']
                        if old_policy != policy_list:
                            logs.append(f"Updating Security for user: {group_name}")
                            logs.append(f"  Old permissions: {len(old_policy)}")
                            logs.append(f"  New permissions: {len(policy_list)}")
                            policy['Roles'] = policy_list
                            
                            # Log security update
                            webapp_logger.log_security_operation(
                                operation="update_permissions",
                                report_name=report['report_name'],
                                user=user['userid'],
                                permissions=user_policies,
                                status="updating",
                                details=f"Old: {len(old_policy)}, New: {len(policy_list)}"
                            )
            else:
                logs.append(f"Adding new Security for user: {group_name}")
                policies.append(payload_new)
                
                # Log security addition
                webapp_logger.log_security_operation(
                    operation="add_permissions",
                    report_name=report['report_name'],
                    user=user['userid'],
                    permissions=user_policies,
                    status="adding",
                    details=f"New user with {len(policy_list)} permissions"
                )
        
        policies_full['Policies'] = policies
        
        logs.append(f"Submitting updated policies to server...")
        response = requests.request(
            "PUT", url, 
            headers={'Content-Type': 'application/json'}, 
            data=json.dumps(policies_full, ensure_ascii=False).encode('utf8').decode(),
            auth=auth
        )
        
        if response.status_code == 200:
            logs.append("Security permissions assigned successfully!")
            logger.info("Security permissions assigned successfully!")
        else:
            error_msg = f"Error assigning permissions: {response.status_code} - {response.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        
        return logs
    
    def assign_rls(self, item_id: str, report: dict):
        """Assign RLS permissions"""
        logs = []
        logs.append(f"Starting RLS assignment for report: {report['report_name']}")
        
        server_url, username, password, auth_method = self._get_auth_credentials()
        url_get_all_rls = f"{server_url}/PowerBIReports({item_id})/DataModelRoles"
        url_get_member_rls = f"{server_url}/PowerBIReports({item_id})/DataModelRoleAssignments"
        
        # Choose authentication method
        if auth_method == 'Basic':
            auth = (username, password)
        else:
            auth = HttpNtlmAuth(username, password)
        
        # Get current RLS configuration
        logs.append(f"Fetching RLS configuration from: {url_get_all_rls}")
        response_all_rls = requests.get(url_get_all_rls, auth=auth)
        response_member_rls = requests.get(url_get_member_rls, auth=auth)
        
        if response_all_rls.status_code != 200:
            error_msg = f"Cannot get RLS configuration: {response_all_rls.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        if response_member_rls.status_code != 200:
            error_msg = f"Cannot get RLS user assignments: {response_member_rls.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        
        rls_dict = report
        rls_policies = response_all_rls.json().get('value', [])
        rls_member_list = response_member_rls.json().get('value', [])
        role_mapping = {role['ModelRoleName']: role['ModelRoleId'] for role in rls_policies}
        
        logs.append(f"Retrieved {len(rls_policies)} RLS roles and {len(rls_member_list)} existing assignments")
        
        payload = []
        
        for user in rls_dict["users"]:
            user_roles = [role_mapping[role] for role in user["permission"] if role in role_mapping]
            
            if user_roles:
                payload.append({
                    "GroupUserName": f"LPB\\{user['userid']}",
                    "DataModelRoles": user_roles
                })
        
        logs.append(f"Processing {len(payload)} users for RLS assignments")
        
        # Update rls_member_list based on payload
        rls_member_dict = {member["GroupUserName"]: member["DataModelRoles"] for member in rls_member_list}
        
        for entry in payload:
            group = entry["GroupUserName"]
            new_roles = entry["DataModelRoles"]
            
            if group in rls_member_dict:
                if not new_roles:
                    logs.append(f"Removing RLS for user: {group}")
                    del rls_member_dict[group]
                else:
                    if sorted(rls_member_dict[group]) != sorted(new_roles):
                        logs.append(f"Updating RLS for user: {group}")
                        logs.append(f"  Old roles: {len(rls_member_dict[group])}")
                        logs.append(f"  New roles: {len(new_roles)}")
                        rls_member_dict[group] = new_roles
            else:
                if new_roles:
                    logs.append(f"Adding new RLS for user: {group}")
                    rls_member_dict[group] = new_roles
        
        updated_rls_member_list = [{"GroupUserName": k, "DataModelRoles": v} for k, v in rls_member_dict.items()]
        
        logs.append(f"Submitting updated RLS assignments to server...")
        data = json.dumps(updated_rls_member_list, ensure_ascii=False).encode('utf8').decode()
        
        response = requests.request(
            "PUT", url_get_member_rls, 
            headers={'Content-Type': 'application/json'}, 
            data=data,
            auth=auth
        )
        
        if response.status_code == 200:
            logs.append("RLS updated successfully!")
            logger.info("RLS updated successfully!")
        else:
            error_msg = f"Error updating RLS: {response.status_code} - {response.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        
        return logs
    
    def process_reports(self, mode: str, user: str = "unknown") -> Dict[str, Any]:
        """Process all reports based on mode and save to history"""
        import time
        from datetime import datetime, timezone, timedelta
        
        start_time = time.time()
        processing_log = []
        detailed_logs = []  # Store detailed logs for each report
        
        # Convert to UTC+7 for display
        utc_time = datetime.fromtimestamp(start_time, tz=timezone.utc)
        utc_plus_7 = utc_time.astimezone(timezone(timedelta(hours=7)))
        
        # Log start of processing
        processing_log.append(f"Starting {mode.upper()} processing at {utc_plus_7.strftime('%Y-%m-%d %H:%M:%S')}")
        
        try:
            # Check login first
            self.check_login()
            processing_log.append("✓ Login check passed")
            
            # Get configuration data
            config_report_list = self.config_data(mode)
            processing_log.append(f"✓ Configuration loaded: {len(config_report_list)} reports found")
            
            results = []
            
            for report in config_report_list:
                dashboard_path = "/" + report['path']
                try:
                    self.check_access(dashboard_path)
                    metadata = self.get_dashboard_metadata(dashboard_path)
                    item_id = self.get_item_id(dashboard_path)
                    
                    logger.info(f"Processing report with ID: {item_id}")
                    processing_log.append(f"Processing: {report['report_name']} (ID: {item_id})")
                    
                    if mode == 'security':
                        logs = self.assign_permissions(item_id, report)
                    elif mode == 'rls':
                        logs = self.assign_rls(item_id, report)
                    
                    # Add detailed logs to processing history
                    detailed_logs.extend([
                        f"=== {report['report_name']} ===",
                        f"Status: Success",
                        f"Item ID: {item_id}",
                        f"Path: {dashboard_path}"
                    ])
                    detailed_logs.extend(logs)
                    detailed_logs.append("")  # Empty line for separation
                    
                    results.append({
                        "report_name": report['report_name'],
                        "status": "success",
                        "details": logs
                    })
                    
                    processing_log.append(f"✓ {report['report_name']}: Success")
                    
                except Exception as e:
                    logger.error(f"Error processing report {report['report_name']}: {e}")
                    
                    # Add error details to processing history
                    detailed_logs.extend([
                        f"=== {report['report_name']} ===",
                        f"Status: Error",
                        f"Error: {str(e)}"
                    ])
                    detailed_logs.append("")  # Empty line for separation
                    
                    results.append({
                        "report_name": report['report_name'],
                        "status": "error",
                        "error": str(e),
                        "details": [f"ERROR: {str(e)}"]
                    })
                    
                    processing_log.append(f"✗ {report['report_name']}: {str(e)}")
            
            # Count successes and errors
            success_count = sum(1 for r in results if r['status'] == 'success')
            error_count = sum(1 for r in results if r['status'] == 'error')
            
            # Add processing summary to log
            processing_log.append(f"Processing completed: {success_count} successful, {error_count} errors")
            detailed_logs.append(f"=== PROCESSING SUMMARY ===")
            detailed_logs.append(f"Total reports: {len(results)}")
            detailed_logs.append(f"Successful: {success_count}")
            detailed_logs.append(f"Errors: {error_count}")
            
            # Convert completion time to UTC+7
            completion_time = datetime.fromtimestamp(time.time(), tz=timezone.utc)
            completion_utc_plus_7 = completion_time.astimezone(timezone(timedelta(hours=7)))
            detailed_logs.append(f"Completed at: {completion_utc_plus_7.strftime('%Y-%m-%d %H:%M:%S')}")
            
            # Save to processing history with detailed logs
            record_id = processing_history.add_processing_record(
                mode=mode,
                start_time=start_time,
                processing_log=detailed_logs,  # Use detailed logs instead of basic processing_log
                success_count=success_count,
                error_count=error_count,
                user=user
            )
            
            return {
                'record_id': record_id,
                'mode': mode,
                'start_time': start_time,
                'start_datetime': utc_plus_7.isoformat(),
                'results': results,
                'success_count': success_count,
                'error_count': error_count,
                'total_count': len(results),
                'processing_log': processing_log
            }
            
        except Exception as e:
            error_msg = f"Processing failed: {str(e)}"
            processing_log.append(f"✗ {error_msg}")
            detailed_logs.append(f"=== PROCESSING FAILED ===")
            detailed_logs.append(f"Error: {str(e)}")
            
            # Convert failure time to UTC+7
            failure_time = datetime.fromtimestamp(time.time(), tz=timezone.utc)
            failure_utc_plus_7 = failure_time.astimezone(timezone(timedelta(hours=7)))
            detailed_logs.append(f"Failed at: {failure_utc_plus_7.strftime('%Y-%m-%d %H:%M:%S')}")
            
            logger.error(error_msg)
            
            # Save error record to history
            record_id = processing_history.add_processing_record(
                mode=mode,
                start_time=start_time,
                processing_log=detailed_logs,  # Use detailed logs
                success_count=0,
                error_count=1,
                user=user
            )
            
            return {
                'record_id': record_id,
                'mode': mode,
                'start_time': start_time,
                'start_datetime': utc_plus_7.isoformat(),
                'results': [],
                'success_count': 0,
                'error_count': 1,
                'total_count': 0,
                'processing_log': processing_log,
                'error': str(e)
            } 