import requests
import shutil
import json
import pandas as pd
from requests_ntlm import HttpNtlmAuth
from app.config import Config
from app.models.schemas import DashboardMetadata
import logging

logger = logging.getLogger(__name__)

class PowerBIService:
    def __init__(self):
        self.config = Config()
        self.df_security = None
        self.df_rls = None
        self.current_credentials = None  # Store current login credentials
        self._load_config_excel()
    
    def _load_config_excel(self):
        """Load configuration from Excel file"""
        try:
            # Copy config file to temp
            shutil.copy(self.config.CONFIG_FILE, self.config.TEMP_FILE)
            
            with pd.ExcelFile(self.config.TEMP_FILE) as xls:
                rls_schema = {
                    "User": str,        
                    "Report": str,     
                    "Path": str,        
                    "Role": str       
                }
                
                self.df_security = pd.read_excel(xls, sheet_name=self.config.CONFIG_SECURITY_SHEET)
                self.df_rls = pd.read_excel(xls, sheet_name=self.config.CONFIG_RLS_SHEET, 
                                          usecols=rls_schema.keys(), dtype=rls_schema)
                
            logger.info("Configuration Excel loaded successfully")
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
        url = f"{server_url}/SystemResources?"
        
        response = requests.get(
            url,
            auth=HttpNtlmAuth(username, password),
            headers={"Content-Type": "application/json"}
        )
        
        if response.status_code == 200:
            logger.info("Login check: Success!")
            # Store credentials for future use
            self.current_credentials = {
                'server_url': server_url,
                'username': username,
                'password': password
            }
            return True
        elif response.status_code == 401:
            raise Exception("Login check failed: Invalid credentials (Unauthorized).")
        else:
            raise Exception(f"Login check failed: {response.status_code} - {response.text}")
    
    def _get_auth_credentials(self):
        """Get current authentication credentials (from form or config)"""
        if self.current_credentials:
            return (
                self.current_credentials['server_url'],
                self.current_credentials['username'],
                self.current_credentials['password']
            )
        else:
            return (
                self.config.REPORT_SERVER_URL,
                self.config.USERNAME,
                self.config.PASSWORD
            )
    
    def check_access(self, dashboard_path: str):
        """Check access permissions"""
        server_url, username, password = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        
        response = requests.get(
            url,
            auth=HttpNtlmAuth(username, password),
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
        server_url, username, password = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        
        response = requests.get(
            url,
            auth=HttpNtlmAuth(username, password),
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
        server_url, username, password = self._get_auth_credentials()
        url = f"{server_url}/CatalogItems(Path='{dashboard_path}')"
        response = requests.get(
            url,
            auth=HttpNtlmAuth(username, password),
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
        
        for _, row in df.iterrows():
            report_name = row["Report"]
            
            if report_name not in report_dict:
                report_dict[report_name] = {
                    "report_name": report_name,
                    "path": row["Path"],
                    "users": []
                }
            
            if mode == 'security':
                user_data = {
                    "userid": row["User"],
                    "permission": {
                        "BROWSER": row["Browser"],
                        "CONTENT_MANAGER": row["Content Manager"],
                        "MY_REPORTS": row["My Reports"],
                        "PUBLISHER": row["Publisher"],
                        "REPORT_BUILDER": row["Report Builder"],
                    }
                }
            elif mode == 'rls':
                permissions = row["Role"].split("#") if pd.notna(row["Role"]) else []
                user_data = {
                    "userid": row["User"],
                    "permission": permissions
                }
            
            report_dict[report_name]["users"].append(user_data)
        
        return list(report_dict.values())
    
    def assign_permissions(self, item_id: str, report: dict):
        """Assign security permissions"""
        logs = []
        logs.append(f"Starting security assignment for report: {report['report_name']}")
        
        server_url, username, password = self._get_auth_credentials()
        url = f"{server_url}/PowerBIReports({item_id})/Policies"
        
        # Get current policies
        logs.append(f"Fetching current policies from: {url}")
        response = requests.get(url, auth=HttpNtlmAuth(username, password))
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
            else:
                logs.append(f"Adding new Security for user: {group_name}")
                policies.append(payload_new)
        
        policies_full['Policies'] = policies
        
        logs.append(f"Submitting updated policies to server...")
        response = requests.request(
            "PUT", url, 
            headers={'Content-Type': 'application/json'}, 
            data=json.dumps(policies_full, ensure_ascii=False).encode('utf8').decode(),
            auth=HttpNtlmAuth(username, password)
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
        
        server_url, username, password = self._get_auth_credentials()
        url_get_all_rls = f"{server_url}/PowerBIReports({item_id})/DataModelRoles"
        url_get_member_rls = f"{server_url}/PowerBIReports({item_id})/DataModelRoleAssignments"
        
        # Get current RLS configuration
        logs.append(f"Fetching RLS configuration from: {url_get_all_rls}")
        response_all_rls = requests.get(url_get_all_rls, auth=HttpNtlmAuth(username, password))
        response_member_rls = requests.get(url_get_member_rls, auth=HttpNtlmAuth(username, password))
        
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
            auth=HttpNtlmAuth(username, password)
        )
        
        if response.status_code == 200:
            logs.append("RLS updated successfully!")
            logger.info("RLS updated successfully!")
        else:
            error_msg = f"Error updating RLS: {response.status_code} - {response.text}"
            logs.append(f"ERROR: {error_msg}")
            raise Exception(error_msg)
        
        return logs
    
    def process_reports(self, mode: str):
        """Process all reports based on mode"""
        try:
            # Check login first
            self.check_login()
            
            # Get configuration data
            config_report_list = self.config_data(mode)
            
            results = []
            
            for report in config_report_list:
                dashboard_path = "/" + report['path']
                try:
                    self.check_access(dashboard_path)
                    metadata = self.get_dashboard_metadata(dashboard_path)
                    item_id = self.get_item_id(dashboard_path)
                    
                    logger.info(f"Processing report with ID: {item_id}")
                    
                    if mode == 'security':
                        logs = self.assign_permissions(item_id, report)
                    elif mode == 'rls':
                        logs = self.assign_rls(item_id, report)
                    
                    results.append({
                        "report_name": report['report_name'],
                        "status": "success",
                        "item_id": item_id,
                        "metadata": metadata.dict(),
                        "details": logs
                    })
                    
                except Exception as e:
                    logger.error(f"Error processing report {report['report_name']}: {e}")
                    results.append({
                        "report_name": report['report_name'],
                        "status": "error",
                        "error": str(e),
                        "details": [f"ERROR: {str(e)}"]
                    })
            
            return results
            
        except Exception as e:
            logger.error(f"Error in process_reports: {e}")
            raise 