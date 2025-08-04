#!/usr/bin/env python3
"""
Test script for Excel processing to avoid "too many values to unpack" error
"""

import pandas as pd
import os
from dotenv import load_dotenv

# Load environment variables
load_dotenv("PBI.env")

def test_excel_loading():
    """Test Excel file loading and processing"""
    print("=" * 60)
    print("EXCEL PROCESSING TEST")
    print("=" * 60)
    
    # Get config file path
    config_file = os.getenv("PBI_CONFIG", "PBI_CONFIG.xlsx")
    security_sheet = os.getenv("PBI_SC_SHEET", "Security")
    rls_sheet = os.getenv("PBI_RLS_SHEET", "RLS")
    
    print(f"Config file: {config_file}")
    print(f"Security sheet: {security_sheet}")
    print(f"RLS sheet: {rls_sheet}")
    
    if not os.path.exists(config_file):
        print(f"❌ Config file not found: {config_file}")
        return False
    
    try:
        with pd.ExcelFile(config_file) as xls:
            print(f"✅ Excel file opened successfully")
            print(f"Available sheets: {xls.sheet_names}")
            
            # Test security sheet
            print(f"\n--- Testing Security Sheet ---")
            try:
                df_security = pd.read_excel(xls, sheet_name=security_sheet)
                print(f"✅ Security sheet loaded: {len(df_security)} rows, {len(df_security.columns)} columns")
                print(f"Columns: {list(df_security.columns)}")
                
                # Check for required columns
                required_columns = ["User", "Report", "Path", "Browser", "Content Manager", "My Reports", "Publisher", "Report Builder"]
                missing_columns = [col for col in required_columns if col not in df_security.columns]
                if missing_columns:
                    print(f"⚠️  Missing columns: {missing_columns}")
                else:
                    print(f"✅ All required columns present")
                
                # Test data processing
                print(f"\n--- Testing Security Data Processing ---")
                report_dict = {}
                for index, row in df_security.iterrows():
                    try:
                        report_name = str(row["Report"]) if pd.notna(row["Report"]) else ""
                        user_id = str(row["User"]) if pd.notna(row["User"]) else ""
                        
                        if not report_name or not user_id:
                            print(f"⚠️  Skipping row {index}: missing report name or user")
                            continue
                        
                        if report_name not in report_dict:
                            report_dict[report_name] = {
                                "report_name": report_name,
                                "path": str(row["Path"]) if pd.notna(row["Path"]) else "",
                                "users": []
                            }
                        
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
                        
                        report_dict[report_name]["users"].append(user_data)
                        
                    except Exception as e:
                        print(f"❌ Error processing row {index}: {e}")
                        continue
                
                print(f"✅ Security data processed: {len(report_dict)} reports")
                for report_name, report_data in report_dict.items():
                    print(f"  - {report_name}: {len(report_data['users'])} users")
                
            except Exception as e:
                print(f"❌ Error loading security sheet: {e}")
                return False
            
            # Test RLS sheet
            print(f"\n--- Testing RLS Sheet ---")
            try:
                df_rls = pd.read_excel(xls, sheet_name=rls_sheet)
                print(f"✅ RLS sheet loaded: {len(df_rls)} rows, {len(df_rls.columns)} columns")
                print(f"Columns: {list(df_rls.columns)}")
                
                # Check for required columns
                required_columns = ["User", "Report", "Path", "Role"]
                missing_columns = [col for col in required_columns if col not in df_rls.columns]
                if missing_columns:
                    print(f"⚠️  Missing columns: {missing_columns}")
                else:
                    print(f"✅ All required columns present")
                
                # Test data processing
                print(f"\n--- Testing RLS Data Processing ---")
                report_dict = {}
                for index, row in df_rls.iterrows():
                    try:
                        report_name = str(row["Report"]) if pd.notna(row["Report"]) else ""
                        user_id = str(row["User"]) if pd.notna(row["User"]) else ""
                        
                        if not report_name or not user_id:
                            print(f"⚠️  Skipping row {index}: missing report name or user")
                            continue
                        
                        if report_name not in report_dict:
                            report_dict[report_name] = {
                                "report_name": report_name,
                                "path": str(row["Path"]) if pd.notna(row["Path"]) else "",
                                "users": []
                            }
                        
                        role_str = str(row["Role"]) if pd.notna(row["Role"]) else ""
                        permissions = role_str.split("#") if role_str else []
                        
                        user_data = {
                            "userid": user_id,
                            "permission": permissions
                        }
                        
                        report_dict[report_name]["users"].append(user_data)
                        
                    except Exception as e:
                        print(f"❌ Error processing row {index}: {e}")
                        continue
                
                print(f"✅ RLS data processed: {len(report_dict)} reports")
                for report_name, report_data in report_dict.items():
                    print(f"  - {report_name}: {len(report_data['users'])} users")
                
            except Exception as e:
                print(f"❌ Error loading RLS sheet: {e}")
                return False
    
    except Exception as e:
        print(f"❌ Error opening Excel file: {e}")
        return False
    
    print(f"\n✅ Excel processing test completed successfully!")
    return True

if __name__ == "__main__":
    test_excel_loading() 