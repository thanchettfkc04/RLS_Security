#!/usr/bin/env python3
"""
Test script for Power BI Report Server connection
Use this to debug authentication issues
"""

import requests
from requests_ntlm import HttpNtlmAuth
import os
from dotenv import load_dotenv

# Load environment variables
load_dotenv("PBI.env")

def test_connection():
    """Test Power BI Report Server connection"""
    
    # Get credentials from environment
    server_url = os.getenv("PBI_URL")
    username = os.getenv("PBI_USER")
    password = os.getenv("PBI_PWD")
    
    print("=" * 60)
    print("Power BI Connection Test")
    print("=" * 60)
    print(f"Server URL: {server_url}")
    print(f"Username: {username}")
    print(f"Password length: {len(password) if password else 0}")
    print()
    
    if not all([server_url, username, password]):
        print("❌ Missing credentials in PBI.env file")
        return False
    
    # Clean up URL
    server_url = server_url.rstrip('/')
    test_url = f"{server_url}/SystemResources"
    
    print(f"Testing URL: {test_url}")
    print()
    
    # Test different authentication methods
    auth_methods = [
        ("NTLM", HttpNtlmAuth(username, password)),
        ("Basic", (username, password))
    ]
    
    for auth_name, auth in auth_methods:
        print(f"Testing {auth_name} authentication...")
        try:
            response = requests.get(
                test_url,
                auth=auth,
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json"
                },
                timeout=30,
                verify=True
            )
            
            print(f"  Status Code: {response.status_code}")
            print(f"  Response Headers: {dict(response.headers)}")
            
            if response.status_code == 200:
                print(f"  ✅ {auth_name} authentication SUCCESSFUL!")
                print(f"  Response: {response.text[:200]}...")
                return True
            elif response.status_code == 401:
                print(f"  ❌ {auth_name} authentication failed: Unauthorized")
            elif response.status_code == 403:
                print(f"  ❌ {auth_name} authentication failed: Forbidden")
            else:
                print(f"  ❌ {auth_name} authentication failed: {response.status_code}")
                print(f"  Response: {response.text[:200]}...")
                
        except requests.exceptions.SSLError as e:
            print(f"  ❌ SSL Error: {e}")
        except requests.exceptions.ConnectionError as e:
            print(f"  ❌ Connection Error: {e}")
        except requests.exceptions.Timeout as e:
            print(f"  ❌ Timeout Error: {e}")
        except Exception as e:
            print(f"  ❌ Unexpected Error: {e}")
        
        print()
    
    print("❌ All authentication methods failed")
    return False

if __name__ == "__main__":
    test_connection() 