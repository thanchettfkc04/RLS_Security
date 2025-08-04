#!/usr/bin/env python3
"""
Detailed debug script for Power BI Report Server connection
This will help identify the exact cause of authentication failure
"""

import requests
from requests_ntlm import HttpNtlmAuth
import os
import ssl
import socket
from dotenv import load_dotenv
from urllib.parse import urlparse

# Load environment variables
load_dotenv("PBI.env")

def test_network_connectivity(url):
    """Test basic network connectivity"""
    print("=" * 60)
    print("NETWORK CONNECTIVITY TEST")
    print("=" * 60)
    
    parsed_url = urlparse(url)
    host = parsed_url.hostname
    port = parsed_url.port or (443 if parsed_url.scheme == 'https' else 80)
    
    print(f"Host: {host}")
    print(f"Port: {port}")
    print(f"Protocol: {parsed_url.scheme}")
    
    # Test DNS resolution
    try:
        ip = socket.gethostbyname(host)
        print(f"✅ DNS Resolution: {host} -> {ip}")
    except socket.gaierror as e:
        print(f"❌ DNS Resolution failed: {e}")
        return False
    
    # Test TCP connection
    try:
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        sock.settimeout(10)
        result = sock.connect_ex((host, port))
        sock.close()
        
        if result == 0:
            print(f"✅ TCP Connection: {host}:{port} - SUCCESS")
        else:
            print(f"❌ TCP Connection: {host}:{port} - FAILED (Error code: {result})")
            return False
    except Exception as e:
        print(f"❌ TCP Connection failed: {e}")
        return False
    
    return True

def test_ssl_certificate(url):
    """Test SSL certificate"""
    print("\n" + "=" * 60)
    print("SSL CERTIFICATE TEST")
    print("=" * 60)
    
    parsed_url = urlparse(url)
    host = parsed_url.hostname
    port = parsed_url.port or 443
    
    try:
        context = ssl.create_default_context()
        with socket.create_connection((host, port), timeout=10) as sock:
            with context.wrap_socket(sock, server_hostname=host) as ssock:
                cert = ssock.getpeercert()
                print(f"✅ SSL Certificate: VALID")
                print(f"   Subject: {cert.get('subject', 'N/A')}")
                print(f"   Issuer: {cert.get('issuer', 'N/A')}")
                print(f"   Version: {cert.get('version', 'N/A')}")
                print(f"   Serial Number: {cert.get('serialNumber', 'N/A')}")
                return True
    except ssl.SSLError as e:
        print(f"❌ SSL Certificate Error: {e}")
        return False
    except Exception as e:
        print(f"❌ SSL Test failed: {e}")
        return False

def test_http_response(url):
    """Test HTTP response without authentication"""
    print("\n" + "=" * 60)
    print("HTTP RESPONSE TEST (No Auth)")
    print("=" * 60)
    
    try:
        response = requests.get(url, timeout=30, verify=True)
        print(f"Status Code: {response.status_code}")
        print(f"Response Headers: {dict(response.headers)}")
        print(f"Response Body (first 200 chars): {response.text[:200]}")
        
        if response.status_code == 401:
            print("✅ Expected 401 Unauthorized - server requires authentication")
            return True
        elif response.status_code == 200:
            print("⚠️  Unexpected 200 OK - server doesn't require authentication")
            return True
        else:
            print(f"⚠️  Unexpected status code: {response.status_code}")
            return False
            
    except requests.exceptions.SSLError as e:
        print(f"❌ SSL Error: {e}")
        return False
    except requests.exceptions.ConnectionError as e:
        print(f"❌ Connection Error: {e}")
        return False
    except requests.exceptions.Timeout as e:
        print(f"❌ Timeout Error: {e}")
        return False
    except Exception as e:
        print(f"❌ Unexpected Error: {e}")
        return False

def test_authentication_methods(url, username, password):
    """Test different authentication methods with detailed logging"""
    print("\n" + "=" * 60)
    print("AUTHENTICATION METHODS TEST")
    print("=" * 60)
    
    auth_methods = [
        ("NTLM", HttpNtlmAuth(username, password)),
        ("Basic", (username, password))
    ]
    
    for auth_name, auth in auth_methods:
        print(f"\n--- Testing {auth_name} Authentication ---")
        try:
            response = requests.get(
                url,
                auth=auth,
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "User-Agent": "RLS-Security-WebApp/1.0"
                },
                timeout=30,
                verify=True
            )
            
            print(f"Status Code: {response.status_code}")
            print(f"Response Headers:")
            for key, value in response.headers.items():
                print(f"  {key}: {value}")
            
            if response.status_code == 200:
                print(f"✅ {auth_name} authentication SUCCESSFUL!")
                print(f"Response Body: {response.text[:300]}...")
                return True
            elif response.status_code == 401:
                print(f"❌ {auth_name} authentication failed: Unauthorized")
                print(f"Response Body: {response.text[:200]}...")
            elif response.status_code == 403:
                print(f"❌ {auth_name} authentication failed: Forbidden")
                print(f"Response Body: {response.text[:200]}...")
            else:
                print(f"❌ {auth_name} authentication failed: {response.status_code}")
                print(f"Response Body: {response.text[:200]}...")
                
        except requests.exceptions.SSLError as e:
            print(f"❌ SSL Error with {auth_name}: {e}")
        except requests.exceptions.ConnectionError as e:
            print(f"❌ Connection Error with {auth_name}: {e}")
        except requests.exceptions.Timeout as e:
            print(f"❌ Timeout Error with {auth_name}: {e}")
        except Exception as e:
            print(f"❌ Unexpected Error with {auth_name}: {e}")
    
    return False

def analyze_username_format(username):
    """Analyze username format and suggest alternatives"""
    print("\n" + "=" * 60)
    print("USERNAME FORMAT ANALYSIS")
    print("=" * 60)
    
    print(f"Current username: {username}")
    
    if '\\' in username:
        domain, user = username.split('\\', 1)
        print(f"Format: DOMAIN\\USERNAME")
        print(f"Domain: {domain}")
        print(f"Username: {user}")
        print("\nAlternative formats to try:")
        print(f"1. {user}@{domain}.com")
        print(f"2. {user}@{domain}.local")
        print(f"3. {user}")
    elif '@' in username:
        user, domain = username.split('@', 1)
        print(f"Format: USERNAME@DOMAIN")
        print(f"Username: {user}")
        print(f"Domain: {domain}")
        print("\nAlternative formats to try:")
        print(f"1. {domain}\\{user}")
        print(f"2. {user}")
    else:
        print(f"Format: USERNAME only")
        print("\nAlternative formats to try:")
        print(f"1. DOMAIN\\{username}")
        print(f"2. {username}@DOMAIN.com")
        print(f"3. {username}@DOMAIN.local")

def main():
    """Main debug function"""
    print("🔍 Power BI Report Server Connection Debug")
    print("=" * 80)
    
    # Get credentials
    server_url = os.getenv("PBI_URL")
    username = os.getenv("PBI_USER")
    password = os.getenv("PBI_PWD")
    
    if not all([server_url, username, password]):
        print("❌ Missing credentials in PBI.env file")
        return
    
    # Clean up URL
    server_url = server_url.rstrip('/')
    test_url = f"{server_url}/SystemResources"
    
    print(f"Target URL: {test_url}")
    print(f"Username: {username}")
    print(f"Password length: {len(password) if password else 0}")
    
    # Run tests
    network_ok = test_network_connectivity(server_url)
    if not network_ok:
        print("\n❌ Network connectivity failed. Check firewall/proxy settings.")
        return
    
    ssl_ok = test_ssl_certificate(server_url)
    if not ssl_ok:
        print("\n❌ SSL certificate issues. May need to disable SSL verification.")
    
    http_ok = test_http_response(test_url)
    if not http_ok:
        print("\n❌ HTTP response test failed.")
        return
    
    auth_ok = test_authentication_methods(test_url, username, password)
    if not auth_ok:
        print("\n❌ All authentication methods failed.")
        analyze_username_format(username)
        print("\n🔧 TROUBLESHOOTING SUGGESTIONS:")
        print("1. Check username format (try domain\\user or user@domain)")
        print("2. Verify password is correct")
        print("3. Check if account is locked or expired")
        print("4. Verify user has access to Power BI Report Server")
        print("5. Check if NTLM authentication is enabled on server")
        print("6. Try accessing the URL in browser first")
    else:
        print("\n✅ Authentication successful!")

if __name__ == "__main__":
    main() 