#!/usr/bin/env python3
"""
Startup script for RLS Security WebApp
Run this script to start the FastAPI web application
"""

import uvicorn
import sys
import os
import subprocess

# Add the current directory to Python path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

def check_dependencies():
    """Check if required dependencies are installed"""
    try:
        import fastapi
        import uvicorn
        import pandas
        import openpyxl
        import requests
        import requests_ntlm
        from dotenv import load_dotenv
        print("✓ All required dependencies are installed")
        return True
    except ImportError as e:
        print(f"✗ Missing dependency: {e}")
        print("Please run: pip3 install -r requirements.txt")
        return False

def check_config_files():
    """Check if required configuration files exist"""
    config_files = ["PBI.env", "PBI_CONFIG.xlsx"]
    missing_files = []
    
    for file in config_files:
        if not os.path.exists(file):
            missing_files.append(file)
    
    if missing_files:
        print(f"⚠️  Missing configuration files: {', '.join(missing_files)}")
        print("Please ensure these files exist before running the application")
        return False
    else:
        print("✓ All configuration files found")
        return True

if __name__ == "__main__":
    print("=" * 50)
    print("RLS Security WebApp - CentOS 8 Startup")
    print("=" * 50)
    
    # Check dependencies
    if not check_dependencies():
        sys.exit(1)
    
    # Check configuration files
    if not check_config_files():
        print("Continuing anyway... (you can configure later via web interface)")
    
    print("\nStarting RLS Security WebApp...")
    print("Access the application at: http://localhost:8000")
    print("API Documentation at: http://localhost:8000/docs")
    print("Press Ctrl+C to stop the server")
    print("-" * 50)
    
    try:
        uvicorn.run(
            "app.main:app",
            host="0.0.0.0",
            port=8000,
            reload=True,
            log_level="info"
        )
    except KeyboardInterrupt:
        print("\nServer stopped by user")
    except Exception as e:
        print(f"Error starting server: {e}")
        sys.exit(1) 