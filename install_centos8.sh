#!/bin/bash

# RLS Security WebApp - CentOS 8 Installation Script
# This script sets up the environment for running the webapp on CentOS 8

echo "=========================================="
echo "RLS Security WebApp - CentOS 8 Setup"
echo "=========================================="

# Check if running as root
if [[ $EUID -eq 0 ]]; then
   echo "This script should not be run as root"
   exit 1
fi

# Update system packages
echo "Updating system packages..."
sudo dnf update -y

# Install Python 3.11 and development tools
echo "Installing Python 3.11 and development tools..."
sudo dnf install -y python3.11 python3.11-pip python3.11-devel gcc

# Install additional system dependencies
echo "Installing system dependencies..."
sudo dnf install -y \
    redhat-rpm-config \
    python3-devel \
    gcc-c++ \
    libffi-devel \
    openssl-devel \
    libjpeg-devel \
    zlib-devel

# Upgrade pip
echo "Upgrading pip..."
python3.11 -m pip install --upgrade pip

# Install Python dependencies
echo "Installing Python dependencies..."
python3.11 -m pip install -r requirements.txt

# Create necessary directories
echo "Creating necessary directories..."
mkdir -p screenshots
mkdir -p logs

# Set proper permissions
echo "Setting proper permissions..."
chmod +x run_webapp.py
chmod 644 PBI.env

# Check if PBI.env exists and is configured
if [ ! -f "PBI.env" ]; then
    echo "⚠️  PBI.env file not found. Please create it with your Power BI configuration."
    echo "See README.md for configuration details."
else
    echo "✓ PBI.env file found"
fi

# Check if PBI_CONFIG.xlsx exists
if [ ! -f "PBI_CONFIG.xlsx" ]; then
    echo "⚠️  PBI_CONFIG.xlsx file not found. Please create it with your configuration data."
    echo "See README.md for Excel file format details."
else
    echo "✓ PBI_CONFIG.xlsx file found"
fi

echo ""
echo "=========================================="
echo "Installation completed!"
echo "=========================================="
echo ""
echo "To start the application:"
echo "  python3.11 run_webapp.py"
echo ""
echo "Or if you have python3.11 in PATH:"
echo "  python3.11 run_webapp.py"
echo ""
echo "The webapp will be available at:"
echo "  http://localhost:8000"
echo ""
echo "API documentation at:"
echo "  http://localhost:8000/docs"
echo "" 