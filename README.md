# RLS Security WebApp

A modern web application for managing Power BI Report Server security permissions and Row Level Security (RLS) using FastAPI.

## Features

- **Security Management**: Manage user permissions for Power BI reports
- **Row Level Security (RLS)**: Configure RLS policies for data access control
- **Modern Web Interface**: Beautiful, responsive UI with real-time status updates
- **RESTful API**: Clean API endpoints for integration
- **Configuration Management**: Excel-based configuration system
- **Real-time Monitoring**: Live status checking and result tracking

## Project Structure

```
RLS_Security/
├── app/
│   ├── __init__.py
│   ├── main.py              # FastAPI application
│   ├── config.py            # Configuration management
│   ├── api/
│   │   └── endpoints.py     # API endpoints
│   ├── core/
│   │   └── powerbi_service.py # Business logic
│   ├── models/
│   │   └── schemas.py       # Pydantic models
│   ├── templates/
│   │   └── index.html       # Main web interface
│   └── static/
│       ├── style.css        # CSS styles
│       └── script.js        # JavaScript functionality
├── requirements.txt         # Python dependencies
├── README.md               # This file
├── PBI.env                 # Environment variables (create this)
├── PBI_CONFIG.xlsx         # Configuration Excel file
└── PBI_CONFIG_TEMP.xlsx    # Temporary config file
```

## Installation

### For CentOS 8 / RHEL 8 (Recommended)

1. **Clone or download the project**

2. **Run the installation script**:
   ```bash
   chmod +x install_centos8.sh
   ./install_centos8.sh
   ```

3. **Or install manually**:
   ```bash
   # Install system dependencies
   sudo dnf install -y python3.11 python3.11-pip python3.11-devel gcc
   sudo dnf install -y redhat-rpm-config python3-devel gcc-c++ libffi-devel openssl-devel libjpeg-devel zlib-devel
   
   # Install Python dependencies
   python3.11 -m pip install --upgrade pip
   python3.11 -m pip install -r requirements.txt
   ```

### For Other Linux Distributions

1. **Clone or download the project**

2. **Install dependencies**:
   ```bash
   pip3 install -r requirements.txt
   ```

3. **Create environment file** (`PBI.env`):
   ```env
   # Power BI Report Server Configuration
   PBI_URL=https://your-report-server.com/reports/api/v2.0
   PBI_USER=your_username
   PBI_PWD=your_password
   
   # Excel Configuration Files
   PBI_CONFIG=PBI_CONFIG.xlsx
   PBI_CONFIG_TEMP=PBI_CONFIG_TEMP.xlsx
   
   # Excel Sheet Names
   PBI_SC_SHEET=Security
   PBI_RLS_SHEET=RLS
   
   # Policy Descriptions
   BROWSER=Can view reports
   CONTENT_MANAGER=Can manage content
   MY_REPORTS=Can access personal reports
   PUBLISHER=Can publish reports
   REPORT_BUILDER=Can build reports
   ```
   
   **Lưu ý**: File `PBI.env` chỉ chứa thông tin cấu hình cơ bản. Dữ liệu chính được lưu trong file Excel `PBI_CONFIG.xlsx`.

4. **Prepare your Excel configuration file** (`PBI_CONFIG.xlsx`):
   
   **⚠️ QUAN TRỌNG**: File `PBI_CONFIG.xlsx` là file chính chứa dữ liệu cấu hình. Đây là file được upload qua giao diện web trong phần "Configuration".
   
   **Security Sheet** should contain:
   - User: User ID
   - Report: Report name
   - Path: Report path
   - Browser: 1 or 0
   - Content Manager: 1 or 0
   - My Reports: 1 or 0
   - Publisher: 1 or 0
   - Report Builder: 1 or 0
   
   **RLS Sheet** should contain:
   - User: User ID
   - Report: Report name
   - Path: Report path
   - Role: Role names separated by "#"

## Usage

### Running the Application

**Option 1: Using the startup script (Recommended)**
```bash
python3.11 run_webapp.py
```

**Option 2: Using uvicorn directly**
```bash
python3.11 -m uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```

**Access the web interface**:
Open your browser and go to `http://localhost:8000`

**Note**: Make sure you're running the FastAPI application (`app/main.py`), not the original script (`main.py`).

3. **API Documentation**:
   Visit `http://localhost:8000/docs` for interactive API documentation

### Web Interface Features

- **System Status**: Check if the application and Power BI service are healthy
- **Configuration**: View current configuration settings and upload new `PBI_CONFIG.xlsx` files
- **Test Connection**: Verify Power BI Report Server connectivity
- **Process Reports**: Execute security or RLS operations
- **Results Tracking**: View detailed processing results

### API Endpoints

- `GET /` - Main web interface
- `GET /api/status` - System health check
- `GET /api/config` - Configuration information
- `POST /api/login` - Test Power BI connection
- `POST /api/upload` - Upload new `PBI_CONFIG.xlsx` file
- `POST /api/process` - Process reports (security or RLS)

## Configuration

### Configuration Files

**File `PBI.env`** - Chứa thông tin cấu hình cơ bản:
- `PBI_URL`: Power BI Report Server API URL
- `PBI_USER`: Username for authentication (fallback)
- `PBI_PWD`: Password for authentication (fallback)
- `PBI_CONFIG`: Excel configuration file name
- `PBI_CONFIG_TEMP`: Temporary Excel file name
- `PBI_SC_SHEET`: Security configuration sheet name
- `PBI_RLS_SHEET`: RLS configuration sheet name

**File `PBI_CONFIG.xlsx`** - Chứa dữ liệu chính (có thể upload qua web):
- Sheet "Security": Danh sách quyền truy cập cho từng user và report
- Sheet "RLS": Danh sách role cho Row Level Security

### Excel Configuration

File `PBI_CONFIG.xlsx` phải có hai sheet:

1. **Security Sheet**: Định nghĩa quyền truy cập cho từng user và report
2. **RLS Sheet**: Định nghĩa role cho Row Level Security

**Lưu ý**: File này có thể được upload trực tiếp qua giao diện web trong phần "Configuration" → "Upload New Config".

## Security Features

- **NTLM Authentication**: Secure Windows authentication
- **Permission Management**: Granular control over user access
- **Row Level Security**: Data-level access control
- **Audit Trail**: Detailed logging of all operations

## Development

### Adding New Features

1. **New API Endpoints**: Add to `app/api/endpoints.py`
2. **Business Logic**: Extend `app/core/powerbi_service.py`
3. **Data Models**: Update `app/models/schemas.py`
4. **Frontend**: Modify `app/templates/index.html` and `app/static/`

### Testing

The application includes comprehensive error handling and logging. Check the console output for detailed information about operations.

## Troubleshooting

### Common Issues

1. **Connection Errors**: Verify Power BI Report Server URL and credentials
2. **Excel File Errors**: Ensure the `PBI_CONFIG.xlsx` file exists and has correct sheet names ("Security" and "RLS")
3. **Permission Errors**: Check user permissions on Power BI Report Server
4. **Configuration Errors**: Verify all environment variables in `PBI.env` are set correctly
5. **Upload Errors**: Make sure uploaded file is a valid Excel file (.xlsx or .xls) with correct sheet structure

### Logs

The application provides detailed logging. Check the console output for:
- Configuration loading status
- Authentication results
- Processing progress
- Error details

## License

This project is for internal use. Please ensure compliance with your organization's security policies.

## Support

For issues or questions:
1. Check the logs for error details
2. Verify configuration settings
3. Test Power BI Report Server connectivity
4. Review Excel file format and content 