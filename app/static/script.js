// Global variables
let currentResults = [];
let currentCredentials = null; // Store current login credentials

// Initialize the page
document.addEventListener('DOMContentLoaded', function() {
    checkStatus();
    loadConfig();
    setupLoginForm();
    setupUploadForm();
    
    // Set default function to RLS Security
    switchFunction('rls-security');
});

// Switch between functions
function switchFunction(functionName) {
    // Hide all function contents
    const functionContents = document.querySelectorAll('.function-content');
    functionContents.forEach(content => {
        content.style.display = 'none';
    });
    
    // Remove active class from all nav items
    const navItems = document.querySelectorAll('.nav-item');
    navItems.forEach(item => {
        item.classList.remove('active');
    });
    
    // Show selected function and activate nav item
    if (functionName === 'rls-security') {
        document.getElementById('rls-security-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="rls-security"]').classList.add('active');
    } else if (functionName === 'auto-email') {
        document.getElementById('auto-email-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="auto-email"]').classList.add('active');
        // Initialize Auto Email functions when switching to this tab
        initializeAutoEmail();
    }
}

// Check system status
async function checkStatus() {
    const statusContent = document.getElementById('status-content');
    statusContent.innerHTML = '<div class="spinner"></div> Checking system status...';
    
    try {
        const response = await fetch('/api/status');
        const data = await response.json();
        
        const statusClass = data.status === 'healthy' ? 'status-healthy' : 'status-unhealthy';
        const statusIcon = data.status === 'healthy' ? 'fas fa-check-circle' : 'fas fa-exclamation-triangle';
        
        statusContent.innerHTML = `
            <span style="color: white; font-weight: 600;">System Status:</span>
            <div class="status-indicator ${statusClass}" style="display: inline-block; margin: 0 10px;">
                <i class="${statusIcon}"></i>
                ${data.status.toUpperCase()}
            </div>
            <span style="color: white;">
                ${data.message} | Config Loaded: ${data.config_loaded ? 'Yes' : 'No'}
            </span>
        `;
    } catch (error) {
        statusContent.innerHTML = `
            <span style="color: white; font-weight: 600;">System Status:</span>
            <div class="status-indicator status-unhealthy" style="display: inline-block; margin: 0 10px;">
                <i class="fas fa-times-circle"></i>
                ERROR
            </div>
            <span style="color: white;">
                Failed to check status: ${error.message}
            </span>
        `;
    }
}

// Load configuration
async function loadConfig() {
    const configContent = document.getElementById('config-content');
    configContent.innerHTML = '<div class="spinner"></div> Loading configuration...';
    
    try {
        const response = await fetch('/api/config');
        const data = await response.json();
        
        configContent.innerHTML = `
            <div class="config-item">
                <span class="config-label">Report Server URL:</span>
                <span class="config-value config-url">${data.report_server_url || 'Not configured'}</span>
            </div>
            <div class="config-item">
                <span class="config-label">Security Sheet:</span>
                <span class="config-value">${data.security_sheet || 'Not configured'}</span>
            </div>
            <div class="config-item">
                <span class="config-label">RLS Sheet:</span>
                <span class="config-value">${data.rls_sheet || 'Not configured'}</span>
            </div>
            <div class="config-item">
                <span class="config-label">Security Records:</span>
                <span class="config-value">${data.security_records}</span>
            </div>
            <div class="config-item">
                <span class="config-label">RLS Records:</span>
                <span class="config-value">${data.rls_records}</span>
            </div>
        `;
    } catch (error) {
        configContent.innerHTML = `
            <div class="result-box error">
                <i class="fas fa-exclamation-triangle"></i>
                Failed to load configuration: ${error.message}
            </div>
        `;
    }
}

// Setup login form
function setupLoginForm() {
    const loginForm = document.getElementById('login-form');
    if (loginForm) {
        loginForm.addEventListener('submit', handleLoginSubmit);
    }
}

// Handle login form submission
async function handleLoginSubmit(event) {
    event.preventDefault();
    
    const formData = new FormData(event.target);
    const credentials = {
        server_url: formData.get('server_url'),
        username: formData.get('username'),
        password: formData.get('password')
    };
    
    await testLogin(credentials);
}

// Clear login form
function clearLoginForm() {
    const form = document.getElementById('login-form');
    form.reset();
    
    // Clear stored credentials
    currentCredentials = null;
    updateLoginStatus();
}

// Logout function
function logout() {
    // Clear stored credentials
    currentCredentials = null;
    updateLoginStatus();
    
    // Clear any results
    const loginResult = document.getElementById('login-result');
    const processResult = document.getElementById('process-result');
    const resultsContent = document.getElementById('results-content');
    
    if (loginResult) {
        loginResult.style.display = 'none';
        loginResult.innerHTML = '';
    }
    
    if (processResult) {
        processResult.style.display = 'none';
        processResult.innerHTML = '';
    }
    
    if (resultsContent) {
        resultsContent.innerHTML = '<p class="text-muted">No results yet. Start processing to see results here.</p>';
    }
    
    // Show notification
    showNotification('Logged out successfully', 'info');
}

// Show login form (for changing credentials)
function showLoginForm() {
    // Clear stored credentials
    currentCredentials = null;
    updateLoginStatus();
    
    // Clear form
    const form = document.getElementById('login-form');
    form.reset();
    
    // Show notification
    showNotification('Please enter new credentials', 'info');
}

// Update login status display
function updateLoginStatus() {
    const loginFormSection = document.getElementById('login-form-section');
    const loggedInSection = document.getElementById('logged-in-section');
    const currentCredentialsDiv = document.getElementById('current-credentials');
    
    if (currentCredentials) {
        // Hide login form, show logged in status
        loginFormSection.style.display = 'none';
        loggedInSection.style.display = 'block';
        
        currentCredentialsDiv.innerHTML = `
            <strong>Server URL:</strong> ${currentCredentials.server_url}<br>
            <strong>Username:</strong> ${currentCredentials.username}<br>
            <strong>Status:</strong> <span style="color: #48bb78;">✓ Logged In</span>
        `;
    } else {
        // Show login form, hide logged in status
        loginFormSection.style.display = 'block';
        loggedInSection.style.display = 'none';
    }
}

// Test login with credentials
async function testLogin(credentials = null) {
    const loginResult = document.getElementById('login-result');
    
    if (!loginResult) {
        console.error('Login result element not found!');
        return;
    }
    
    // Use provided credentials or stored credentials
    const loginData = credentials || currentCredentials;
    
    if (!loginData) {
        loginResult.className = 'result-box error';
        loginResult.innerHTML = `
            <i class="fas fa-times-circle"></i>
            No credentials provided. Please fill in the login form.
        `;
        return;
    }
    
    const submitButton = document.querySelector('#login-form button[type="submit"]');
    const originalText = submitButton.innerHTML;
    
    // Show loading state
    submitButton.innerHTML = '<div class="spinner"></div> Testing...';
    submitButton.disabled = true;
    
    try {
        const response = await fetch('/api/login', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                server_url: loginData.server_url,
                username: loginData.username,
                password: loginData.password
            })
        });
        
        const data = await response.json();
        
        if (response.ok) {
            loginResult.className = 'result-box success';
            loginResult.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            
            // Store credentials for future use
            currentCredentials = loginData;
            updateLoginStatus();
            
            // Show success notification
            showNotification('Login successful!', 'success');
        } else {
            loginResult.className = 'result-box error';
            loginResult.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Login failed'}
            `;
            
            // Clear stored credentials on failure
            currentCredentials = null;
            updateLoginStatus();
        }
    } catch (error) {
        loginResult.className = 'result-box error';
        loginResult.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
        
        // Clear stored credentials on error
        currentCredentials = null;
        updateLoginStatus();
    } finally {
        // Restore button state
        submitButton.innerHTML = originalText;
        submitButton.disabled = false;
        loginResult.style.display = 'block';
    }
}

// Process reports
async function processReports() {
    const processResult = document.getElementById('process-result');
    const resultsContent = document.getElementById('results-content');
    const button = event.target;
    const originalText = button.innerHTML;
    
    // Check if user is logged in
    if (!currentCredentials) {
        processResult.innerHTML = `
            <div class="result-box error">
                <i class="fas fa-times-circle"></i>
                Please login first before processing reports.
            </div>
        `;
        processResult.style.display = 'block';
        showNotification('Please login first', 'error');
        return;
    }
    
    // Get selected mode
    const selectedMode = document.querySelector('input[name="mode"]:checked').value;
    
    // Show loading state
    button.innerHTML = '<div class="spinner"></div> Processing...';
    button.disabled = true;
    
    try {
        const response = await fetch('/api/process', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                mode: selectedMode
            })
        });
        
        const data = await response.json();
        
        if (response.ok) {
            const resultClass = data.success ? 'success' : 'error';
            const resultIcon = data.success ? 'fas fa-check-circle' : 'fas fa-exclamation-triangle';
            
            processResult.innerHTML = `
                <div class="result-box ${resultClass}">
                    <i class="${resultIcon}"></i>
                    ${data.message}
                </div>
            `;
            
            // Store results for display
            currentResults = data.details || [];
            displayResults();
            
        } else {
            processResult.innerHTML = `
                <div class="result-box error">
                    <i class="fas fa-times-circle"></i>
                    ${data.detail || 'Processing failed'}
                </div>
            `;
        }
    } catch (error) {
        processResult.innerHTML = `
            <div class="result-box error">
                <i class="fas fa-times-circle"></i>
                Connection error: ${error.message}
            </div>
        `;
    } finally {
        // Restore button state
        button.innerHTML = originalText;
        button.disabled = false;
        processResult.style.display = 'block';
    }
}

// Display results
function displayResults() {
    const resultsContent = document.getElementById('results-content');
    
    if (!currentResults || currentResults.length === 0) {
        resultsContent.innerHTML = '<p class="text-muted">No results to display.</p>';
        return;
    }
    
    let html = `
        <table class="results-table">
            <thead>
                <tr>
                    <th>Report Name</th>
                    <th>Status</th>
                    <th>Details</th>
                </tr>
            </thead>
            <tbody>
    `;
    
    currentResults.forEach(result => {
        const statusClass = result.status === 'success' ? 'status-success' : 'status-error';
        const statusIcon = result.status === 'success' ? 'fas fa-check' : 'fas fa-times';
        
        let details = '';
        if (result.status === 'success') {
            details = `ID: ${result.item_id}<br>Type: ${result.metadata?.type || 'N/A'}`;
            
            // Add detailed logs if available
            if (result.details && result.details.length > 0) {
                details += '<br><br><strong>Processing Logs:</strong><br>';
                details += '<div class="log-details">';
                result.details.forEach(log => {
                    const logClass = log.startsWith('ERROR:') ? 'log-error' : 'log-info';
                    details += `<div class="${logClass}">${log}</div>`;
                });
                details += '</div>';
            }
        } else {
            details = result.error || 'Unknown error';
            
            // Add error logs if available
            if (result.details && result.details.length > 0) {
                details += '<br><br><strong>Error Details:</strong><br>';
                details += '<div class="log-details">';
                result.details.forEach(log => {
                    details += `<div class="log-error">${log}</div>`;
                });
                details += '</div>';
            }
        }
        
        html += `
            <tr>
                <td><strong>${result.report_name}</strong></td>
                <td>
                    <span class="status-badge ${statusClass}">
                        <i class="${statusIcon}"></i>
                        ${result.status}
                    </span>
                </td>
                <td>${details}</td>
            </tr>
        `;
    });
    
    html += `
            </tbody>
        </table>
    `;
    
    resultsContent.innerHTML = html;
}

// Utility function to show notifications
function showNotification(message, type = 'info') {
    // Create notification element
    const notification = document.createElement('div');
    notification.className = `notification notification-${type}`;
    notification.innerHTML = `
        <i class="fas fa-${type === 'success' ? 'check-circle' : type === 'error' ? 'times-circle' : 'info-circle'}"></i>
        ${message}
    `;
    
    // Add to page
    document.body.appendChild(notification);
    
    // Remove after 5 seconds
    setTimeout(() => {
        notification.remove();
    }, 5000);
}

// Add notification styles
const notificationStyles = `
    .notification {
        position: fixed;
        top: 20px;
        right: 20px;
        padding: 15px 20px;
        border-radius: 8px;
        color: white;
        font-weight: 600;
        z-index: 1000;
        animation: slideIn 0.3s ease;
        display: flex;
        align-items: center;
        gap: 10px;
    }
    
    .notification-success {
        background: linear-gradient(135deg, #48bb78 0%, #38a169 100%);
    }
    
    .notification-error {
        background: linear-gradient(135deg, #f56565 0%, #e53e3e 100%);
    }
    
    .notification-info {
        background: linear-gradient(135deg, #4299e1 0%, #3182ce 100%);
    }
    
    @keyframes slideIn {
        from {
            transform: translateX(100%);
            opacity: 0;
        }
        to {
            transform: translateX(0);
            opacity: 1;
        }
    }
`;

// Setup upload form
function setupUploadForm() {
    const uploadForm = document.getElementById('upload-form');
    if (uploadForm) {
        uploadForm.addEventListener('submit', handleUploadSubmit);
    }
}

// Show upload form
function showUploadForm() {
    const uploadSection = document.getElementById('upload-section');
    uploadSection.style.display = 'block';
}

// Hide upload form
function hideUploadForm() {
    const uploadSection = document.getElementById('upload-section');
    uploadSection.style.display = 'none';
    
    // Clear form and result
    const uploadForm = document.getElementById('upload-form');
    const uploadResult = document.getElementById('upload-result');
    
    if (uploadForm) {
        uploadForm.reset();
    }
    
    if (uploadResult) {
        uploadResult.style.display = 'none';
        uploadResult.innerHTML = '';
    }
}

// Handle upload form submission
async function handleUploadSubmit(event) {
    event.preventDefault();
    
    const uploadResult = document.getElementById('upload-result');
    const submitButton = event.target.querySelector('button[type="submit"]');
    const originalText = submitButton.innerHTML;
    
    // Show loading state
    submitButton.innerHTML = '<div class="spinner"></div> Uploading...';
    submitButton.disabled = true;
    
    try {
        const formData = new FormData(event.target);
        
        const response = await fetch('/api/upload', {
            method: 'POST',
            body: formData
        });
        
        const data = await response.json();
        
        if (response.ok) {
            uploadResult.className = 'result-box success';
            uploadResult.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}<br>
                <strong>Security Records:</strong> ${data.security_records}<br>
                <strong>RLS Records:</strong> ${data.rls_records}
            `;
            
            // Reload config display
            loadConfig();
            
            // Show success notification
            showNotification('Configuration uploaded successfully!', 'success');
            
            // Hide upload form after success
            setTimeout(() => {
                hideUploadForm();
            }, 3000);
            
        } else {
            uploadResult.className = 'result-box error';
            uploadResult.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Upload failed'}
            `;
        }
    } catch (error) {
        uploadResult.className = 'result-box error';
        uploadResult.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Upload error: ${error.message}
        `;
    } finally {
        // Restore button state
        submitButton.innerHTML = originalText;
        submitButton.disabled = false;
        uploadResult.style.display = 'block';
    }
}

// Add styles to page
const styleSheet = document.createElement('style');
styleSheet.textContent = notificationStyles;
document.head.appendChild(styleSheet);

// ===== AUTO EMAIL FUNCTIONS =====

// Test email configuration
async function testEmailConfig() {
    const result = document.getElementById('email-config-result');
    const button = event.target;
    const originalText = button.innerHTML;
    
    // Show loading state
    button.innerHTML = '<div class="spinner"></div> Testing...';
    button.disabled = true;
    
    try {
        const smtpData = {
            smtp_server: document.getElementById('smtp-server').value,
            smtp_port: parseInt(document.getElementById('smtp-port').value),
            smtp_user: document.getElementById('smtp-user').value,
            smtp_password: document.getElementById('smtp-password').value
        };
        
        const response = await fetch('/api/email/test', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(smtpData)
        });
        
        const data = await response.json();
        
        if (response.ok) {
            result.className = 'result-box success';
            result.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            showNotification('Email configuration test successful!', 'success');
        } else {
            result.className = 'result-box error';
            result.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Test failed'}
            `;
        }
    } catch (error) {
        result.className = 'result-box error';
        result.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
    } finally {
        // Restore button state
        button.innerHTML = originalText;
        button.disabled = false;
        result.style.display = 'block';
    }
}

// Save email configuration
async function saveEmailConfig() {
    const result = document.getElementById('email-config-result');
    const button = event.target;
    const originalText = button.innerHTML;
    
    // Show loading state
    button.innerHTML = '<div class="spinner"></div> Saving...';
    button.disabled = true;
    
    try {
        const smtpData = {
            smtp_server: document.getElementById('smtp-server').value,
            smtp_port: parseInt(document.getElementById('smtp-port').value),
            smtp_user: document.getElementById('smtp-user').value,
            smtp_password: document.getElementById('smtp-password').value
        };
        
        const response = await fetch('/api/email/config', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(smtpData)
        });
        
        const data = await response.json();
        
        if (response.ok) {
            result.className = 'result-box success';
            result.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            showNotification('Email configuration saved successfully!', 'success');
        } else {
            result.className = 'result-box error';
            result.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Save failed'}
            `;
        }
    } catch (error) {
        result.className = 'result-box error';
        result.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
    } finally {
        // Restore button state
        button.innerHTML = originalText;
        button.disabled = false;
        result.style.display = 'block';
    }
}

// Show report configuration form
function showReportConfigForm() {
    const addReportSection = document.getElementById('add-report-section');
    addReportSection.style.display = 'block';
}

// Hide report configuration form
function hideReportConfigForm() {
    const addReportSection = document.getElementById('add-report-section');
    addReportSection.style.display = 'none';
    
    // Clear form
    const form = document.getElementById('add-report-form');
    form.reset();
    
    // Clear result
    const result = document.getElementById('add-report-result');
    result.style.display = 'none';
    result.innerHTML = '';
}

// Load report configurations
async function loadReportConfigs() {
    const content = document.getElementById('report-configs-content');
    content.innerHTML = '<div class="spinner"></div> Loading reports...';
    
    try {
        const response = await fetch('/api/email/reports');
        const data = await response.json();
        
        if (response.ok && data.reports && data.reports.length > 0) {
            let html = `
                <table class="report-config-table">
                    <thead>
                        <tr>
                            <th>Report Code</th>
                            <th>Subject</th>
                            <th>Recipients</th>
                            <th>Run Time</th>
                            <th>Status</th>
                            <th>Last Run</th>
                            <th>Actions</th>
                        </tr>
                    </thead>
                    <tbody>
            `;
            
            data.reports.forEach(report => {
                const statusClass = report.status === 1 ? 'report-status-active' : 'report-status-inactive';
                const statusText = report.status === 1 ? 'Active' : 'Inactive';
                const lastRun = report.last_run ? new Date(report.last_run).toLocaleString() : 'Never';
                
                html += `
                    <tr>
                        <td><strong>${report.report_code}</strong></td>
                        <td>${report.subject}</td>
                        <td>${report.email}</td>
                        <td>${report.run_time_config || 'N/A'}</td>
                        <td><span class="${statusClass}">${statusText}</span></td>
                        <td>${lastRun}</td>
                        <td>
                            <div class="report-actions">
                                <button onclick="editReport('${report.report_code}')" class="btn btn-secondary">
                                    <i class="fas fa-edit"></i>
                                </button>
                                <button onclick="deleteReport('${report.report_code}')" class="btn btn-danger">
                                    <i class="fas fa-trash"></i>
                                </button>
                                <button onclick="sendSingleReport('${report.report_code}')" class="btn btn-success">
                                    <i class="fas fa-paper-plane"></i>
                                </button>
                            </div>
                        </td>
                    </tr>
                `;
            });
            
            html += `
                    </tbody>
                </table>
            `;
            
            content.innerHTML = html;
        } else {
            content.innerHTML = '<p class="text-muted">No reports configured yet. Add your first report to get started.</p>';
        }
    } catch (error) {
        content.innerHTML = `
            <div class="result-box error">
                <i class="fas fa-exclamation-triangle"></i>
                Failed to load reports: ${error.message}
            </div>
        `;
    }
}

// Setup report form submission
function setupReportForm() {
    const reportForm = document.getElementById('add-report-form');
    if (reportForm) {
        reportForm.addEventListener('submit', handleReportSubmit);
    }
}

// Handle report form submission
async function handleReportSubmit(event) {
    event.preventDefault();
    
    const result = document.getElementById('add-report-result');
    const submitButton = event.target.querySelector('button[type="submit"]');
    const originalText = submitButton.innerHTML;
    
    // Show loading state
    submitButton.innerHTML = '<div class="spinner"></div> Saving...';
    submitButton.disabled = true;
    
    try {
        const formData = new FormData(event.target);
        const reportData = {
            report_code: formData.get('report_code'),
            report_link: formData.get('report_link'),
            email: formData.get('report_emails'),
            subject: formData.get('report_subject'),
            body_mail: formData.get('report_body'),
            report_filter: formData.get('report_filter'),
            slicer: parseInt(formData.get('report_slicer')),
            width: parseInt(formData.get('report_width')),
            height: parseInt(formData.get('report_height')),
            run_time_config: formData.get('report_run_time'),
            status: parseInt(formData.get('report_status'))
        };
        
        const response = await fetch('/api/email/reports', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(reportData)
        });
        
        const data = await response.json();
        
        if (response.ok) {
            result.className = 'result-box success';
            result.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            
            // Reload reports list
            loadReportConfigs();
            
            // Hide form after success
            setTimeout(() => {
                hideReportConfigForm();
            }, 2000);
            
            showNotification('Report configuration saved successfully!', 'success');
        } else {
            result.className = 'result-box error';
            result.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Save failed'}
            `;
        }
    } catch (error) {
        result.className = 'result-box error';
        result.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
    } finally {
        // Restore button state
        submitButton.innerHTML = originalText;
        submitButton.disabled = false;
        result.style.display = 'block';
    }
}

// Send all active reports
async function sendAllReports() {
    const result = document.getElementById('manual-execution-result');
    const button = event.target;
    const originalText = button.innerHTML;
    
    // Show loading state
    button.innerHTML = '<div class="spinner"></div> Sending...';
    button.disabled = true;
    
    try {
        const response = await fetch('/api/email/send-all', {
            method: 'POST'
        });
        
        const data = await response.json();
        
        if (response.ok) {
            result.className = 'result-box success';
            result.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            
            // Reload execution history
            loadExecutionHistory();
            
            showNotification('All reports sent successfully!', 'success');
        } else {
            result.className = 'result-box error';
            result.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Send failed'}
            `;
        }
    } catch (error) {
        result.className = 'result-box error';
        result.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
    } finally {
        // Restore button state
        button.innerHTML = originalText;
        button.disabled = false;
        result.style.display = 'block';
    }
}

// Send test email
async function sendTestEmail() {
    const result = document.getElementById('manual-execution-result');
    const button = event.target;
    const originalText = button.innerHTML;
    
    // Show loading state
    button.innerHTML = '<div class="spinner"></div> Sending...';
    button.disabled = true;
    
    try {
        const response = await fetch('/api/email/test-send', {
            method: 'POST'
        });
        
        const data = await response.json();
        
        if (response.ok) {
            result.className = 'result-box success';
            result.innerHTML = `
                <i class="fas fa-check-circle"></i>
                ${data.message}
            `;
            showNotification('Test email sent successfully!', 'success');
        } else {
            result.className = 'result-box error';
            result.innerHTML = `
                <i class="fas fa-times-circle"></i>
                ${data.detail || 'Send failed'}
            `;
        }
    } catch (error) {
        result.className = 'result-box error';
        result.innerHTML = `
            <i class="fas fa-times-circle"></i>
            Connection error: ${error.message}
        `;
    } finally {
        // Restore button state
        button.innerHTML = originalText;
        button.disabled = false;
        result.style.display = 'block';
    }
}

// Load execution history
async function loadExecutionHistory() {
    const content = document.getElementById('execution-history-content');
    content.innerHTML = '<div class="spinner"></div> Loading history...';
    
    try {
        const response = await fetch('/api/email/history');
        const data = await response.json();
        
        if (response.ok && data.history && data.history.length > 0) {
            let html = '';
            
            data.history.forEach(item => {
                const statusClass = item.status === 'success' ? 'success' : 'error';
                const statusText = item.status === 'success' ? 'Success' : 'Error';
                
                html += `
                    <div class="execution-history-item ${statusClass}">
                        <div class="execution-history-header">
                            <span class="execution-history-status ${statusClass}">${statusText}</span>
                            <span class="execution-history-time">${new Date(item.timestamp).toLocaleString()}</span>
                        </div>
                        <div class="execution-history-details">
                            <strong>Report:</strong> ${item.report_code}<br>
                            <strong>Message:</strong> ${item.message}
                        </div>
                    </div>
                `;
            });
            
            content.innerHTML = html;
        } else {
            content.innerHTML = '<p class="text-muted">No execution history available.</p>';
        }
    } catch (error) {
        content.innerHTML = `
            <div class="result-box error">
                <i class="fas fa-exclamation-triangle"></i>
                Failed to load history: ${error.message}
            </div>
        `;
    }
}

// Initialize Auto Email functions
function initializeAutoEmail() {
    setupReportForm();
    loadReportConfigs();
    loadExecutionHistory();
} 