// Global variables
let currentResults = [];
let currentCredentials = null; // Store current login credentials
let currentSessionId = null; // Store current session ID

// Initialize the page
document.addEventListener('DOMContentLoaded', function() {
    try {
        // Initialize basic functions first
        setupLoginForm();
        setupUploadForm();
        
        // Try to restore session from localStorage (with error handling)
        restoreSessionFromStorage().then(sessionRestored => {
            if (sessionRestored) {
                // If session restored, show authenticated content
                showAuthenticatedContent();
            } else {
                // If no session, show login page
                showLoginPage();
            }
        }).catch(error => {
            console.error('Session restore failed:', error);
            showLoginPage();
        });
        
        // Set default function to Login
        switchFunction('login');
    } catch (error) {
        console.error('Page initialization failed:', error);
        showLoginPage();
    }
});

// Switch between functions
function switchFunction(functionName) {
    // Check if user is authenticated for protected functions
    if (functionName !== 'login' && !currentCredentials) {
        showNotification('Please login first to access this feature', 'warning');
        switchFunction('login');
        return;
    }
    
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
    if (functionName === 'login') {
        document.getElementById('login-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="login"]').classList.add('active');
    } else if (functionName === 'rls-security') {
        document.getElementById('rls-security-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="rls-security"]').classList.add('active');
        // Load status and config when switching to RLS Security
        checkStatus();
        loadConfig();
        // Load processing history
        loadProcessingHistory();
    } else if (functionName === 'auto-email') {
        document.getElementById('auto-email-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="auto-email"]').classList.add('active');
        // Initialize Auto Email functions when switching to this tab
        initializeAutoEmail();
    } else if (functionName === 'logs') {
        document.getElementById('logs-function').style.display = 'block';
        document.querySelector('.nav-item[onclick*="logs"]').classList.add('active');
        // Initialize Logs functions when switching to this tab
        initializeLogs();
    }
}

// Show authenticated content (when user is logged in)
function showAuthenticatedContent() {
    // Show all navigation items except login
    document.getElementById('rls-security-nav').style.display = 'block';
    document.getElementById('auto-email-nav').style.display = 'block';
    document.getElementById('logs-nav').style.display = 'block';
    
    // Update login status
    updateLoginStatus();
    
    // Switch to RLS Security by default
    switchFunction('rls-security');
}

// Show login page (when user is not logged in)
function showLoginPage() {
    // Hide all navigation items except login
    document.getElementById('rls-security-nav').style.display = 'none';
    document.getElementById('auto-email-nav').style.display = 'none';
    document.getElementById('logs-nav').style.display = 'none';
    
    // Show login function
    switchFunction('login');
}

// Check system status
async function checkStatus() {
    const statusContent = document.getElementById('status-content');
    if (!statusContent) {
        console.error('Status content element not found');
        return;
    }
    
    statusContent.innerHTML = '<div class="spinner"></div> Checking system status...';
    
    try {
        const response = await fetch('/api/status');
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        }
        const data = await response.json();
        
        const statusClass = data.status === 'healthy' ? 'status-healthy' : 
                           data.status === 'warning' ? 'status-warning' : 'status-unhealthy';
        const statusIcon = data.status === 'healthy' ? 'fas fa-check-circle' : 
                          data.status === 'warning' ? 'fas fa-exclamation-triangle' : 'fas fa-times-circle';
        
        let detailsHtml = '';
        if (data.details) {
            detailsHtml = '<div class="status-details" style="margin-top: 10px; font-size: 0.9em;">';
            if (data.details.powerbi_message) {
                detailsHtml += `<div><i class="fas fa-check"></i> ${data.details.powerbi_message}</div>`;
            }
            if (data.details.powerbi_error) {
                detailsHtml += `<div><i class="fas fa-times"></i> Power BI: ${data.details.powerbi_error}</div>`;
            }
            if (data.details.security_records !== undefined) {
                detailsHtml += `<div><i class="fas fa-database"></i> Security: ${data.details.security_records} records</div>`;
            }
            if (data.details.rls_records !== undefined) {
                detailsHtml += `<div><i class="fas fa-database"></i> RLS: ${data.details.rls_records} records</div>`;
            }
            detailsHtml += '</div>';
        }
        
        statusContent.innerHTML = `
            <div style="margin-bottom: 10px;">
                <span style="color: white; font-weight: 600;">System Status:</span>
                <div class="status-indicator ${statusClass}" style="display: inline-block; margin: 0 10px;">
                    <i class="${statusIcon}"></i>
                    ${data.status.toUpperCase()}
                </div>
            </div>
            <div style="color: white; margin-bottom: 5px;">
                ${data.message}
            </div>
            <div style="color: #ccc; font-size: 0.9em;">
                Config File: ${data.config_file_exists ? '✓ Found' : '✗ Missing'} | 
                Config Loaded: ${data.config_loaded ? '✓ Yes' : '✗ No'} | 
                Power BI Service: ${data.powerbi_service === 'healthy' ? '✓ OK' : '✗ Failed'}
            </div>
            ${detailsHtml}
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
    if (!configContent) {
        console.error('Config content element not found');
        return;
    }
    
    configContent.innerHTML = '<div class="spinner"></div> Loading configuration...';
    
    try {
        const response = await fetch('/api/config');
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        }
        const data = await response.json();
        
        // Get current session info for uploaded file
        let uploadedFileInfo = '';
        try {
            const sessionResponse = await fetch('/api/session/current');
            if (sessionResponse.ok) {
                const sessionData = await sessionResponse.json();
                if (sessionData.success && sessionData.session_info.uploaded_file) {
                    const uploadTime = new Date(sessionData.session_info.uploaded_file.upload_time * 1000).toLocaleString();
                    uploadedFileInfo = `
                        <div class="config-item">
                            <span class="config-label">Uploaded File:</span>
                            <span class="config-value">${sessionData.session_info.uploaded_file.filename}</span>
                        </div>
                        <div class="config-item">
                            <span class="config-label">Uploaded By:</span>
                            <span class="config-value">${sessionData.session_info.uploaded_file.upload_user}</span>
                        </div>
                        <div class="config-item">
                            <span class="config-label">Upload Time:</span>
                            <span class="config-value">${uploadTime}</span>
                        </div>
                    `;
                }
            }
        } catch (sessionError) {
            console.warn('Could not load session info:', sessionError);
        }
        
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
            ${uploadedFileInfo}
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
    // Call logout API
    fetch('/api/session/logout', {
        method: 'POST'
    }).catch(error => {
        console.error('Logout API error:', error);
    });
    
    // Clear stored credentials and session
    currentCredentials = null;
    currentSessionId = null;
    
    // Clear localStorage
    localStorage.removeItem('rls_security_session');
    localStorage.removeItem('rls_security_credentials');
    
    // Clear any results
    const loginResult = document.getElementById('login-result');
    const processResult = document.getElementById('process-result');
    
    // Reload config to clear uploaded file info
    loadConfig();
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
    
    // Show login page
    showLoginPage();
}

// Session management functions
function saveSessionToStorage() {
    if (currentSessionId) {
        localStorage.setItem('rls_security_session', currentSessionId);
    }
    if (currentCredentials) {
        localStorage.setItem('rls_security_credentials', JSON.stringify(currentCredentials));
    }
}

async function restoreSessionFromStorage() {
    const sessionId = localStorage.getItem('rls_security_session');
    
    if (!sessionId) {
        return false;
    }
    
    try {
        const response = await fetch('/api/session/restore', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ session_id: sessionId })
        });
        
        if (!response.ok) {
            // Session expired or invalid, clear storage
            localStorage.removeItem('rls_security_session');
            localStorage.removeItem('rls_security_credentials');
            return false;
        }
        
        const data = await response.json();
        
        if (data.success) {
            currentSessionId = data.session_id;
            currentCredentials = data.session_info ? {
                server_url: data.session_info.server_url,
                username: data.session_info.user,
                password: '' // Don't restore password for security
            } : null;
            
            updateLoginStatus();
            return true;
        } else {
            // Session restore failed, clear storage
            localStorage.removeItem('rls_security_session');
            localStorage.removeItem('rls_security_credentials');
            return false;
        }
    } catch (error) {
        console.error('Session restore error:', error);
        // Clear storage on any error
        localStorage.removeItem('rls_security_session');
        localStorage.removeItem('rls_security_credentials');
        return false;
    }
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
    
    if (!loginFormSection || !loggedInSection || !currentCredentialsDiv) {
        return;
    }
    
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
            
            // Store credentials and session for future use
            currentCredentials = loginData;
            currentSessionId = data.session_id;
            
            // Save session to localStorage
            saveSessionToStorage();
            
            // Show success notification
            showNotification('Login successful!', 'success');
            
            // Show authenticated content
            showAuthenticatedContent();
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
        showNotification('Please login first to process reports', 'warning');
        switchFunction('login');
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
                    <br><small>Record ID: ${data.record_id}</small>
                </div>
            `;
            
            // Store results for display
            currentResults = data.details || [];
            displayResults();
            
            // Refresh processing history
            loadProcessingHistory();
            
            showNotification('Processing completed successfully!', 'success');
            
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

// ===== LOGS FUNCTIONS =====

function initializeLogs() {
    loadLogFiles();
}

async function loadLogFiles() {
    const logFilesList = document.getElementById('log-files-list');
    const logFileSelector = document.getElementById('log-file-selector');
    
    try {
        const response = await fetch('/api/logs/files');
        const data = await response.json();
        
        if (data.success) {
            // Update log files list
            let filesHtml = '<div class="log-files-grid">';
            data.log_files.forEach(file => {
                filesHtml += `
                    <div class="log-file-item" onclick="loadLogContent('${file.filename}', 100)">
                        <div class="log-file-name">${file.filename}</div>
                        <div class="log-file-info">
                            <span class="log-file-size">${file.size_mb} MB</span>
                            <span class="log-file-date">${new Date(file.modified).toLocaleString()}</span>
                        </div>
                    </div>
                `;
            });
            filesHtml += '</div>';
            logFilesList.innerHTML = filesHtml;
            
            // Update selector
            logFileSelector.innerHTML = '<option value="">Select a log file...</option>';
            data.log_files.forEach(file => {
                logFileSelector.innerHTML += `<option value="${file.filename}">${file.filename}</option>`;
            });
        } else {
            logFilesList.innerHTML = '<p class="text-muted">No log files found.</p>';
        }
    } catch (error) {
        logFilesList.innerHTML = `<p class="text-error">Error loading log files: ${error.message}</p>`;
    }
}

async function loadLogContent(filename, lines = 100) {
    const logContent = document.getElementById('log-content');
    logContent.innerHTML = '<div class="spinner"></div> Loading log content...';
    
    try {
        const response = await fetch(`/api/logs/content/${filename}?lines=${lines}`);
        const data = await response.json();
        
        if (data.success) {
            let contentHtml = `
                <div class="log-header">
                    <h4>${data.filename} (Last ${data.lines} lines)</h4>
                    <button onclick="loadLogContent('${filename}', ${lines + 100})" class="btn btn-sm btn-secondary">
                        <i class="fas fa-plus"></i> Load More
                    </button>
                </div>
                <div class="log-body">
            `;
            
            data.content.forEach(line => {
                // Highlight different log levels
                let lineClass = 'log-line';
                if (line.includes('ERROR') || line.includes('❌')) {
                    lineClass += ' log-error';
                } else if (line.includes('WARNING') || line.includes('⚠️')) {
                    lineClass += ' log-warning';
                } else if (line.includes('SUCCESS') || line.includes('✅')) {
                    lineClass += ' log-success';
                }
                
                contentHtml += `<div class="${lineClass}">${line}</div>`;
            });
            
            contentHtml += '</div>';
            logContent.innerHTML = contentHtml;
        } else {
            logContent.innerHTML = '<p class="text-error">Failed to load log content.</p>';
        }
    } catch (error) {
        logContent.innerHTML = `<p class="text-error">Error loading log content: ${error.message}</p>`;
    }
}

async function showActivityLogs() {
    await loadLogContent('activity.log', 100);
}

async function showErrorLogs() {
    await loadLogContent('errors.log', 100);
}

function loadSelectedLog() {
    const filename = document.getElementById('log-file-selector').value;
    const lines = parseInt(document.getElementById('log-lines').value) || 100;
    
    if (filename) {
        loadLogContent(filename, lines);
    }
}

// ===== PROCESSING HISTORY FUNCTIONS =====

async function loadProcessingHistory() {
    const historyContainer = document.getElementById('processing-history');
    const modeFilter = document.getElementById('history-mode-filter').value;
    
    try {
        const url = modeFilter ? 
            `/api/processing/history?mode=${modeFilter}` : 
            '/api/processing/history';
        
        const response = await fetch(url);
        const data = await response.json();
        
        if (data.success) {
            if (data.history && data.history.length > 0) {
                let historyHtml = `
                    <div class="history-table">
                        <div class="history-table-header">
                            <div class="history-col-mode">Mode</div>
                            <div class="history-col-status">Status</div>
                            <div class="history-col-time">Start Time</div>
                            <div class="history-col-user">User</div>
                            <div class="history-col-results">Results</div>
                            <div class="history-col-actions">Actions</div>
                        </div>
                `;
                data.history.forEach(record => {
                    const startDate = new Date(record.start_datetime).toLocaleString();
                    const statusClass = record.status === 'completed' ? 'success' : 'warning';
                    const statusIcon = record.status === 'completed' ? 'fas fa-check-circle' : 'fas fa-exclamation-triangle';
                    
                    historyHtml += `
                        <div class="history-table-row">
                            <div class="history-col-mode">
                                <span class="history-mode ${record.mode}">${record.mode.toUpperCase()}</span>
                            </div>
                            <div class="history-col-status">
                                <span class="history-status ${statusClass}">
                                    <i class="${statusIcon}"></i> ${record.status}
                                </span>
                            </div>
                            <div class="history-col-time">${startDate}</div>
                            <div class="history-col-user">${record.user}</div>
                            <div class="history-col-results">${record.success_count} success, ${record.error_count} errors</div>
                            <div class="history-col-actions">
                                <button onclick="viewProcessingLog('${record.id}')" class="btn btn-primary btn-sm">
                                    <i class="fas fa-eye"></i> View Log
                                </button>
                                <button onclick="deleteProcessingRecord('${record.id}')" class="btn btn-danger btn-sm">
                                    <i class="fas fa-trash"></i> Delete
                                </button>
                            </div>
                        </div>
                    `;
                });
                historyHtml += '</div>';
                historyContainer.innerHTML = historyHtml;
            } else {
                historyContainer.innerHTML = '<p class="text-muted">No processing history found.</p>';
            }
        } else {
            historyContainer.innerHTML = '<p class="text-error">Failed to load processing history.</p>';
        }
    } catch (error) {
        historyContainer.innerHTML = `<p class="text-error">Error loading history: ${error.message}</p>`;
    }
}

async function viewProcessingLog(recordId) {
    try {
        const response = await fetch(`/api/processing/history/${recordId}`);
        const data = await response.json();
        
        if (data.success) {
            const record = data.record;
            const startDate = new Date(record.start_datetime).toLocaleString();
            
            let logHtml = `
                <div class="processing-log-modal">
                    <div class="modal-header">
                        <h3>Processing Log - ${record.mode.toUpperCase()}</h3>
                        <button onclick="closeProcessingLog()" class="btn btn-secondary btn-sm">
                            <i class="fas fa-times"></i>
                        </button>
                    </div>
                    <div class="modal-body">
                        <div class="log-info">
                            <div><strong>Start Time:</strong> ${startDate}</div>
                            <div><strong>User:</strong> ${record.user}</div>
                            <div><strong>Status:</strong> ${record.status}</div>
                            <div><strong>Results:</strong> ${record.success_count} success, ${record.error_count} errors</div>
                        </div>
                        <div class="log-content">
                            <h4>Processing Log:</h4>
                            <div class="log-lines">
            `;
            
            record.processing_log.forEach(logLine => {
                const lineClass = logLine.startsWith('✓') ? 'log-success' : 
                                logLine.startsWith('✗') ? 'log-error' : 'log-info';
                logHtml += `<div class="log-line ${lineClass}">${logLine}</div>`;
            });
            
            logHtml += `
                            </div>
                        </div>
                    </div>
                </div>
            `;
            
            // Show modal
            showModal(logHtml);
        } else {
            showNotification('Failed to load processing log', 'error');
        }
    } catch (error) {
        showNotification(`Error loading log: ${error.message}`, 'error');
    }
}

async function deleteProcessingRecord(recordId) {
    if (!confirm('Are you sure you want to delete this processing record?')) {
        return;
    }
    
    try {
        const response = await fetch(`/api/processing/history/${recordId}`, {
            method: 'DELETE'
        });
        const data = await response.json();
        
        if (data.success) {
            showNotification('Processing record deleted successfully', 'success');
            loadProcessingHistory();
        } else {
            showNotification('Failed to delete processing record', 'error');
        }
    } catch (error) {
        showNotification(`Error deleting record: ${error.message}`, 'error');
    }
}

async function clearHistory() {
    const modeFilter = document.getElementById('history-mode-filter').value;
    const message = modeFilter ? 
        `Are you sure you want to clear all ${modeFilter} processing history?` :
        'Are you sure you want to clear all processing history?';
    
    if (!confirm(message)) {
        return;
    }
    
    try {
        const url = modeFilter ? 
            `/api/processing/history?mode=${modeFilter}` : 
            '/api/processing/history';
        
        const response = await fetch(url, {
            method: 'DELETE'
        });
        const data = await response.json();
        
        if (data.success) {
            showNotification('Processing history cleared successfully', 'success');
            loadProcessingHistory();
        } else {
            showNotification('Failed to clear processing history', 'error');
        }
    } catch (error) {
        showNotification(`Error clearing history: ${error.message}`, 'error');
    }
}

function filterHistory() {
    loadProcessingHistory();
}

function showModal(content) {
    // Create modal overlay
    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
        <div class="modal-content">
            ${content}
        </div>
    `;
    
    // Add close functionality
    modal.addEventListener('click', function(e) {
        if (e.target === modal) {
            closeModal();
        }
    });
    
    document.body.appendChild(modal);
}

function closeModal() {
    const modal = document.querySelector('.modal-overlay');
    if (modal) {
        modal.remove();
    }
}

function closeProcessingLog() {
    closeModal();
}

 