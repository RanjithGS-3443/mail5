// Global variables to store Excel data
let excelData = null;
let currentSheetData = null;
let groupedData = null;

// DOM elements
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const sheetSelector = document.getElementById('sheetSelector');
const sheetSelect = document.getElementById('sheetSelect');
const groupBtn = document.getElementById('groupBtn');
const dataSection = document.getElementById('dataSection');
const dataTableBody = document.getElementById('dataTableBody');
const loadingSpinner = document.getElementById('loadingSpinner');

// Event listeners
document.addEventListener('DOMContentLoaded', function() {
    setupEventListeners();
});

function setupEventListeners() {
    // File input change
    fileInput.addEventListener('change', handleFileSelect);
    
    // Drag and drop events
    uploadArea.addEventListener('dragover', handleDragOver);
    uploadArea.addEventListener('dragleave', handleDragLeave);
    uploadArea.addEventListener('drop', handleDrop);
    
    // Sheet selection change
    sheetSelect.addEventListener('change', handleSheetChange);
    
    // Group button click
    groupBtn.addEventListener('click', generateGroups);
}

// Drag and drop handlers
function handleDragOver(e) {
    e.preventDefault();
    uploadArea.classList.add('dragover');
}

function handleDragLeave(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
}

function handleDrop(e) {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
    
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        handleFile(files[0]);
    }
}

// File selection handler
function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        handleFile(file);
    }
}

// Main file processing function
function handleFile(file) {
    if (!file.name.match(/\.(xlsx|xls)$/)) {
        alert('Please select a valid Excel file (.xlsx or .xls)');
        return;
    }
    
    showLoading(true);
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            excelData = workbook;
            displayFileInfo(file, workbook);
            populateSheetSelector(workbook);
            
            showLoading(false);
            showSheetSelector();
        } catch (error) {
            console.error('Error reading Excel file:', error);
            alert('Error reading Excel file. Please make sure it\'s a valid Excel file.');
            showLoading(false);
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Display file information
function displayFileInfo(file, workbook) {
    const fileName = file.name;
    const fileSize = formatFileSize(file.size);
    const sheetCount = workbook.SheetNames.length;
    
    document.getElementById('fileName').textContent = fileName;
    document.getElementById('fileSize').textContent = fileSize;
    document.getElementById('sheetCount').textContent = sheetCount;
    
    fileInfo.style.display = 'block';
}

// Format file size
function formatFileSize(bytes) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

// Populate sheet selector dropdown
function populateSheetSelector(workbook) {
    sheetSelect.innerHTML = '<option value="">Choose a sheet...</option>';
    
    workbook.SheetNames.forEach(sheetName => {
        const option = document.createElement('option');
        option.value = sheetName;
        option.textContent = sheetName;
        sheetSelect.appendChild(option);
    });
}

// Handle sheet selection change
function handleSheetChange(e) {
    const selectedSheet = e.target.value;
    
    if (selectedSheet) {
        const worksheet = excelData.Sheets[selectedSheet];
        currentSheetData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        // Enable group button
        groupBtn.disabled = false;
        
        // Hide data section if it was previously shown
        dataSection.style.display = 'none';
    } else {
        currentSheetData = null;
        groupBtn.disabled = true;
    }
}

// Generate groups based on Recruiter Name and Email
function generateGroups() {
    if (!currentSheetData || currentSheetData.length < 2) {
        alert('No data available in the selected sheet');
        return;
    }
    
    showLoading(true);
    
    // Process the data
    const processedData = processSheetData(currentSheetData);
    
    if (processedData.length === 0) {
        alert('No valid data found in the selected sheet. Please ensure the sheet contains RR data with proper headers.');
        showLoading(false);
        return;
    }
    
    // Group the data
    groupedData = groupDataByRecruiter(processedData);
    
    // Display the grouped data
    displayGroupedData(groupedData);
    
    showLoading(false);
    dataSection.style.display = 'block';
}

// Process sheet data to extract RR information
function processSheetData(sheetData) {
    const processedData = [];
    
    // Find header row (look for common RR column names)
    let headerRow = 0;
    let rrTitleCol = -1;
    let rrNoCol = -1;
    let positionsCol = -1;
    let agingCol = -1;
    let recruiterNameCol = -1;
    let recruiterEmailCol = -1;
    
    // Search for header row
    for (let i = 0; i < Math.min(10, sheetData.length); i++) {
        const row = sheetData[i];
        if (Array.isArray(row)) {
            for (let j = 0; j < row.length; j++) {
                const cellValue = String(row[j]).toLowerCase();
                if (cellValue.includes('rr title') || cellValue.includes('title')) {
                    rrTitleCol = j;
                }
                if (cellValue.includes('rr no') || cellValue.includes('requisition') || cellValue.includes('rr')) {
                    rrNoCol = j;
                }
                if (cellValue.includes('position') || cellValue.includes('no of')) {
                    positionsCol = j;
                }
                if (cellValue.includes('aging') || cellValue.includes('age')) {
                    agingCol = j;
                }
                if (cellValue.includes('recruiter') && cellValue.includes('name')) {
                    recruiterNameCol = j;
                }
                if (cellValue.includes('recruiter') && cellValue.includes('email')) {
                    recruiterEmailCol = j;
                }
            }
            
            // If we found most of the required columns, this is likely the header row
            const foundColumns = [rrTitleCol, rrNoCol, positionsCol, agingCol, recruiterNameCol, recruiterEmailCol]
                .filter(col => col !== -1).length;
            
            if (foundColumns >= 4) {
                headerRow = i;
                break;
            }
        }
    }
    
    // If we didn't find a proper header, try to use the first row
    if (headerRow === 0) {
        rrTitleCol = 2; // Assume RR Title is in column C
        rrNoCol = 1;    // Assume RR No is in column B
        positionsCol = 3; // Assume Positions is in column D
        agingCol = 4;    // Assume Aging is in column E
        recruiterNameCol = 5; // Assume Recruiter Name is in column F
        recruiterEmailCol = 6; // Assume Recruiter Email is in column G
    }
    
    // Process data rows
    for (let i = headerRow + 1; i < sheetData.length; i++) {
        const row = sheetData[i];
        if (Array.isArray(row) && row.length > 0) {
            const rrTitle = row[rrTitleCol] || '';
            const rrNo = row[rrNoCol] || '';
            const positions = row[positionsCol] || 1;
            const aging = row[agingCol] || 0;
            const recruiterName = row[recruiterNameCol] || '';
            const recruiterEmail = row[recruiterEmailCol] || '';
            
            // Only add rows with valid RR Title
            if (rrTitle && rrTitle.toString().trim() !== '') {
                processedData.push({
                    rrTitle: rrTitle.toString().trim(),
                    rrNo: rrNo.toString().trim(),
                    positions: parseInt(positions) || 1,
                    aging: parseInt(aging) || 0,
                    recruiterName: recruiterName.toString().trim(),
                    recruiterEmail: recruiterEmail.toString().trim()
                });
            }
        }
    }
    
    return processedData;
}

// Group data by Recruiter Name and Email
function groupDataByRecruiter(data) {
    const groups = {};
    
    data.forEach((item, index) => {
        const groupKey = `${item.recruiterName}_${item.recruiterEmail}`;
        
        if (!groups[groupKey]) {
            groups[groupKey] = {
                recruiterName: item.recruiterName,
                recruiterEmail: item.recruiterEmail,
                items: [],
                totalPositions: 0,
                totalRRs: 0
            };
        }
        
        groups[groupKey].items.push({
            ...item,
            siNo: index + 1
        });
        
        groups[groupKey].totalPositions += item.positions;
        groups[groupKey].totalRRs += 1;
    });
    
    // Convert to array and sort
    return Object.values(groups).sort((a, b) => {
        // Sort by Recruiter Name first, then by Email
        if (a.recruiterName !== b.recruiterName) {
            return a.recruiterName.localeCompare(b.recruiterName);
        }
        return a.recruiterEmail.localeCompare(b.recruiterEmail);
    });
}

// Display grouped data in the table
function displayGroupedData(groupedData) {
    dataTableBody.innerHTML = '';

    groupedData.forEach(group => {
        let siNo = 1;
        group.items.forEach(item => {
            const row = document.createElement('tr');
            
            // Add group styling for first item in each group
            if (group.items.indexOf(item) === 0) {
                row.classList.add('table-primary');
            }
            
            row.innerHTML = `
                <td><strong>${siNo++}</strong></td>
                <td><code>${item.rrNo}</code></td>
                <td><strong>${item.rrTitle}</strong></td>
                <td><span class="badge bg-info">${item.positions}</span></td>
                <td><span class="aging-badge">${item.aging} days</span></td>
                <td>${item.recruiterName}</td>
                <td><a href="mailto:${item.recruiterEmail}" class="text-decoration-none">${item.recruiterEmail}</a></td>
                <td>
                    <span class="group-badge">
                        Group ${group.rrTitle.substring(0, 20)}${group.rrTitle.length > 20 ? '...' : ''} (${item.aging}d)
                    </span>
                </td>
            `;
            
            dataTableBody.appendChild(row);
        });
        
        // Add a separator row between groups
        if (groupedData.indexOf(group) < groupedData.length - 1) {
            const separatorRow = document.createElement('tr');
            separatorRow.innerHTML = '<td colspan="8" class="table-secondary text-center py-2"><strong>--- Next Group ---</strong></td>';
            dataTableBody.appendChild(separatorRow);
        }
    });
}

// Show/hide loading spinner
function showLoading(show) {
    if (show) {
        loadingSpinner.style.display = 'block';
        dataSection.style.display = 'none';
    } else {
        loadingSpinner.style.display = 'none';
    }
}

// Show sheet selector
function showSheetSelector() {
    sheetSelector.style.display = 'block';
}

// Utility function to show success message
function showSuccess(message) {
    // You can implement a toast notification here
    console.log('Success:', message);
}

// Utility function to show error message
function showError(message) {
    // You can implement a toast notification here
    console.error('Error:', message);
    alert(message);
}

// Email Settings Functions
function togglePasswordVisibility() {
    const passwordInput = document.getElementById('emailPassword');
    const toggleIcon = document.getElementById('passwordToggleIcon');
    
    if (passwordInput.type === 'password') {
        passwordInput.type = 'text';
        toggleIcon.classList.remove('fa-eye');
        toggleIcon.classList.add('fa-eye-slash');
    } else {
        passwordInput.type = 'password';
        toggleIcon.classList.remove('fa-eye-slash');
        toggleIcon.classList.add('fa-eye');
    }
}

function updateEmailProviderSettings() {
    const provider = document.getElementById('emailProvider').value;
    const emailAddressHelp = document.getElementById('emailAddressHelp');
    const emailPasswordHelp = document.getElementById('emailPasswordHelp');
    const customSmtpSettings = document.getElementById('customSmtpSettings');
    const smtpServer = document.getElementById('smtpServer');
    const smtpPort = document.getElementById('smtpPort');
    
    // Reset custom SMTP settings visibility
    customSmtpSettings.style.display = 'none';
    
    switch(provider) {
        case 'gmail':
            emailAddressHelp.textContent = 'Enter your Gmail address (e.g., your.email@gmail.com)';
            emailPasswordHelp.innerHTML = '<a href="https://support.google.com/accounts/answer/185833" target="_blank" class="text-decoration-none"><i class="fas fa-info-circle me-1"></i>How to get Gmail app password?</a>';
            smtpServer.value = 'smtp.gmail.com';
            smtpPort.value = '587';
            break;
            
        case 'outlook':
            emailAddressHelp.textContent = 'Enter your Outlook/Office 365 email (e.g., your.email@outlook.com)';
            emailPasswordHelp.innerHTML = '<i class="fas fa-info-circle me-1"></i>Use your regular Outlook password or app password if 2FA is enabled';
            smtpServer.value = 'smtp-mail.outlook.com';
            smtpPort.value = '587';
            break;
            
        case 'corporate':
            emailAddressHelp.textContent = 'Enter your corporate email (e.g., your.name@nokia.com)';
            emailPasswordHelp.innerHTML = '<i class="fas fa-info-circle me-1"></i>Use your corporate email password. For Nokia, this typically uses Office 365 SMTP.';
            smtpServer.value = 'smtp.office365.com';
            smtpPort.value = '587';
            break;
            
        case 'custom':
            emailAddressHelp.textContent = 'Enter your email address';
            emailPasswordHelp.innerHTML = '<i class="fas fa-info-circle me-1"></i>Enter your email password or app password';
            customSmtpSettings.style.display = 'block';
            smtpServer.value = '';
            smtpPort.value = '';
            break;
    }
}

function saveEmailSettings() {
    const provider = document.getElementById('emailProvider').value;
    const emailAddress = document.getElementById('emailAddress').value.trim();
    const emailPassword = document.getElementById('emailPassword').value.trim();
    const smtpServer = document.getElementById('smtpServer').value.trim();
    const smtpPort = document.getElementById('smtpPort').value.trim();
    
    if (!emailAddress || !emailPassword) {
        showEmailSettingsStatus('Please fill in both email address and password', 'error');
        return;
    }
    
    // Validate email format
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(emailAddress)) {
        showEmailSettingsStatus('Please enter a valid email address', 'error');
        return;
    }
    
    // For custom SMTP, validate server and port
    if (provider === 'custom') {
        if (!smtpServer || !smtpPort) {
            showEmailSettingsStatus('Please fill in both SMTP server and port for custom configuration', 'error');
            return;
        }
    }
    
    // Save to localStorage for persistence
    const emailConfig = {
        provider: provider,
        emailAddress: emailAddress,
        emailPassword: emailPassword,
        smtpServer: smtpServer,
        smtpPort: smtpPort
    };
    
    localStorage.setItem('emailConfig', JSON.stringify(emailConfig));
    
    showEmailSettingsStatus('Email settings saved successfully!', 'success');
    
    // Update the send email functions to use these settings
    updateEmailCredentials(emailConfig);
}

function testEmailConnection() {
    const provider = document.getElementById('emailProvider').value;
    const emailAddress = document.getElementById('emailAddress').value.trim();
    const emailPassword = document.getElementById('emailPassword').value.trim();
    const smtpServer = document.getElementById('smtpServer').value.trim();
    const smtpPort = document.getElementById('smtpPort').value.trim();
    
    if (!emailAddress || !emailPassword) {
        showEmailSettingsStatus('Please save email settings first', 'error');
        return;
    }
    
    showEmailSettingsStatus('Testing email connection...', 'info');
    
    // Send a test request to the backend
    fetch('/test-email-connection', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
        },
        body: JSON.stringify({
            provider: provider,
            email_address: emailAddress,
            email_password: emailPassword,
            smtp_server: smtpServer,
            smtp_port: smtpPort
        })
    })
    .then(response => response.json())
    .then(data => {
        if (data.success) {
            showEmailSettingsStatus('Email connection test successful!', 'success');
        } else {
            showEmailSettingsStatus('Email connection test failed: ' + data.error, 'error');
        }
    })
    .catch(error => {
        console.error('Error testing email connection:', error);
        showEmailSettingsStatus('Error testing email connection', 'error');
    });
}

function showEmailSettingsStatus(message, type) {
    const statusDiv = document.getElementById('emailSettingsStatus');
    const alertClass = type === 'success' ? 'alert-success' : type === 'error' ? 'alert-danger' : 'alert-info';
    
    statusDiv.innerHTML = `
        <div class="alert ${alertClass} alert-dismissible fade show" role="alert">
            ${message}
            <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
        </div>
    `;
}

function updateEmailCredentials(emailConfig) {
    // This function will be called when sending emails to use the saved credentials
    window.currentEmailConfig = emailConfig;
}

function loadSavedEmailSettings() {
    const savedConfig = localStorage.getItem('emailConfig');
    
    if (savedConfig) {
        try {
            const emailConfig = JSON.parse(savedConfig);
            
            // Set form values
            document.getElementById('emailProvider').value = emailConfig.provider || 'gmail';
            document.getElementById('emailAddress').value = emailConfig.emailAddress || '';
            document.getElementById('emailPassword').value = emailConfig.emailPassword || '';
            document.getElementById('smtpServer').value = emailConfig.smtpServer || '';
            document.getElementById('smtpPort').value = emailConfig.smtpPort || '';
            
            // Update provider settings
            updateEmailProviderSettings();
            
            // Update credentials
            updateEmailCredentials(emailConfig);
        } catch (error) {
            console.error('Error loading saved email settings:', error);
        }
    }
}

// Load saved email settings when page loads
document.addEventListener('DOMContentLoaded', function() {
    loadSavedEmailSettings();
});

// Note: toggleEmailSettings function is defined in the HTML template
