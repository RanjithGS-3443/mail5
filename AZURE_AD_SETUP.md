# Azure AD Configuration Setup

## Current Issue
The application is configured with hardcoded Azure AD credentials that don't exist in the Nokia tenant:
- **Application ID**: `fed21add-d735-4056-a8e8-4f1665df36b` (Not found in Nokia tenant)
- **Tenant ID**: `5d471751-9675-428d-917b-70f44f9630b0` (May not be Nokia's tenant)

## Error Message
```
AADSTS700016: Application with identifier 'fed21add-d735-4056-a8e8-4f1665df36b' was not found in the directory 'Nokia'
```

## Solutions

### Option 1: Use Nokia's Existing Application Registration (Recommended)
Contact Nokia IT/Azure AD administrator to:
1. Get the correct Application (Client) ID for Nokia's Microsoft Graph application
2. Get the correct Tenant ID for Nokia
3. Ensure the application has `Mail.Send` permission

### Option 2: Register New Application in Nokia's Azure AD
Ask Nokia's Azure AD administrator to:
1. Register a new application in Azure AD
2. Grant the following permissions:
   - `Mail.Send` (Microsoft Graph)
   - `User.Read` (Microsoft Graph)
3. Provide you with the Application ID and Tenant ID

### Option 3: Use SMTP Instead (Current Workaround)
The application supports SMTP email sending as an alternative to Microsoft Graph. You can:
1. Use Gmail, Outlook, or corporate SMTP settings
2. Configure email credentials in the application interface
3. Disable Microsoft Graph integration

## How to Update Configuration

Once you have the correct credentials from Nokia IT:

### Method 1: Update launcher.py
```python
# In launcher.py, lines 27-29
if not os.environ.get('GRAPH_CLIENT_ID'):
    os.environ['GRAPH_CLIENT_ID'] = 'YOUR_NOKIA_APP_ID_HERE'
if not os.environ.get('GRAPH_TENANT_ID'):
    os.environ['GRAPH_TENANT_ID'] = 'YOUR_NOKIA_TENANT_ID_HERE'
```

### Method 2: Set Environment Variables
Set these environment variables before running the application:
```bash
set GRAPH_CLIENT_ID=YOUR_NOKIA_APP_ID_HERE
set GRAPH_TENANT_ID=YOUR_NOKIA_TENANT_ID_HERE
```

### Method 3: Create .env file
Create a `.env` file in the project root:
```
GRAPH_CLIENT_ID=YOUR_NOKIA_APP_ID_HERE
GRAPH_TENANT_ID=YOUR_NOKIA_TENANT_ID_HERE
```

## Testing the Configuration

1. Start the application
2. Go to the email settings section
3. Try the "Test Graph Connection" button
4. If successful, you'll see "Graph connection successful"
5. If it fails, check the error message for specific issues

## Current Status
- Microsoft Graph integration is temporarily disabled
- SMTP email functionality remains fully operational
- Contact Nokia IT to get proper Azure AD credentials
