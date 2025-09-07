# Nokia Email Configuration Guide

## Overview
This guide helps you configure the Nokia RR Mailer application to send emails using your Nokia email address: `ranjith.g_s@nokia.com`

## Nokia Email Configuration

### SMTP Settings for Nokia Email
Nokia uses Microsoft Office 365 for corporate email. Here are the SMTP settings:

- **SMTP Server**: `smtp.office365.com`
- **Port**: `587` (TLS/STARTTLS)
- **Authentication**: Required
- **Email Address**: `ranjith.g_s@nokia.com`
- **Password**: Your Nokia email password

### Configuration Steps

#### Step 1: Set Your Nokia Email Password
In the `app.py` file, update line 30:
```python
os.environ['EMAIL_PASSWORD'] = 'YOUR_NOKIA_EMAIL_PASSWORD_HERE'
```

#### Step 2: Test Email Connection
1. Start the application
2. Go to the email settings section
3. Select "Nokia" as the provider
4. Enter your Nokia email credentials
5. Click "Test Email Connection"

#### Step 3: Alternative Configuration Methods

**Method A: Environment Variables**
Set these environment variables before running:
```bash
set EMAIL_USER=ranjith.g_s@nokia.com
set EMAIL_PASSWORD=YOUR_NOKIA_PASSWORD
```

**Method B: Application Interface**
1. Use the email settings in the web interface
2. Select "Nokia" from the provider dropdown
3. Enter your credentials
4. Test the connection

**Method C: Custom SMTP**
If Nokia uses different SMTP settings:
1. Select "Custom" provider
2. Enter Nokia's SMTP server details
3. Configure port and authentication

## Troubleshooting

### Common Issues

1. **Authentication Failed**
   - Verify your Nokia email password
   - Check if you need an app-specific password
   - Ensure your account is not locked

2. **Connection Failed**
   - Check if you're on Nokia's corporate network
   - Verify firewall settings
   - Try different ports (587, 465, 25)

3. **Office 365 Specific Issues**
   - Enable SMTP AUTH in Office 365 admin center
   - Check if Modern Authentication is required
   - Verify Multi-Factor Authentication settings

### Nokia IT Support
If you encounter issues:
1. Contact Nokia IT support
2. Ask for SMTP settings for `ranjith.g_s@nokia.com`
3. Request app-specific password if needed
4. Verify Office 365 configuration

## Security Notes

- Never commit passwords to version control
- Use environment variables for sensitive data
- Consider using app-specific passwords
- Follow Nokia's IT security policies

## Testing

After configuration:
1. Send a test email to yourself
2. Verify the sender shows as `ranjith.g_s@nokia.com`
3. Check that emails are delivered successfully
4. Test with different recipients

## Current Status
- ✅ Nokia email address configured: `ranjith.g_s@nokia.com`
- ✅ Nokia SMTP settings added to application
- ⚠️ Password needs to be set in configuration
- ⚠️ Test connection to verify settings work
