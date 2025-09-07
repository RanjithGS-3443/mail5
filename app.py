from flask import Flask, render_template, request, jsonify, send_file
from flask_cors import CORS
import pandas as pd
import numpy as np
import os
from werkzeug.utils import secure_filename
import tempfile
import json
from datetime import datetime
import logging
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import requests
import webbrowser
import urllib.parse
import subprocess
import platform
import tempfile
import os
try:
    from msal import PublicClientApplication, SerializableTokenCache
except Exception:
    PublicClientApplication = None
    SerializableTokenCache = None

# Configure logging
logging.basicConfig(level=logging.DEBUG)
logger = logging.getLogger(__name__)

# Set email credentials directly in the app
import os
# Nokia email configuration - update these with your Nokia credentials
os.environ['EMAIL_USER'] = 'ranjith.g_s@nokia.com'
os.environ['EMAIL_PASSWORD'] = ''  # Set your Nokia email password here

app = Flask(__name__)
CORS(app)  # Enable CORS for all routes
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['SECRET_KEY'] = 'your-secret-key-here'
app.config['GRAPH_CACHE_FILE'] = os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Nokia_RR_Mailer', 'msal_token_cache.json')
app.config['GRAPH_CLIENT_ID'] = os.environ.get('GRAPH_CLIENT_ID', '')
app.config['GRAPH_TENANT_ID'] = os.environ.get('GRAPH_TENANT_ID', '')

# --- Microsoft Graph helpers ---
def _ensure_dir(path: str):
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
    except Exception:
        pass

def _test_com_availability():
    """Test if COM modules are available"""
    try:
        import win32com.client
        import pythoncom
        logger.info("✅ COM modules are available")
        return True
    except ImportError as e:
        logger.error(f"❌ COM modules not available: {e}")
        return False

def _get_msal_app():
    if not PublicClientApplication:
        raise RuntimeError('MSAL not installed. Please install msal package.')
    
    # Check if Graph credentials are configured
    if not app.config['GRAPH_CLIENT_ID'] or not app.config['GRAPH_TENANT_ID']:
        raise RuntimeError('Microsoft Graph credentials not configured. Please contact Nokia IT to get proper Azure AD application credentials.')
    
    authority = f"https://login.microsoftonline.com/{app.config['GRAPH_TENANT_ID']}"
    cache = SerializableTokenCache()
    cache_path = app.config['GRAPH_CACHE_FILE']
    if cache_path and os.path.exists(cache_path):
        try:
            cache.deserialize(open(cache_path, 'r', encoding='utf-8').read())
        except Exception:
            pass
    msal_app = PublicClientApplication(app.config['GRAPH_CLIENT_ID'], authority=authority, token_cache=cache)
    return msal_app, cache, cache_path

def _save_cache(cache, cache_path):
    try:
        if cache.has_state_changed and cache_path:
            _ensure_dir(cache_path)
            with open(cache_path, 'w', encoding='utf-8') as f:
                f.write(cache.serialize())
    except Exception:
        pass

def _open_outlook_via_com(to_email: str, subject: str, html_body: str, auto_send: bool = False) -> tuple[bool, str]:
    """Try to open Outlook via COM with full HTML body preserved."""
    try:
        logger.info("Attempting to import win32com.client...")
        # Import locally to avoid hard dependency when not on Windows
        import win32com.client  # type: ignore
        logger.info("Successfully imported win32com.client")
        
        logger.info("Creating Outlook application...")
        outlook = win32com.client.Dispatch('Outlook.Application')
        logger.info("Outlook application created successfully")
        
        mail = outlook.CreateItem(0)  # olMailItem
        logger.info("Mail item created successfully")
        
        mail.To = to_email
        mail.Subject = subject
        # Preserve full HTML formatting
        mail.HTMLBody = html_body
        logger.info("Email properties set successfully")
        
        # Show the draft to the user to click Send
        if auto_send:
            logger.info("Attempting to send email automatically...")
            mail.Send()
            logger.info("Outlook COM: message sent automatically")
            return True, "Outlook message sent"
        else:
            logger.info("Displaying email for manual sending...")
            mail.Display(False)
            logger.info("Opened Outlook via COM with HTML body")
            return True, "Outlook draft opened (HTML)"
    except ImportError as e:
        logger.error(f"Outlook COM not available (pywin32 not installed): {e}")
        import traceback
        logger.error(f"Import error traceback: {traceback.format_exc()}")
        return False, "Outlook COM not available - pywin32 not installed"
    except Exception as e:
        logger.error(f"Outlook COM method failed: {e}")
        import traceback
        logger.error(f"COM error traceback: {traceback.format_exc()}")
        return False, f"Outlook COM error: {str(e)}"


def _open_outlook_via_eml(to_email: str, subject: str, html_body: str) -> tuple[bool, str]:
    """Create a temporary .eml file with HTML body and open it with the default mail client (Outlook).

    This preserves full HTML formatting even when COM is not available.
    """
    try:
        from email.message import EmailMessage
        msg = EmailMessage()
        msg['To'] = to_email
        msg['Subject'] = subject
        # Minimal From to satisfy some clients; user can adjust before sending
        msg['From'] = 'no-reply@nokia.com'
        msg.set_content('This email requires an HTML-capable client.')
        msg.add_alternative(html_body, subtype='html')

        tmp_dir = tempfile.mkdtemp(prefix='rr_mailer_')
        eml_path = os.path.join(tmp_dir, 'draft.eml')
        with open(eml_path, 'wb') as f:
            f.write(msg.as_bytes())

        if platform.system() == 'Windows':
            os.startfile(eml_path)  # type: ignore[attr-defined]
        else:
            webbrowser.open(eml_path)
        logger.info(f"Opened .eml draft at {eml_path}")
        return True, "Outlook draft opened from .eml (HTML)"
    except Exception as e:
        logger.warning(f".eml method failed: {e}")
        return False, f".eml method failed: {str(e)}"


def open_outlook_email(to_email: str, subject: str, html_body: str, from_email: str = 'ranjith.g_s@nokia.com', auto_send: bool = False):
    """Open Outlook with pre-filled email content.

    Strategy:
    1) Try Outlook COM to open a draft with full HTML (best experience)
    2) Fallback to mailto: with a plain-text body
    """
    try:
        # First try COM with HTML so formatting/table is preserved
        if platform.system() == "Windows":
            ok, msg = _open_outlook_via_com(to_email, subject, html_body, auto_send=auto_send)
            if ok:
                return True, msg

        # Second, try .eml route which preserves HTML in most clients (including Outlook)
        if auto_send:
            # Can't auto-send without COM; fail explicitly so caller can report
            return False, 'Auto-send requires Outlook COM and was not available.'
        ok, msg = _open_outlook_via_eml(to_email, subject, html_body)
        if ok:
            return True, msg

        # Convert HTML to plain text for better compatibility
        import re
        # Replace common block/line elements with newlines first
        html_body_with_breaks = re.sub(r'<\s*(br|/p|/div|/tr)\s*>', '\r\n', html_body, flags=re.IGNORECASE)
        plain_text = re.sub('<[^<]+?>', '', html_body_with_breaks)
        plain_text = plain_text.replace('&nbsp;', ' ')
        plain_text = plain_text.replace('&amp;', '&')
        plain_text = plain_text.replace('&lt;', '<')
        plain_text = plain_text.replace('&gt;', '>')
        # Normalize multiple newlines and spaces
        plain_text = re.sub(r'\r?\n\s*\r?\n+', '\r\n', plain_text)
        plain_text = re.sub(r'[ \t]+', ' ', plain_text)
        plain_text = plain_text.strip()
        
        # Create mailto URL
        mailto_params = {
            'to': to_email,
            'subject': subject,
            'body': plain_text,
            'from': from_email
        }
        
        # Build mailto URL
        mailto_url = f"mailto:{to_email}?"
        mailto_url += f"subject={urllib.parse.quote(subject)}&"
        # Encode CRLF as %0D%0A so Outlook keeps line breaks
        mailto_url += f"body={urllib.parse.quote(plain_text).replace('%0A', '%0D%0A')}"
        
        logger.info(f"Opening Outlook with mailto URL for {to_email}")
        
        # Try different methods to open Outlook
        try:
            # Method 1: Use webbrowser (works with default mail client)
            webbrowser.open(mailto_url)
            logger.info("Successfully opened mailto URL via webbrowser")
            return True, "Outlook opened with pre-filled email"
        except Exception as e:
            logger.warning(f"Webbrowser method failed: {e}")
            
        try:
            # Method 2: Try to open Outlook via start with mailto
            if platform.system() == "Windows":
                subprocess.run(['cmd', '/c', 'start', '', mailto_url], check=True)
                logger.info("Successfully opened mailto via start")
                return True, "Email client opened with pre-filled email"
        except Exception as e:
            logger.warning(f"Windows start mailto method failed: {e}")
            
        try:
            # Method 3: Use Windows start command
            if platform.system() == "Windows":
                subprocess.run(['cmd', '/c', 'start', mailto_url], check=True)
                logger.info("Successfully opened mailto via cmd")
                return True, "Email client opened with pre-filled email"
        except Exception as e:
            logger.warning(f"CMD start method failed: {e}")
            
        return False, "Could not open email client. Please copy the email content manually."
        
    except Exception as e:
        logger.error(f"Error opening Outlook email: {e}")
        return False, f"Error opening email: {str(e)}"

def copy_email_to_clipboard(to_email: str, subject: str, html_body: str):
    """Copy email content to clipboard as fallback"""
    try:
        import re
        # Convert HTML to plain text
        plain_text = re.sub('<[^<]+?>', '', html_body)
        plain_text = plain_text.replace('&nbsp;', ' ')
        plain_text = plain_text.replace('&amp;', '&')
        plain_text = plain_text.replace('&lt;', '<')
        plain_text = plain_text.replace('&gt;', '>')
        plain_text = re.sub(r'\s+', ' ', plain_text).strip()
        
        # Create formatted email content
        email_content = f"To: {to_email}\n"
        email_content += f"Subject: {subject}\n\n"
        email_content += plain_text
        
        # Try to copy to clipboard
        try:
            import pyperclip
            pyperclip.copy(email_content)
            return True, "Email content copied to clipboard"
        except ImportError:
            # Fallback: try Windows clipboard
            if platform.system() == "Windows":
                try:
                    import win32clipboard
                    win32clipboard.OpenClipboard()
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardText(email_content)
                    win32clipboard.CloseClipboard()
                    return True, "Email content copied to clipboard"
                except ImportError:
                    pass
        
        return False, "Could not copy to clipboard. Please copy manually."
        
    except Exception as e:
        logger.error(f"Error copying to clipboard: {e}")
        return False, f"Error copying to clipboard: {str(e)}"

def send_email_via_graph(to_email: str, subject: str, html_body: str):
    try:
        msal_app, cache, cache_path = _get_msal_app()
        scopes = ["Mail.Send"]
        accounts = msal_app.get_accounts()
        result = None
        if accounts:
            result = msal_app.acquire_token_silent(scopes, account=accounts[0])
        if not result:
            result = msal_app.acquire_token_interactive(scopes=scopes)
            _save_cache(cache, cache_path)
        if 'access_token' not in result:
            msg = result.get('error_description', 'Authentication failed')
            return False, msg
        token = result['access_token']
        payload = {
            'message': {
                'subject': subject,
                'body': {'contentType': 'HTML', 'content': html_body},
                'toRecipients': [{'emailAddress': {'address': to_email}}]
            }
        }
        resp = requests.post('https://graph.microsoft.com/v1.0/me/sendMail', headers={'Authorization': f'Bearer {token}'}, json=payload, timeout=30)
        if resp.status_code == 202:
            return True, None
        return False, f"Graph send failed: {resp.status_code} {resp.text}"
    except Exception as e:
        return False, f"Graph error: {e}"

@app.route('/test-graph-connection', methods=['POST'])
def test_graph_connection():
    try:
        msal_app, cache, cache_path = _get_msal_app()
        scopes = ["Mail.Send"]
        accounts = msal_app.get_accounts()
        result = None
        if accounts:
            result = msal_app.acquire_token_silent(scopes, account=accounts[0])
        if not result:
            result = msal_app.acquire_token_interactive(scopes=scopes)
            _save_cache(cache, cache_path)
        if 'access_token' in result:
            return jsonify({'success': True, 'message': 'Graph connection successful'})
        return jsonify({'success': False, 'error': result.get('error_description', 'Auth failed')}), 401
    except RuntimeError as e:
        # Handle configuration errors
        return jsonify({'success': False, 'error': str(e)}), 400
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

# Ensure upload folder exists
try:
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    logger.info(f"Upload folder created/verified: {app.config['UPLOAD_FOLDER']}")
except Exception as e:
    logger.error(f"Error creating upload folder: {e}")

# Allowed file extensions
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def process_excel_data(file_path):
    """Process Excel file and return sheet information and data"""
    try:
        logger.info(f"Processing Excel file: {file_path}")
        
        # Check if file exists
        if not os.path.exists(file_path):
            logger.error(f"File not found: {file_path}")
            return {'error': 'File not found'}
        
        # Read Excel file
        excel_file = pd.ExcelFile(file_path)
        sheets_info = {}
        try:
            for sheet_name in excel_file.sheet_names:
                try:
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    # Clean NaN values before converting to JSON
                    df_clean = df.fillna('')  # Replace NaN with empty string
                    # Convert sample data to clean format
                    sample_data = []
                    for _, row in df_clean.head(5).iterrows():
                        clean_row = {}
                        for col in df_clean.columns:
                            value = row[col]
                            # Convert numpy/pandas types to Python types
                            if pd.isna(value):
                                clean_row[str(col)] = ''
                            elif isinstance(value, (np.integer, np.floating)):
                                clean_row[str(col)] = float(value) if isinstance(value, np.floating) else int(value)
                            else:
                                clean_row[str(col)] = str(value)
                        sample_data.append(clean_row)
                    sheets_info[sheet_name] = {
                        'columns': df.columns.tolist(),
                        'rows': len(df),
                        'sample_data': sample_data
                    }
                    logger.info(f"Sheet {sheet_name}: {len(df)} rows, {len(df.columns)} columns")
                except Exception as e:
                    logger.error(f"Error processing sheet {sheet_name}: {e}")
                    sheets_info[sheet_name] = {
                        'error': str(e),
                        'columns': [],
                        'rows': 0,
                        'sample_data': []
                    }
            return sheets_info
        finally:
            excel_file.close()
    except Exception as e:
        logger.error(f"Error processing Excel file: {e}")
        return {'error': f'Error processing Excel file: {str(e)}'}

def group_data_by_recruiter(df):
    """Group data by recruiter name and email"""
    return group_data_by_type(df, 'recruiter')

def group_data_by_manager(df):
    """Group data by hiring manager name and email"""
    return group_data_by_type(df, 'manager')

def group_data_by_type(df, group_type):
    """Group data by either recruiter or hiring manager"""
    try:
        logger.info(f"Grouping data with {len(df)} rows")
        
        # Find relevant columns
        if group_type == 'recruiter':
            group_name_col = None
            group_email_col = None
        else:  # manager
            group_name_col = None
            group_email_col = None
            
        rr_title_col = None
        rr_no_col = None
        positions_col = None
        l2_approval_date_col = None
        # Additional recruiter metrics
        active_application_col = None
        internal_submission_col = None
        external_submission_col = None
        total_application_col = None
        
        # First pass: Look for exact matches with highest priority
        for col in df.columns:
            col_str = str(col).upper()
            col_lower = str(col).lower()
            logger.info(f"Checking column: {col} -> {col_lower}")
            
            # Highest priority: Exact matches
            if group_type == 'recruiter':
                if 'RECRUITER NAME' in col_str:
                    group_name_col = col
                    logger.info(f"Found recruiter name column (exact): {col}")
                elif 'RECRUITER EMAIL' in col_str:
                    group_email_col = col
                    logger.info(f"Found recruiter email column (exact): {col}")
            else:  # manager
                if 'HIRING MANAGER NAME' in col_str:
                    group_name_col = col
                    logger.info(f"Found hiring manager name column (exact): {col}")
                elif 'HIRING MANAGER EMAIL' in col_str:
                    group_email_col = col
                    logger.info(f"Found hiring manager email column (exact): {col}")
                    
            if 'REQUISITION TITLE' in col_str:
                rr_title_col = col
                logger.info(f"Found RR title column (exact): {col}")
            elif 'REQUISITION NUMBER' in col_str:
                rr_no_col = col
                logger.info(f"Found RR number column (exact): {col}")
            elif 'L2 APPROVAL UPDATE DATE' in col_str:
                l2_approval_date_col = col
                logger.info(f"Found L2 approval date column (exact): {col}")
            elif 'HIRE COUNT' in col_str or 'OPENINGS' in col_str:
                positions_col = col
                logger.info(f"Found positions column (exact): {col}")
            elif 'ACTIVE APPLICATION COUNT' in col_str:
                active_application_col = col
                logger.info(f"Found active application count (exact): {col}")
            elif 'INTERNAL SUBMISSION COUNT' in col_str:
                internal_submission_col = col
                logger.info(f"Found internal submission count (exact): {col}")
            elif 'EXTERNAL SUBMISSION COUNT' in col_str:
                external_submission_col = col
                logger.info(f"Found external submission count (exact): {col}")
            elif 'TOTAL APPLICATION COUNT' in col_str:
                total_application_col = col
                logger.info(f"Found total application count (exact): {col}")
        
        # Second pass: Look for partial matches only if exact matches not found
        if not group_name_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if group_type == 'recruiter':
                    if 'recruiter' in col_lower and 'name' in col_lower:
                        group_name_col = col
                        logger.info(f"Found recruiter name column (partial): {col}")
                        break
                else:  # manager
                    if 'hiring' in col_lower and 'manager' in col_lower and 'name' in col_lower:
                        group_name_col = col
                        logger.info(f"Found hiring manager name column (partial): {col}")
                        break
        if not group_email_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if group_type == 'recruiter':
                    if 'recruiter' in col_lower and 'email' in col_lower:
                        group_email_col = col
                        logger.info(f"Found recruiter email column (partial): {col}")
                        break
                else:  # manager
                    if 'hiring' in col_lower and 'manager' in col_lower and 'email' in col_lower:
                        group_email_col = col
                        logger.info(f"Found hiring manager email column (partial): {col}")
                        break
        if not rr_title_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'requisition' in col_lower and 'title' in col_lower:
                    rr_title_col = col
                    logger.info(f"Found RR title column (partial): {col}")
                    break
        if not rr_no_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'requisition' in col_lower and 'number' in col_lower:
                    rr_no_col = col
                    logger.info(f"Found RR number column (partial): {col}")
                    break
        if not positions_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if ('position' in col_lower and 'replacement' not in col_lower) or 'no of' in col_lower or 'count' in col_lower:
                    positions_col = col
                    logger.info(f"Found positions column (partial): {col}")
                    break
        if not active_application_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'active' in col_lower and 'application' in col_lower and 'count' in col_lower:
                    active_application_col = col
                    logger.info(f"Found active application count (partial): {col}")
                    break
        if not internal_submission_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'internal' in col_lower and 'submission' in col_lower and 'count' in col_lower:
                    internal_submission_col = col
                    logger.info(f"Found internal submission count (partial): {col}")
                    break
        if not external_submission_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'external' in col_lower and 'submission' in col_lower and 'count' in col_lower:
                    external_submission_col = col
                    logger.info(f"Found external submission count (partial): {col}")
                    break
        if not total_application_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'total' in col_lower and 'application' in col_lower and 'count' in col_lower:
                    total_application_col = col
                    logger.info(f"Found total application count (partial): {col}")
                    break
        if not l2_approval_date_col:
            for col in df.columns:
                col_lower = str(col).lower()
                if 'l2' in col_lower and 'approval' in col_lower and 'date' in col_lower:
                    l2_approval_date_col = col
                    logger.info(f"Found L2 approval date column (partial): {col}")
                    break
        
        logger.info(f"Found columns: group_name={group_name_col}, group_email={group_email_col}, rr_title={rr_title_col}, rr_no={rr_no_col}, positions={positions_col}, l2_approval_date={l2_approval_date_col}, active_app={active_application_col}, internal_sub={internal_submission_col}, external_sub={external_submission_col}, total_app={total_application_col}")
        
        # If columns not found, try to find them by partial matches
        if not group_name_col:
            for col in df.columns:
                if group_type == 'recruiter':
                    if 'recruiter' in str(col).lower():
                        group_name_col = col
                        break
                else:  # manager
                    if 'hiring' in str(col).lower() and 'manager' in str(col).lower():
                        group_name_col = col
                        break
        if not group_email_col:
            for col in df.columns:
                if group_type == 'recruiter':
                    if 'email' in str(col).lower() and 'recruiter' in str(col).lower():
                        group_email_col = col
                        break
                else:  # manager
                    if 'email' in str(col).lower() and 'hiring' in str(col).lower() and 'manager' in str(col).lower():
                        group_email_col = col
                        break
        if not rr_title_col:
            for col in df.columns:
                if 'title' in str(col).lower():
                    rr_title_col = col
                    break
        if not rr_no_col:
            for col in df.columns:
                if 'requisition' in str(col).lower() or 'rr' in str(col).lower():
                    rr_no_col = col
                    break
        if not positions_col:
            for col in df.columns:
                if 'position' in str(col).lower() and 'replacement' not in str(col).lower():
                    positions_col = col
                    break
        if not l2_approval_date_col:
            for col in df.columns:
                if 'l2' in str(col).lower() and 'approval' in str(col).lower():
                    l2_approval_date_col = col
                    break
        
        # Log all available columns for debugging
        logger.info("All available columns:")
        for i, col in enumerate(df.columns):
            logger.info(f"  {i}: {col}")
        
        # If still not found, use specific column indices based on typical Excel structure
        if not group_name_col:
            if group_type == 'recruiter':
                # Look for RECRUITER NAME column
                for col in df.columns:
                    if 'RECRUITER NAME' in str(col).upper():
                        group_name_col = col
                        logger.info(f"Found recruiter name by exact match: {col}")
                        break
            else:  # manager
                # Look for HIRING MANAGER NAME column
                for col in df.columns:
                    if 'HIRING MANAGER NAME' in str(col).upper():
                        group_name_col = col
                        logger.info(f"Found hiring manager name by exact match: {col}")
                        break
        if not group_email_col:
            if group_type == 'recruiter':
                # Look for RECRUITER EMAIL column
                for col in df.columns:
                    if 'RECRUITER EMAIL' in str(col).upper():
                        group_email_col = col
                        logger.info(f"Found recruiter email by exact match: {col}")
                        break
            else:  # manager
                # Look for HIRING MANAGER EMAIL column
                for col in df.columns:
                    if 'HIRING MANAGER EMAIL' in str(col).upper():
                        group_email_col = col
                        logger.info(f"Found hiring manager email by exact match: {col}")
                        break
        if not rr_title_col:
            # Look for REQUISITION TITLE column
            for col in df.columns:
                if 'REQUISITION TITLE' in str(col).upper():
                    rr_title_col = col
                    logger.info(f"Found RR title by exact match: {col}")
                    break
        if not rr_no_col:
            # First priority: Look for REQUISITION NUMBER column
            for col in df.columns:
                if 'REQUISITION NUMBER' in str(col).upper():
                    rr_no_col = col
                    logger.info(f"Found RR number by exact match: {col}")
                    break
            # Second priority: Look for any column with "NUMBER" in it
            if not rr_no_col:
                for col in df.columns:
                    if 'NUMBER' in str(col).upper() and 'REQUISITION' in str(col).upper():
                        rr_no_col = col
                        logger.info(f"Found RR number by number keyword: {col}")
                        break
            # Last resort: Use REQUISITION URL as fallback
            if not rr_no_col:
                for col in df.columns:
                    if 'REQUISITION URL' in str(col).upper():
                        rr_no_col = col
                        logger.info(f"Found RR number by URL fallback: {col}")
                        break
        if not positions_col:
            # Look for HIRE COUNT or OPENINGS column
            for col in df.columns:
                if any(keyword in str(col).upper() for keyword in ['HIRE COUNT', 'OPENINGS']):
                    positions_col = col
                    logger.info(f"Found positions by exact match: {col}")
                    break
        if not active_application_col:
            for col in df.columns:
                if 'ACTIVE APPLICATION COUNT' in str(col).upper():
                    active_application_col = col
                    logger.info(f"Found active application count by exact match: {col}")
                    break
        if not internal_submission_col:
            for col in df.columns:
                if 'INTERNAL SUBMISSION COUNT' in str(col).upper():
                    internal_submission_col = col
                    logger.info(f"Found internal submission count by exact match: {col}")
                    break
        if not external_submission_col:
            for col in df.columns:
                if 'EXTERNAL SUBMISSION COUNT' in str(col).upper():
                    external_submission_col = col
                    logger.info(f"Found external submission count by exact match: {col}")
                    break
        if not total_application_col:
            for col in df.columns:
                if 'TOTAL APPLICATION COUNT' in str(col).upper():
                    total_application_col = col
                    logger.info(f"Found total application count by exact match: {col}")
                    break
        if not l2_approval_date_col:
            # Look for L2 APPROVAL UPDATE DATE column
            for col in df.columns:
                if 'L2 APPROVAL UPDATE DATE' in str(col).upper():
                    l2_approval_date_col = col
                    logger.info(f"Found L2 approval date by exact match: {col}")
                    break
        
        # If still not found, use default positions
        if not group_name_col:
            if group_type == 'recruiter':
                group_name_col = df.columns[14] if len(df.columns) > 14 else df.columns[0]  # RECRUITER NAME
            else:  # manager
                group_name_col = df.columns[17] if len(df.columns) > 17 else df.columns[0]  # HIRING MANAGER NAME
        if not group_email_col:
            if group_type == 'recruiter':
                group_email_col = df.columns[15] if len(df.columns) > 15 else df.columns[0]  # RECRUITER EMAIL
            else:  # manager
                group_email_col = df.columns[18] if len(df.columns) > 18 else df.columns[0]  # HIRING MANAGER EMAIL
        if not rr_title_col:
            rr_title_col = df.columns[2] if len(df.columns) > 2 else df.columns[0]
        if not rr_no_col:
            rr_no_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]
        if not positions_col:
            # Look for columns that might contain position counts
            for col in df.columns:
                col_lower = str(col).lower()
                if any(keyword in col_lower for keyword in ['hire', 'opening', 'count', 'position']):
                    positions_col = col
                    break
            if not positions_col:
                positions_col = df.columns[3] if len(df.columns) > 3 else df.columns[0]
        if not l2_approval_date_col:
            # Look for columns that might contain L2 approval date information
            for col in df.columns:
                col_lower = str(col).lower()
                if any(keyword in col_lower for keyword in ['l2', 'approval', 'date']):
                    l2_approval_date_col = col
                    break
            if not l2_approval_date_col:
                l2_approval_date_col = df.columns[4] if len(df.columns) > 4 else df.columns[0]
        
        # Clean and process data
        processed_data = []
        for index, row in df.iterrows():
            try:
                group_name = str(row[group_name_col]).strip() if pd.notna(row[group_name_col]) else ''
                group_email = str(row[group_email_col]).strip() if pd.notna(row[group_email_col]) else ''
                rr_title = str(row[rr_title_col]).strip() if pd.notna(row[rr_title_col]) else ''
                rr_no = str(row[rr_no_col]).strip() if pd.notna(row[rr_no_col]) else ''
                
                # Handle positions - try to convert to int, default to 1
                try:
                    positions_val = row[positions_col]
                    if pd.notna(positions_val):
                        if isinstance(positions_val, (int, float)):
                            positions = int(positions_val)
                        else:
                            positions_str = str(positions_val).strip()
                            # Skip if it looks like an email or non-numeric
                            if '@' in positions_str or not positions_str.replace('.', '').replace('-', '').isdigit():
                                positions = 1
                            else:
                                positions = int(float(positions_str))
                    else:
                        positions = 1
                except:
                    positions = 1
                
                # Helper to parse integer-like values safely for counts
                def _parse_int(value, default_val=0):
                    try:
                        if pd.isna(value):
                            return default_val
                        if isinstance(value, (int, float)):
                            return int(value)
                        value_str = str(value).strip()
                        if value_str == '':
                            return default_val
                        value_str = value_str.replace(',', '')
                        if not value_str.replace('-', '').replace('.', '').isdigit():
                            return default_val
                        return int(float(value_str))
                    except Exception:
                        return default_val

                # Calculate aging based on L2 approval date
                try:
                    l2_date_val = row[l2_approval_date_col]
                    if pd.notna(l2_date_val):
                        try:
                            from datetime import datetime, date
                            # Convert the l2_date_val to string if it's not already
                            l2_date_str = str(l2_date_val).strip()

                            # Parse the date string in DD/MM/YYYY HH:MM:SS format
                            if '/' in l2_date_str:
                                # Split date and time
                                date_part = l2_date_str.split(' ')[0]
                                day, month, year = map(int, date_part.split('/'))
                                l2_date = date(year, month, day)

                                # Get current date (without time)
                                current_date = date(2025, 9, 1)  # Hardcoded to September 1, 2025

                                # Calculate the difference in days
                                aging = (current_date - l2_date).days
                                aging = max(0, aging)  # Ensure non-negative

                                logger.info(f"Row {index}: L2 date={l2_date}, Current date={current_date}, Aging={aging} days")
                            else:
                                aging = 0
                                logger.warning(f"Invalid date format: {l2_date_str}")
                        except Exception as e:
                            logger.error(f"Error parsing date {l2_date_val}: {str(e)}")
                            aging = 0
                    else:
                        aging = 0
                except Exception as e:
                    logger.error(f"Error in aging calculation: {e}")
                    aging = 0
                
                # New counts
                active_applications = _parse_int(row[active_application_col]) if active_application_col is not None else 0
                internal_submissions = _parse_int(row[internal_submission_col]) if internal_submission_col is not None else 0
                external_submissions = _parse_int(row[external_submission_col]) if external_submission_col is not None else 0
                total_applications = _parse_int(row[total_application_col]) if total_application_col is not None else 0
                if total_applications == 0:
                    if internal_submissions or external_submissions:
                        total_applications = internal_submissions + external_submissions
                    elif active_applications:
                        total_applications = active_applications
                openings_left = max(0, positions - total_applications)

                # Only add rows with valid group name and RR title
                if group_name and rr_title and group_name != 'nan' and rr_title != 'nan':
                    if group_type == 'recruiter':
                        processed_data.append({
                            'recruiter_name': group_name,
                            'recruiter_email': group_email,
                            'manager_name': '',
                            'manager_email': '',
                            'rr_title': rr_title,
                            'rr_no': rr_no,
                            'positions': positions,
                            'aging': aging,
                            'si_no': index + 1,
                            'active_application_count': active_applications,
                            'internal_submission_count': internal_submissions,
                            'external_submission_count': external_submissions,
                            'total_application_count': total_applications,
                            'openings_left_count': openings_left
                        })
                    else:  # manager
                        # For manager groups, we also need to capture recruiter info from the same row
                        recruiter_name = ''
                        recruiter_email = ''
                        
                        # Try to find recruiter columns in the same row
                        for col in df.columns:
                            col_str = str(col).upper()
                            if 'RECRUITER NAME' in col_str:
                                recruiter_name = str(row[col]).strip() if pd.notna(row[col]) else ''
                            elif 'RECRUITER EMAIL' in col_str:
                                recruiter_email = str(row[col]).strip() if pd.notna(row[col]) else ''
                        
                        processed_data.append({
                            'recruiter_name': recruiter_name,
                            'recruiter_email': recruiter_email,
                            'manager_name': group_name,
                            'manager_email': group_email,
                            'rr_title': rr_title,
                            'rr_no': rr_no,
                            'positions': positions,
                            'aging': aging,
                            'si_no': index + 1,
                            'active_application_count': active_applications,
                            'internal_submission_count': internal_submissions,
                            'external_submission_count': external_submissions,
                            'total_application_count': total_applications,
                            'openings_left_count': openings_left
                        })
            except Exception as e:
                logger.warning(f"Error processing row {index}: {e}")
                continue
        
        logger.info(f"Processed {len(processed_data)} valid rows")
        
        # Group by type
        groups = {}
        for item in processed_data:
            if group_type == 'recruiter':
                group_key = f"{item['recruiter_name']}_{item['recruiter_email']}"
                group_name = item['recruiter_name']
                group_email = item['recruiter_email']
            else:  # manager
                group_key = f"{item['manager_name']}_{item['manager_email']}"
                group_name = item['manager_name']
                group_email = item['manager_email']
            
            if group_key not in groups:
                if group_type == 'recruiter':
                    groups[group_key] = {
                        'recruiter_name': group_name,
                        'recruiter_email': group_email,
                        'manager_name': '',
                        'manager_email': '',
                        'items': [],
                        'total_positions': 0,
                        'total_rrs': 0
                    }
                else:  # manager
                    groups[group_key] = {
                        'recruiter_name': item.get('recruiter_name', ''),
                        'recruiter_email': item.get('recruiter_email', ''),
                        'manager_name': group_name,
                        'manager_email': group_email,
                        'items': [],
                        'total_positions': 0,
                        'total_rrs': 0
                    }
            
            groups[group_key]['items'].append(item)
            groups[group_key]['total_positions'] += item['positions']
            groups[group_key]['total_rrs'] += 1
        
        # Convert to list and sort
        grouped_data = list(groups.values())
        if group_type == 'recruiter':
            grouped_data.sort(key=lambda x: (x['recruiter_name'], x['recruiter_email']))
            logger.info(f"Created {len(grouped_data)} recruiter groups")
            return {
                'success': True,
                'data': grouped_data,
                'total_recruiters': len(grouped_data),
                'total_managers': 0,
                'total_positions': sum(group['total_positions'] for group in grouped_data),
                'total_rrs': sum(group['total_rrs'] for group in grouped_data)
            }
        else:  # manager
            grouped_data.sort(key=lambda x: (x['manager_name'], x['manager_email']))
            logger.info(f"Created {len(grouped_data)} manager groups")
            return {
                'success': True,
                'data': grouped_data,
                'total_recruiters': 0,
                'total_managers': len(grouped_data),
                'total_positions': sum(group['total_positions'] for group in grouped_data),
                'total_rrs': sum(group['total_rrs'] for group in grouped_data)
            }
        
    except Exception as e:
        logger.error(f"Error grouping data: {e}")
        return {
            'success': False,
            'error': f'Error grouping data: {str(e)}'
        }

def render_group_html(group, group_type='recruiter'):
    """Render a plain HTML table for a single recruiter or manager group using stored templates."""

    # Generate table HTML for the group
    table_html = generate_table_html(group, group_type)
    
    # Get sender email from environment variables
    smtp_user = os.environ.get('EMAIL_USER', '')
    # Convert email to a proper name (e.g., rgs961742@gmail.com -> Rgs)
    sender_name = smtp_user.split('@')[0].replace('.', ' ').title()

    # Get group info based on type
    if group_type == 'recruiter':
        group_name = group['recruiter_name']
        group_email = group['recruiter_email']
    else:
        group_name = group['manager_name']
        group_email = group['manager_email']
    
    # Get template
    template = email_content_templates[group_type]
    
    # Format the template
    body = template['body'].format(
        group_name=group_name,
        group_email=group_email,
        total_rrs=group.get('total_rrs', 0),
        total_positions=group.get('total_positions', 0),
        table_html=table_html,
        sender_name=sender_name
    )
    
    return body

def send_email_via_smtp(to_email: str, subject: str, html_body: str, email_config: dict = None):
    """Send an HTML email using SMTP. Uses provided email configuration or falls back to env vars.

    Returns a tuple: (success: bool, error_message: Optional[str])
    """
    # Use provided email config or fall back to environment variables
    if not email_config:
        # Fallback to old environment variables for backward compatibility
        smtp_user = os.environ.get('EMAIL_USER')
        smtp_pass = os.environ.get('EMAIL_PASSWORD')
        provider = 'gmail'
        smtp_server = 'smtp.gmail.com'
        smtp_port = 587
    else:
        smtp_user = email_config.get('email_address')
        smtp_pass = email_config.get('email_password')
        provider = email_config.get('provider', 'gmail')
        smtp_server = email_config.get('smtp_server')
        smtp_port = email_config.get('smtp_port')

        # If no custom SMTP server provided, use predefined settings
        if not smtp_server or not smtp_port:
            smtp_configs = {
                'gmail': ('smtp.gmail.com', 587),
                'outlook': ('smtp-mail.outlook.com', 587),
                'corporate': ('smtp.office365.com', 587),
                'nokia': ('smtp.office365.com', 587)  # Nokia uses Office 365
            }
            smtp_server, smtp_port = smtp_configs.get(provider, ('smtp.gmail.com', 587))

        # Ensure smtp_port is an int
        try:
            smtp_port = int(smtp_port)
        except Exception:
            # Fallback to provider default if conversion fails
            default_ports = {
                'gmail': 587,
                'outlook': 587,
                'corporate': 587
            }
            smtp_port = default_ports.get(provider, 587)
    
    logger.info(f"Attempting to send email to {to_email}")
    logger.info(f"SMTP User: {smtp_user}")
    logger.info(f"SMTP Server: {smtp_server}:{smtp_port}")
    logger.info(f"SMTP Pass: {'*' * len(smtp_pass) if smtp_pass else 'None'}")
    
    if not smtp_user or not smtp_pass:
        msg = 'SMTP credentials not provided and not set in environment (EMAIL_USER / EMAIL_PASSWORD).'
        logger.error(msg)
        return False, msg
    
    try:
        msg = MIMEMultipart('alternative')
        msg['Subject'] = subject
        msg['From'] = smtp_user
        msg['To'] = to_email
        msg.attach(MIMEText(html_body, 'html'))
        
        logger.info(f"Connecting to {smtp_server}:{smtp_port}...")
        context = ssl.create_default_context()

        # Decide TLS mode based on port
        if smtp_port in (587, 25):
            # STARTTLS
            with smtplib.SMTP(smtp_server, smtp_port) as server:
                server.ehlo()
                server.starttls(context=context)
                server.ehlo()
                logger.info(f"Logging in with {smtp_user}...")
                server.login(smtp_user, smtp_pass)
                logger.info(f"Sending email...")
                server.sendmail(smtp_user, [to_email], msg.as_string())
        elif smtp_port == 465:
            # Implicit SSL
            with smtplib.SMTP_SSL(smtp_server, smtp_port, context=context) as server:
                logger.info(f"Logging in with {smtp_user}...")
                server.login(smtp_user, smtp_pass)
                logger.info(f"Sending email...")
                server.sendmail(smtp_user, [to_email], msg.as_string())
        else:
            # Fallback: try STARTTLS
            with smtplib.SMTP(smtp_server, smtp_port) as server:
                try:
                    server.starttls(context=context)
                except Exception:
                    logger.warning("STARTTLS not supported or failed; proceeding without TLS (not recommended)")
                logger.info(f"Logging in with {smtp_user}...")
                server.login(smtp_user, smtp_pass)
                logger.info(f"Sending email...")
                server.sendmail(smtp_user, [to_email], msg.as_string())

        logger.info(f"Email sent successfully to {to_email}")
        return True, None
    except smtplib.SMTPAuthenticationError as e:
        msg = 'Authentication failed: invalid email or app password.'
        logger.error(f"{msg} Details: {e}")
        return False, msg
    except smtplib.SMTPConnectError as e:
        msg = f'Connection failed: {e}'
        logger.error(msg)
        return False, msg
    except smtplib.SMTPRecipientsRefused as e:
        msg = 'Recipient address refused by server.'
        logger.error(f"{msg} Details: {e}")
        return False, msg
    except Exception as e:
        msg = f'Unexpected SMTP error: {e}'
        logger.error(f"Failed to send email to {to_email}: {e}")
        logger.error(f"Error type: {type(e).__name__}")
        return False, msg

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/test')
def test():
    """Simple test endpoint to verify API is working"""
    response = jsonify({
        'success': True,
        'message': 'API is working',
        'timestamp': datetime.now().isoformat()
    })
    response.headers['Content-Type'] = 'application/json'
    response.headers['Access-Control-Allow-Origin'] = '*'
    return response

@app.route('/existing_files')
def get_existing_files():
    """Get list of existing uploaded files"""
    try:
        files_list = []
        for file_id, file_path in uploaded_files.items():
            if os.path.exists(file_path):
                file_size = os.path.getsize(file_path)
                file_info = {
                    'file_id': file_id,
                    'filename': file_id,
                    'file_size': file_size,
                    'upload_date': datetime.fromtimestamp(os.path.getctime(file_path)).strftime('%Y-%m-%d %H:%M:%S')
                }
                files_list.append(file_info)
        
        return jsonify({
            'success': True,
            'files': files_list
        })
    except Exception as e:
        logger.error(f"Error getting existing files: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

# Global variable to store uploaded files persistently
uploaded_files = {}

# Global variable to store email content templates
email_content_templates = {
    'recruiter': {
        'subject': 'RR Summary | {group_name} | {total_rrs} RRs, {total_positions} positions',
        'body': '''<html>
<body style="font-family: Arial, sans-serif; font-size: 10px; line-height: 1.1;">
    <h2 style="margin: 0; padding: 0;">RR Summary for {group_name}</h2>
    <p style="margin: 0; padding: 0;"><strong>Email:</strong> {group_email}</p>
    <p style="margin: 0; padding: 0;"><strong>Total RRs:</strong> {total_rrs} | <strong>Total Positions:</strong> {total_positions}</p>
    <p style="margin: 0; padding: 0;"><strong>We are eager to explore ways to collaborate more effectively and become a valuable partner in your success. Understanding Nokia and BG's specific priorities is crucial for us, and we are actively seeking mechanisms to strengthen our connection and focus on these priorities. We have developed an automation tool to provide updates on current priorities and position summaries</strong></p><ol style="margin: 0; padding-left: 20px;">
      <li style="margin: 0; padding: 0;"><strong>Diversity Focus:</strong> We are committed to partnering with you to achieve Nokia and BG's diversity hiring goals. Your close support is essential to our success in this shared endeavour.</li><li style="margin: 0; padding: 0;"><strong>Recruitment Reviews:</strong> Regular reviews are essential to track progress, share best practices, and discuss market trends. We recommend including technical team members in these reviews at least quarterly. Your TA Partner can help facilitate these meetings.</li><li style="margin: 0; padding: 0;"><strong>Diversity Interview Panels:</strong> We encourage the formation of diverse interview panels, including female team members, to promote inclusive hiring practices.</li><li style="margin: 0; padding: 0;"><strong>Job Postings:</strong> Professionally designed job postings are crucial for attracting top talent. We request your support in collaborating with your TA Partner to ensure effective job postings.</li><li style="margin: 0; padding: 0;"><strong>Application Review:</strong> We encourage you to collaborate closely with your TA Partner to for the application screening process. Your TA Partner can assist in identifying and shortlisting qualified candidates.</li><li style="margin: 0; padding: 0;"><strong>Employee Referrals:</strong> Employee referrals are a valuable source of top talent. We request your support in encouraging employees to refer candidates through NokiaMe, following Nokia's employee referral guidelines. Your TA Partner can provide further details on the policy and guidance.</li><li style="margin: 0; padding: 0;"><strong>RR Summary:</strong> Please review the below mentioned summary of open positions, paying close attention to the age of the Requisition Requests (RRs). RRs are valid for 180 days from approval. Your TA Partner is available to assist with any support needed.</li>
    </ol>
    {table_html}
    <p style="margin: 8px 0;">&nbsp;</p>
    <p style="margin: 0; padding: 0;">Please let me know if you have any questions or need further clarification on any the above priorities. I am committed to working collaboratively to achieve our shared goals.</p>
    <p style="margin: 8px 0;">&nbsp;</p>
    <p style="margin: 0; padding: 0;"><strong>Regards,</strong></p>
    <p style="margin: 0; padding: 0;">{sender_name} (Nokia)</p>
</body>
</html>'''
    },
    'manager': {
        'subject': 'RR Summary | {group_name} | {total_rrs} RRs, {total_positions} positions',
        'body': '''<html>
<body style="font-family: Arial, sans-serif; font-size: 10px; line-height: 1.1;">
    <h2 style="margin: 0; padding: 0;">RR Summary for {group_name}</h2>
    <p style="margin: 0; padding: 0;"><strong>Email:</strong> {group_email}</p>
    <p style="margin: 0; padding: 0;"><strong>Total RRs:</strong> {total_rrs} | <strong>Total Positions:</strong> {total_positions}</p>
    <p style="margin: 0; padding: 0;"><strong>Dear {group_name}, Seasonal Greetings!</strong></p>
    <p style="margin: 0; padding: 0;">Below are the list of RR your are a TAP partner to support the hiring manager.</p>
    {table_html}
    <p style="margin: 8px 0;">&nbsp;</p>
    <p style="margin: 0; padding: 0;">We understand you are actively working with the hiring manager. We suggest having a close watch on the RR aging and plan the activities accordingly partnering with the TAP. The RR is valid for 180 days. If the RR is aged 180 days, we need to cancel the RR. In case you want to fill the position, please create another RR, after aligning with BG specific guidance.</p>
    <p style="margin: 8px 0;">&nbsp;</p>
    <p style="margin: 0; padding: 0;"><strong>Regards,</strong></p>
    <p style="margin: 0; padding: 0;">{sender_name} (Nokia)</p>
</body>
</html>'''
    }
}

def load_existing_files():
    """Load existing files from uploads folder"""
    existing_files = {}
    if os.path.exists(app.config['UPLOAD_FOLDER']):
        for filename in os.listdir(app.config['UPLOAD_FOLDER']):
            if filename.endswith(('.xlsx', '.xls')):
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file_id = filename  # Use filename as file_id for existing files
                existing_files[file_id] = file_path
    return existing_files

# Load existing files on startup
uploaded_files = load_existing_files()
logger.info(f"Loaded {len(uploaded_files)} existing files")

@app.route('/upload', methods=['POST'])
def upload_file():
    try:
        logger.info("Upload request received")
        
        # Check if this is a request to use existing file
        if request.is_json:
            data = request.get_json()
            if data.get('use_existing') and data.get('file_id'):
                file_id = data['file_id']
                if file_id in uploaded_files:
                    file_path = uploaded_files[file_id]
                    if os.path.exists(file_path):
                        # Process the existing file to get sheet info
                        sheets_info = process_excel_data(file_path)
                        
                        if 'error' in sheets_info:
                            logger.error(f"Error processing existing Excel: {sheets_info['error']}")
                            return jsonify({'error': sheets_info['error']}), 500
                        
                        response_data = {
                            'success': True,
                            'filename': file_id,
                            'file_id': file_id,
                            'sheets': sheets_info
                        }
                        
                        logger.info(f"Existing file processed successfully. Processed {len(sheets_info)} sheets")
                        return jsonify(response_data)
                    else:
                        return jsonify({'error': 'File not found on disk'}), 404
                else:
                    return jsonify({'error': 'File ID not found'}), 404
        
        # Handle new file upload
        if 'file' not in request.files:
            logger.error("No file in request")
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        logger.info(f"File received: {file.filename}, size: {file.content_length if hasattr(file, 'content_length') else 'unknown'}")
        
        if file.filename == '':
            logger.error("Empty filename")
            return jsonify({'error': 'No file selected'}), 400
        
        if not allowed_file(file.filename):
            logger.error(f"Invalid file type: {file.filename}")
            return jsonify({'error': 'Invalid file type. Please upload .xlsx or .xls files only.'}), 400
        
        # Save file with original filename (for persistence)
        filename = secure_filename(file.filename)
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        # If file already exists, add timestamp to avoid overwriting
        if os.path.exists(file_path):
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            filename = f"{timestamp}_{filename}"
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        logger.info(f"Saving file to: {file_path}")
        file.save(file_path)
        
        # Verify file was saved
        if not os.path.exists(file_path):
            logger.error(f"File was not saved to {file_path}")
            return jsonify({'error': 'Failed to save uploaded file'}), 500
        
        file_size = os.path.getsize(file_path)
        logger.info(f"File saved successfully. Size: {file_size} bytes")
        
        # Store file path for later processing
        file_id = filename
        uploaded_files[file_id] = file_path
        
        # Process the file to get sheet info
        sheets_info = process_excel_data(file_path)
        
        if 'error' in sheets_info:
            logger.error(f"Error processing Excel: {sheets_info['error']}")
            # Clean up file if processing failed
            try:
                os.remove(file_path)
                del uploaded_files[file_id]
            except:
                pass
            return jsonify({'error': sheets_info['error']}), 500
        
        response_data = {
            'success': True,
            'filename': filename,
            'file_id': file_id,
            'sheets': sheets_info
        }
        
        logger.info(f"Upload successful. Processed {len(sheets_info)} sheets")
        logger.info(f"Response data: {response_data}")
        
        response = jsonify(response_data)
        response.headers['Content-Type'] = 'application/json'
        response.headers['Access-Control-Allow-Origin'] = '*'
        return response
        
    except Exception as e:
        logger.error(f"Upload failed with error: {e}")
        return jsonify({'error': f'Upload failed: {str(e)}'}), 500

@app.route('/process_sheet', methods=['POST'])
def process_sheet():
    try:
        logger.info("Process sheet request received")
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        group_type = data.get('group_type', 'recruiter')  # Default to recruiter for backward compatibility
        
        if not file_id or not sheet_name:
            logger.error("Missing file_id or sheet name")
            return jsonify({'error': 'Missing file_id or sheet name'}), 400
        
        if file_id not in uploaded_files:
            logger.error(f"File ID not found: {file_id}")
            return jsonify({'error': 'File not found. Please upload again.'}), 400
        
        file_path = uploaded_files[file_id]
        logger.info(f"Processing sheet: {sheet_name} from file: {file_path}")
        
        try:
            # Read the specific sheet
            df = pd.read_excel(file_path, sheet_name=sheet_name)
            logger.info(f"Read sheet {sheet_name} with {len(df)} rows")
            
            # Group the data based on type
            if group_type == 'recruiter':
                result = group_data_by_recruiter(df)
            else:  # manager
                result = group_data_by_manager(df)
            
            return jsonify(result)
            
        except Exception as e:
            logger.error(f"Error reading sheet {sheet_name}: {e}")
            return jsonify({'error': f'Error reading sheet: {str(e)}'}), 500
        
    except Exception as e:
        logger.error(f"Processing failed with error: {e}")
        return jsonify({'error': f'Processing failed: {str(e)}'}), 500

@app.route('/open_outlook_emails', methods=['POST'])
def open_outlook_emails():
    """Open Outlook with pre-filled emails for selected recruiters/managers"""
    try:
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        group_type = data.get('group_type', 'recruiter')
        selected_groups = data.get('selected_groups', [])
        
        if not file_id or not sheet_name:
            return jsonify({'success': False, 'error': 'Missing file_id or sheet_name'}), 400
        if file_id not in uploaded_files:
            return jsonify({'success': False, 'error': 'File not found. Please upload again.'}), 400
        file_path = uploaded_files[file_id]
        
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        if group_type == 'recruiter':
            result = group_data_by_recruiter(df)
        else:  # manager
            result = group_data_by_manager(df)
        if not result.get('success'):
            return jsonify({'success': False, 'error': result.get('error', 'Grouping failed')}), 500
        
        # Filter groups based on selection
        if selected_groups:
            filtered_groups = []
            for group in result['data']:
                if group_type == 'recruiter':
                    group_key = f"{group['recruiter_name']}_{group['recruiter_email']}"
                else:  # manager
                    group_key = f"{group['manager_name']}_{group['manager_email']}"
                
                if group_key in selected_groups:
                    filtered_groups.append(group)
            result['data'] = filtered_groups
        
        opened_emails = []
        failed_emails = []
        
        for group in result['data']:
            if group_type == 'recruiter':
                to_email = group.get('recruiter_email') or ''
                group_name = group.get('recruiter_name') or ''
            else:  # manager
                to_email = group.get('manager_email') or ''
                group_name = group.get('manager_name') or ''
                
            if not to_email or '@' not in to_email:
                failed_emails.append({'name': group_name, 'email': to_email, 'error': 'Invalid email'})
                continue
                
            # Get template for subject
            template = email_content_templates[group_type]
            subject = template['subject'].format(
                group_name=group_name,
                total_rrs=group.get('total_rrs', 0),
                total_positions=group.get('total_positions', 0)
            )
            html_body = render_group_html(group, group_type)
            
            # Open Outlook with pre-filled email
            # Allow optional automatic send via Outlook when explicitly requested
            auto_send = bool(data.get('auto_send', False))
            success, message = open_outlook_email(to_email, subject, html_body, auto_send=auto_send)
            
            if success:
                opened_emails.append({'name': group_name, 'email': to_email, 'message': message})
            else:
                failed_emails.append({'name': group_name, 'email': to_email, 'error': message})
                logger.error(f"Failed to open Outlook for {group_name} ({to_email}): {message}")
        
        return jsonify({
            'success': True, 
            'opened': opened_emails, 
            'failed': failed_emails, 
            'counts': {'opened': len(opened_emails), 'failed': len(failed_emails)}
        })
    except Exception as e:
        logger.error(f"Open Outlook emails failed: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/copy_email_content', methods=['POST'])
def copy_email_content():
    """Copy email content to clipboard for a specific group"""
    try:
        data = request.get_json()
        group = data.get('group', {})
        group_type = data.get('group_type', 'recruiter')
        
        if not group:
            return jsonify({'success': False, 'error': 'Group data is required'}), 400
        
        # Get group info
        if group_type == 'recruiter':
            to_email = group.get('recruiter_email', '')
            group_name = group.get('recruiter_name', '')
        else:  # manager
            to_email = group.get('manager_email', '')
            group_name = group.get('manager_name', '')
        
        if not to_email or '@' not in to_email:
            return jsonify({'success': False, 'error': 'Invalid email address'}), 400
        
        # Get template for subject
        template = email_content_templates[group_type]
        subject = template['subject'].format(
            group_name=group_name,
            total_rrs=group.get('total_rrs', 0),
            total_positions=group.get('total_positions', 0)
        )
        html_body = render_group_html(group, group_type)
        
        # Copy to clipboard
        success, message = copy_email_to_clipboard(to_email, subject, html_body)
        
        if success:
            return jsonify({'success': True, 'message': message})
        else:
            return jsonify({'success': False, 'error': message}), 500
            
    except Exception as e:
        logger.error(f"Error copying email content: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/send_emails', methods=['POST'])
def send_emails():
    """Regroup the selected sheet and email each recruiter/manager their table."""
    try:
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        group_type = data.get('group_type', 'recruiter')  # Default to recruiter for backward compatibility
        selected_groups = data.get('selected_groups', [])  # List of selected group keys
        
        # Get user-provided email configuration
        email_config = {
            'provider': data.get('provider', 'gmail'),
            'email_address': data.get('email_address'),
            'email_password': data.get('email_password'),
            'smtp_server': data.get('smtp_server'),
            'smtp_port': data.get('smtp_port')
        }
        
        if not file_id or not sheet_name:
            return jsonify({'success': False, 'error': 'Missing file_id or sheet_name'}), 400
        if file_id not in uploaded_files:
            return jsonify({'success': False, 'error': 'File not found. Please upload again.'}), 400
        file_path = uploaded_files[file_id]
        
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        if group_type == 'recruiter':
            result = group_data_by_recruiter(df)
        else:  # manager
            result = group_data_by_manager(df)
        if not result.get('success'):
            return jsonify({'success': False, 'error': result.get('error', 'Grouping failed')}), 500
        
        # Filter groups based on selection
        if selected_groups:
            filtered_groups = []
            for group in result['data']:
                if group_type == 'recruiter':
                    group_key = f"{group['recruiter_name']}_{group['recruiter_email']}"
                else:  # manager
                    group_key = f"{group['manager_name']}_{group['manager_email']}"
                
                if group_key in selected_groups:
                    filtered_groups.append(group)
            result['data'] = filtered_groups
        
        successes = []
        failures = []
        for group in result['data']:
            if group_type == 'recruiter':
                to_email = group.get('recruiter_email') or ''
                group_name = group.get('recruiter_name') or ''
            else:  # manager
                to_email = group.get('manager_email') or ''
                group_name = group.get('manager_name') or ''
                
            if not to_email or '@' not in to_email:
                failures.append({'name': group_name, 'email': to_email, 'error': 'Invalid email'})
                continue
                
            # Get template for subject
            template = email_content_templates[group_type]
            subject = template['subject'].format(
                group_name=group_name,
                total_rrs=group.get('total_rrs', 0),
                total_positions=group.get('total_positions', 0)
            )
            html_body = render_group_html(group, group_type)
            # Route by provider: use Graph when provider == 'corporate_graph'
            provider = (email_config.get('provider') or '').lower()
            if provider == 'corporate_graph':
                sent_ok, err_msg = send_email_via_graph(to_email, subject, html_body)
            else:
                sent_ok, err_msg = send_email_via_smtp(to_email, subject, html_body, email_config)
            if sent_ok:
                successes.append({'name': group_name, 'email': to_email, 'rrs': group['total_rrs'], 'positions': group['total_positions']})
            else:
                failures.append({'name': group_name, 'email': to_email, 'error': err_msg or 'SMTP send failed'})
        
        return jsonify({'success': True, 'sent': successes, 'failed': failures, 'counts': {'sent': len(successes), 'failed': len(failures)}})
    except Exception as e:
        logger.error(f"Send emails failed: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/get_email_content/<group_type>', methods=['GET'])
def get_email_content(group_type):
    """Get email content template for a specific group type"""
    try:
        if group_type not in email_content_templates:
            return jsonify({'success': False, 'error': 'Invalid group type'}), 400
        
        template = email_content_templates[group_type]
        return jsonify({
            'success': True,
            'subject': template['subject'],
            'body': template['body']
        })
    except Exception as e:
        logger.error(f"Error getting email content: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/update_email_content/<group_type>', methods=['POST'])
def update_email_content(group_type):
    """Update email content template for a specific group type"""
    try:
        if group_type not in email_content_templates:
            return jsonify({'success': False, 'error': 'Invalid group type'}), 400
        
        data = request.get_json()
        subject = data.get('subject', '')
        body = data.get('body', '')
        
        if not subject or not body:
            return jsonify({'success': False, 'error': 'Subject and body are required'}), 400
        
        # Update the template
        email_content_templates[group_type]['subject'] = subject
        email_content_templates[group_type]['body'] = body
        
        logger.info(f"Updated email content for {group_type}")
        return jsonify({'success': True, 'message': 'Email content updated successfully'})
    except Exception as e:
        logger.error(f"Error updating email content: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/preview_email/<group_type>', methods=['POST'])
def preview_email(group_type):
    """Generate a preview of the email content for a specific group"""
    try:
        if group_type not in email_content_templates:
            return jsonify({'success': False, 'error': 'Invalid group type'}), 400
        
        data = request.get_json()
        group = data.get('group', {})
        
        if not group:
            return jsonify({'success': False, 'error': 'Group data is required'}), 400
        
        # Generate table HTML for the group
        table_html = generate_table_html(group, group_type)
        
        # Get template
        template = email_content_templates[group_type]
        
        # Get sender name
        smtp_user = os.environ.get('EMAIL_USER', '')
        sender_name = smtp_user.split('@')[0].replace('.', ' ').title()
        
        # Get group info
        if group_type == 'recruiter':
            group_name = group.get('recruiter_name', '')
            group_email = group.get('recruiter_email', '')
        else:  # manager
            group_name = group.get('manager_name', '')
            group_email = group.get('manager_email', '')
        
        # Format the template
        subject = template['subject'].format(
            group_name=group_name,
            total_rrs=group.get('total_rrs', 0),
            total_positions=group.get('total_positions', 0)
        )
        
        body = template['body'].format(
            group_name=group_name,
            group_email=group_email,
            total_rrs=group.get('total_rrs', 0),
            total_positions=group.get('total_positions', 0),
            table_html=table_html,
            sender_name=sender_name
        )
        
        return jsonify({
            'success': True,
            'subject': subject,
            'body': body
        })
    except Exception as e:
        logger.error(f"Error generating email preview: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500

def generate_table_html(group, group_type):
    """Generate table HTML for email preview"""
    if group_type == 'recruiter':
        # For recruiters: exclude recruiter name and email columns since email is sent TO them
        rows_html = "".join([
            f"""
            <tr>
                <td>{idx + 1}</td>
                <td>{item['rr_no']}</td>
                <td>{item['rr_title']}</td>
                <td>{item['positions']}</td>
                <td>{item['aging']} days</td>
                <td>{item.get('openings_left_count', '')}</td>
                <td>{item.get('active_application_count', '')}</td>
                <td>{item.get('internal_submission_count', '')}</td>
                <td>{item.get('external_submission_count', '')}</td>
                <td>{item.get('total_application_count', '')}</td>
            </tr>
            """ for idx, item in enumerate(group['items'])
        ])
        
        table_html = f"""
        <p style=\"margin: 8px 0;\">&nbsp;</p>
        <table border=\"1\" cellpadding=\"3\" cellspacing=\"0\" style=\"border-collapse: collapse; font-size: 11px; margin: 8px 0;\">
            <thead>
                <tr>
                    <th style=\"background-color:#ffff00;\">SI. No</th>
                    <th style=\"background-color:#ffff00;\">RR No</th>
                    <th style=\"background-color:#ffff00;\">RR Title</th>
                    <th style=\"background-color:#ffff00;\">No of Positions</th>
                    <th style=\"background-color:#ffff00;\">RR Aging</th>
                    <th style=\"background-color:#ffff00;\">OPENINGS LEFT COUNT</th>
                    <th style=\"background-color:#ffff00;\">ACTIVE APPLICATION COUNT</th>
                    <th style=\"background-color:#ffff00;\">INTERNAL SUBMISSION COUNT</th>
                    <th style=\"background-color:#ffff00;\">EXTERNAL SUBMISSION COUNT</th>
                    <th style=\"background-color:#ffff00;\">TOTAL APPLICATION COUNT</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
            </tbody>
        </table>
        <p style=\"margin: 8px 0;\">&nbsp;</p>
        """
    else:
        # For managers: include all columns including application counts, manager info, and recruiter info
        rows_html = "".join([
            f"""
            <tr>
                <td>{idx + 1}</td>
                <td>{item['rr_no']}</td>
                <td>{item['rr_title']}</td>
                <td>{item['positions']}</td>
                <td>{item['aging']} days</td>
                <td>{item.get('openings_left_count', '')}</td>
                <td>{item.get('active_application_count', '')}</td>
                <td>{item.get('internal_submission_count', '')}</td>
                <td>{item.get('external_submission_count', '')}</td>
                <td>{item.get('total_application_count', '')}</td>
                <td>{item['recruiter_name']}</td>
                <td>{item['recruiter_email']}</td>
                <td>{item['manager_name']}</td>
                <td>{item['manager_email']}</td>
            </tr>
            """ for idx, item in enumerate(group['items'])
        ])
        
        table_html = f"""
        <p style=\"margin: 8px 0;\">&nbsp;</p>
        <table border=\"1\" cellpadding=\"3\" cellspacing=\"0\" style=\"border-collapse: collapse; font-size: 11px; margin: 8px 0;\">
            <thead>
                <tr>
                    <th style=\"background-color:#ffff00;\">SI. No</th>
                    <th style=\"background-color:#ffff00;\">RR No</th>
                    <th style=\"background-color:#ffff00;\">RR Title</th>
                    <th style=\"background-color:#ffff00;\">No of Positions</th>
                    <th style=\"background-color:#ffff00;\">RR Aging</th>
                    <th style=\"background-color:#ffff00;\">OPENINGS LEFT COUNT</th>
                    <th style=\"background-color:#ffff00;\">ACTIVE APPLICATION COUNT</th>
                    <th style=\"background-color:#ffff00;\">INTERNAL SUBMISSION COUNT</th>
                    <th style=\"background-color:#ffff00;\">EXTERNAL SUBMISSION COUNT</th>
                    <th style=\"background-color:#ffff00;\">TOTAL APPLICATION COUNT</th>
                    <th style=\"background-color:#ffff00;\">Recruiter Name</th>
                    <th style=\"background-color:#ffff00;\">Recruiter Email</th>
                    <th style=\"background-color:#ffff00;\">Manager Name</th>
                    <th style=\"background-color:#ffff00;\">Manager Email</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
            </tbody>
        </table>
        <p style=\"margin: 8px 0;\">&nbsp;</p>
        """
    return table_html

@app.route('/delete_file/<file_id>', methods=['DELETE'])
def delete_file(file_id):
    """Delete uploaded file permanently"""
    try:
        if file_id in uploaded_files:
            file_path = uploaded_files[file_id]
            try:
                os.remove(file_path)
                logger.info(f"Deleted file: {file_path}")
            except Exception as e:
                logger.warning(f"Could not remove file {file_path}: {e}")
                return jsonify({'success': False, 'error': f'Could not delete file: {str(e)}'}), 500
            
            del uploaded_files[file_id]
            return jsonify({'success': True, 'message': 'File deleted successfully'})
        else:
            return jsonify({'success': False, 'error': 'File not found'}), 404
    except Exception as e:
        logger.error(f"Delete failed: {e}")
        return jsonify({'success': False, 'error': f'Delete failed: {str(e)}'}), 500

@app.route('/test-email-connection', methods=['POST'])
def test_email_connection():
    """Test email connection with provided credentials"""
    try:
        data = request.get_json()
        provider = data.get('provider', 'gmail')
        email_address = data.get('email_address')
        email_password = data.get('email_password')
        smtp_server = data.get('smtp_server')
        smtp_port = data.get('smtp_port')
        
        if not email_address or not email_password:
            return jsonify({'success': False, 'error': 'Email address and password are required'}), 400
        
        # Get SMTP settings based on provider
        if provider == 'custom':
            if not smtp_server or not smtp_port:
                return jsonify({'success': False, 'error': 'SMTP server and port are required for custom configuration'}), 400
            server_host = smtp_server
            server_port = int(smtp_port)
        else:
            # Use predefined settings for known providers
            smtp_configs = {
                'gmail': ('smtp.gmail.com', 587),
                'outlook': ('smtp-mail.outlook.com', 587),
                'corporate': ('smtp.office365.com', 587),
                'nokia': ('smtp.office365.com', 587)  # Nokia uses Office 365
            }
            server_host, server_port = smtp_configs.get(provider, ('smtp.gmail.com', 587))
        
        # Test SMTP connection
        try:
            logger.info(f"Testing SMTP connection to {server_host}:{server_port} for {email_address}")
            server = smtplib.SMTP(server_host, server_port)
            server.starttls(context=ssl.create_default_context())
            server.login(email_address, email_password)
            server.quit()
            
            logger.info(f"Email connection test successful for: {email_address} via {server_host}:{server_port}")
            return jsonify({'success': True, 'message': f'Email connection successful via {server_host}'})
            
        except smtplib.SMTPAuthenticationError as e:
            logger.warning(f"Email authentication failed for: {email_address} - {str(e)}")
            return jsonify({'success': False, 'error': f'Authentication failed: {str(e)}. Please check your email and password, or contact Nokia IT if MFA is required.'}), 401
            
        except smtplib.SMTPConnectError as e:
            logger.error(f"SMTP connection failed: {str(e)}")
            return jsonify({'success': False, 'error': f'Connection failed: {str(e)}. Please check if SMTP is enabled for your Nokia account.'}), 500
            
        except Exception as e:
            logger.error(f"Email connection test failed: {e}")
            return jsonify({'success': False, 'error': f'Connection failed: {str(e)}'}), 500
            
    except Exception as e:
        logger.error(f"Error in email connection test: {e}")
        return jsonify({'success': False, 'error': f'Test failed: {str(e)}'}), 500

@app.route('/cleanup/<file_id>', methods=['DELETE'])
def cleanup_file(file_id):
    """Clean up uploaded file after processing"""
    try:
        if file_id in uploaded_files:
            file_path = uploaded_files[file_id]
            try:
                os.remove(file_path)
                logger.info(f"Cleaned up file: {file_path}")
            except Exception as e:
                logger.warning(f"Could not remove file {file_path}: {e}")
            
            del uploaded_files[file_id]
            return jsonify({'success': True})
        else:
            return jsonify({'error': 'File not found'}), 404
    except Exception as e:
        logger.error(f"Cleanup failed: {e}")
        return jsonify({'error': f'Cleanup failed: {str(e)}'}), 500

# ============================================================================
# CANDIDATE SUMMARY ROUTES
# ============================================================================

@app.route('/candidate-summary')
def candidate_summary():
    """Candidate Summary page"""
    return render_template('candidate_summary.html')

@app.route('/candidate-summary/upload', methods=['POST'])
def upload_candidate_file():
    """Upload candidate Excel file"""
    try:
        if 'file' not in request.files:
            return jsonify({'success': False, 'error': 'No file uploaded'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'success': False, 'error': 'No file selected'}), 400
        
        if not file.filename.lower().endswith(('.xlsx', '.xls')):
            return jsonify({'success': False, 'error': 'Please upload an Excel file'}), 400
        
        # Save uploaded file to candidate-specific uploads folder
        filename = secure_filename(file.filename)
        candidate_uploads_folder = os.path.join(app.config['UPLOAD_FOLDER'], '..', 'candidate_uploads')
        os.makedirs(candidate_uploads_folder, exist_ok=True)
        file_path = os.path.join(candidate_uploads_folder, filename)
        file.save(file_path)
        
        # Process Excel file to get sheet information
        sheets_info = process_excel_data(file_path)
        
        if 'error' in sheets_info:
            return jsonify({'success': False, 'error': sheets_info['error']}), 500
        
        # Generate unique file ID
        file_id = str(uuid.uuid4())
        uploaded_files[file_id] = file_path
        
        return jsonify({
            'success': True,
            'file_id': file_id,
            'sheets': list(sheets_info.keys()),
            'message': 'File uploaded successfully'
        })
        
    except Exception as e:
        logger.error(f"Error uploading candidate file: {e}")
        return jsonify({'success': False, 'error': f'Error uploading file: {str(e)}'}), 500

@app.route('/candidate-summary/process', methods=['POST'])
def process_candidate_file():
    """Process candidate Excel file"""
    try:
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        group_type = data.get('group_type', 'recruiter')
        
        if not file_id or not sheet_name:
            return jsonify({'success': False, 'error': 'File ID and sheet name required'}), 400
        
        if file_id not in uploaded_files:
            return jsonify({'success': False, 'error': 'File not found'}), 404
        
        file_path = uploaded_files[file_id]
        
        # Read the specific sheet
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # Process based on group_type
        if group_type == 'recruiter':
            result = group_candidate_data_by_recruiter(df)
        elif group_type == 'manager':
            result = group_candidate_data_by_manager(df)
        elif group_type == 'position':
            result = group_candidate_data_by_position(df)
        elif group_type == 'status':
            result = group_candidate_data_by_status(df)
        else:
            return jsonify({'success': False, 'error': 'Invalid group type'}), 400
        
        return jsonify(result)
        
    except Exception as e:
        logger.error(f"Error processing candidate file: {e}")
        return jsonify({'success': False, 'error': f'Error processing file: {str(e)}'}), 500

def process_candidate_excel_data(file_path, group_by='recruiter'):
    """Process candidate Excel data with different grouping options"""
    try:
        logger.info(f"Processing candidate Excel file: {file_path}")
        
        if not os.path.exists(file_path):
            logger.error(f"File not found: {file_path}")
            return {'success': False, 'error': 'File not found'}
        
        # Read Excel file
        df = pd.read_excel(file_path)
        logger.info(f"Loaded {len(df)} rows from candidate Excel file")
        
        # Process based on group_by option
        if group_by == 'recruiter':
            return group_candidate_data_by_recruiter(df)
        elif group_by == 'manager':
            return group_candidate_data_by_manager(df)
        elif group_by == 'position':
            return group_candidate_data_by_position(df)
        elif group_by == 'status':
            return group_candidate_data_by_status(df)
        else:
            return {'success': False, 'error': 'Invalid group_by option'}
            
    except Exception as e:
        logger.error(f"Error processing candidate Excel file: {e}")
        return {'success': False, 'error': f'Error processing file: {str(e)}'}

def group_candidate_data_by_recruiter(df):
    """Group candidate data by recruiter"""
    try:
        # Find recruiter columns
        recruiter_name_col = None
        recruiter_email_col = None
        
        for col in df.columns:
            col_str = str(col).upper()
            if 'RECRUITER NAME' in col_str or 'RECRUITER' in col_str:
                recruiter_name_col = col
            elif 'RECRUITER EMAIL' in col_str or 'RECRUITER' in col_str and 'EMAIL' in col_str:
                recruiter_email_col = col
        
        if not recruiter_name_col:
            return {'success': False, 'error': 'Recruiter name column not found'}
        
        # Group data
        groups = {}
        for index, row in df.iterrows():
            try:
                recruiter_name = str(row[recruiter_name_col]).strip() if pd.notna(row[recruiter_name_col]) else 'Unknown'
                recruiter_email = str(row[recruiter_email_col]).strip() if recruiter_email_col and pd.notna(row[recruiter_email_col]) else ''
                
                if recruiter_name and recruiter_name != 'nan':
                    group_key = f"{recruiter_name}_{recruiter_email}"
                    
                    if group_key not in groups:
                        groups[group_key] = {
                            'recruiter_name': recruiter_name,
                            'recruiter_email': recruiter_email,
                            'group_name': recruiter_name,
                            'group_email': recruiter_email,
                            'items': [],
                            'total_candidates': 0
                        }
                    
                    # Add candidate data
                    candidate_data = {
                        'candidate_name': str(row.get('CANDIDATE NAME', '')),
                        'candidate_email': str(row.get('CANDIDATE EMAIL', '')),
                        'position': str(row.get('POSITION', '')),
                        'status': str(row.get('STATUS', '')),
                        'experience': str(row.get('EXPERIENCE', '')),
                        'skills': str(row.get('SKILLS', '')),
                        'location': str(row.get('LOCATION', '')),
                        'phone': str(row.get('PHONE', '')),
                        'resume_url': str(row.get('RESUME URL', '')),
                        'application_date': str(row.get('APPLICATION DATE', '')),
                        'interview_date': str(row.get('INTERVIEW DATE', '')),
                        'notes': str(row.get('NOTES', ''))
                    }
                    
                    groups[group_key]['items'].append(candidate_data)
                    groups[group_key]['total_candidates'] += 1
                    
            except Exception as e:
                logger.warning(f"Error processing candidate row {index}: {e}")
                continue
        
        # Convert to list
        grouped_data = list(groups.values())
        grouped_data.sort(key=lambda x: x['recruiter_name'])
        
        return {
            'success': True,
            'data': grouped_data,
            'total_candidates': sum(group['total_candidates'] for group in grouped_data),
            'total_groups': len(grouped_data),
            'total_positions': len(set(item['position'] for group in grouped_data for item in group['items'])),
            'total_applications': sum(group['total_candidates'] for group in grouped_data)
        }
        
    except Exception as e:
        logger.error(f"Error grouping candidate data by recruiter: {e}")
        return {'success': False, 'error': f'Error grouping data: {str(e)}'}

def group_candidate_data_by_manager(df):
    """Group candidate data by hiring manager"""
    try:
        # Find manager columns
        manager_name_col = None
        manager_email_col = None
        
        for col in df.columns:
            col_str = str(col).upper()
            if 'HIRING MANAGER' in col_str or 'MANAGER' in col_str:
                manager_name_col = col
            elif 'MANAGER EMAIL' in col_str or 'MANAGER' in col_str and 'EMAIL' in col_str:
                manager_email_col = col
        
        if not manager_name_col:
            return {'success': False, 'error': 'Hiring manager name column not found'}
        
        # Group data
        groups = {}
        for index, row in df.iterrows():
            try:
                manager_name = str(row[manager_name_col]).strip() if pd.notna(row[manager_name_col]) else 'Unknown'
                manager_email = str(row[manager_email_col]).strip() if manager_email_col and pd.notna(row[manager_email_col]) else ''
                
                if manager_name and manager_name != 'nan':
                    group_key = f"{manager_name}_{manager_email}"
                    
                    if group_key not in groups:
                        groups[group_key] = {
                            'manager_name': manager_name,
                            'manager_email': manager_email,
                            'group_name': manager_name,
                            'group_email': manager_email,
                            'items': [],
                            'total_candidates': 0
                        }
                    
                    # Add candidate data
                    candidate_data = {
                        'candidate_name': str(row.get('CANDIDATE NAME', '')),
                        'candidate_email': str(row.get('CANDIDATE EMAIL', '')),
                        'position': str(row.get('POSITION', '')),
                        'status': str(row.get('STATUS', '')),
                        'experience': str(row.get('EXPERIENCE', '')),
                        'skills': str(row.get('SKILLS', '')),
                        'location': str(row.get('LOCATION', '')),
                        'phone': str(row.get('PHONE', '')),
                        'resume_url': str(row.get('RESUME URL', '')),
                        'application_date': str(row.get('APPLICATION DATE', '')),
                        'interview_date': str(row.get('INTERVIEW DATE', '')),
                        'notes': str(row.get('NOTES', ''))
                    }
                    
                    groups[group_key]['items'].append(candidate_data)
                    groups[group_key]['total_candidates'] += 1
                    
            except Exception as e:
                logger.warning(f"Error processing candidate row {index}: {e}")
                continue
        
        # Convert to list
        grouped_data = list(groups.values())
        grouped_data.sort(key=lambda x: x['manager_name'])
        
        return {
            'success': True,
            'data': grouped_data,
            'total_candidates': sum(group['total_candidates'] for group in grouped_data),
            'total_groups': len(grouped_data),
            'total_positions': len(set(item['position'] for group in grouped_data for item in group['items'])),
            'total_applications': sum(group['total_candidates'] for group in grouped_data)
        }
        
    except Exception as e:
        logger.error(f"Error grouping candidate data by manager: {e}")
        return {'success': False, 'error': f'Error grouping data: {str(e)}'}

def group_candidate_data_by_position(df):
    """Group candidate data by position"""
    try:
        position_col = None
        
        for col in df.columns:
            col_str = str(col).upper()
            if 'POSITION' in col_str or 'ROLE' in col_str or 'JOB TITLE' in col_str:
                position_col = col
                break
        
        if not position_col:
            return {'success': False, 'error': 'Position column not found'}
        
        # Group data
        groups = {}
        for index, row in df.iterrows():
            try:
                position = str(row[position_col]).strip() if pd.notna(row[position_col]) else 'Unknown'
                
                if position and position != 'nan':
                    if position not in groups:
                        groups[position] = {
                            'position': position,
                            'group_name': position,
                            'group_email': '',
                            'items': [],
                            'total_candidates': 0
                        }
                    
                    # Add candidate data
                    candidate_data = {
                        'candidate_name': str(row.get('CANDIDATE NAME', '')),
                        'candidate_email': str(row.get('CANDIDATE EMAIL', '')),
                        'position': position,
                        'status': str(row.get('STATUS', '')),
                        'experience': str(row.get('EXPERIENCE', '')),
                        'skills': str(row.get('SKILLS', '')),
                        'location': str(row.get('LOCATION', '')),
                        'phone': str(row.get('PHONE', '')),
                        'resume_url': str(row.get('RESUME URL', '')),
                        'application_date': str(row.get('APPLICATION DATE', '')),
                        'interview_date': str(row.get('INTERVIEW DATE', '')),
                        'notes': str(row.get('NOTES', ''))
                    }
                    
                    groups[position]['items'].append(candidate_data)
                    groups[position]['total_candidates'] += 1
                    
            except Exception as e:
                logger.warning(f"Error processing candidate row {index}: {e}")
                continue
        
        # Convert to list
        grouped_data = list(groups.values())
        grouped_data.sort(key=lambda x: x['position'])
        
        return {
            'success': True,
            'data': grouped_data,
            'total_candidates': sum(group['total_candidates'] for group in grouped_data),
            'total_groups': len(grouped_data),
            'total_positions': len(set(item['position'] for group in grouped_data for item in group['items'])),
            'total_applications': sum(group['total_candidates'] for group in grouped_data)
        }
        
    except Exception as e:
        logger.error(f"Error grouping candidate data by position: {e}")
        return {'success': False, 'error': f'Error grouping data: {str(e)}'}

def group_candidate_data_by_status(df):
    """Group candidate data by application status"""
    try:
        status_col = None
        
        for col in df.columns:
            col_str = str(col).upper()
            if 'STATUS' in col_str or 'APPLICATION STATUS' in col_str:
                status_col = col
                break
        
        if not status_col:
            return {'success': False, 'error': 'Status column not found'}
        
        # Group data
        groups = {}
        for index, row in df.iterrows():
            try:
                status = str(row[status_col]).strip() if pd.notna(row[status_col]) else 'Unknown'
                
                if status and status != 'nan':
                    if status not in groups:
                        groups[status] = {
                            'status': status,
                            'group_name': status,
                            'group_email': '',
                            'items': [],
                            'total_candidates': 0
                        }
                    
                    # Add candidate data
                    candidate_data = {
                        'candidate_name': str(row.get('CANDIDATE NAME', '')),
                        'candidate_email': str(row.get('CANDIDATE EMAIL', '')),
                        'position': str(row.get('POSITION', '')),
                        'status': status,
                        'experience': str(row.get('EXPERIENCE', '')),
                        'skills': str(row.get('SKILLS', '')),
                        'location': str(row.get('LOCATION', '')),
                        'phone': str(row.get('PHONE', '')),
                        'resume_url': str(row.get('RESUME URL', '')),
                        'application_date': str(row.get('APPLICATION DATE', '')),
                        'interview_date': str(row.get('INTERVIEW DATE', '')),
                        'notes': str(row.get('NOTES', ''))
                    }
                    
                    groups[status]['items'].append(candidate_data)
                    groups[status]['total_candidates'] += 1
                    
            except Exception as e:
                logger.warning(f"Error processing candidate row {index}: {e}")
                continue
        
        # Convert to list
        grouped_data = list(groups.values())
        grouped_data.sort(key=lambda x: x['status'])
        
        return {
            'success': True,
            'data': grouped_data,
            'total_candidates': sum(group['total_candidates'] for group in grouped_data),
            'total_groups': len(grouped_data),
            'total_positions': len(set(item['position'] for group in grouped_data for item in group['items'])),
            'total_applications': sum(group['total_candidates'] for group in grouped_data)
        }
        
    except Exception as e:
        logger.error(f"Error grouping candidate data by status: {e}")
        return {'success': False, 'error': f'Error grouping data: {str(e)}'}

@app.route('/candidate-summary/send-emails', methods=['POST'])
def send_candidate_emails():
    """Send emails for candidate groups"""
    try:
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        selected_groups = data.get('selected_groups', [])
        email_provider = data.get('email_provider', 'gmail')
        sender_email = data.get('sender_email', '')
        sender_password = data.get('sender_password', '')
        
        if not file_id or not sheet_name:
            return jsonify({'success': False, 'error': 'File ID and sheet name required'}), 400
        
        if file_id not in uploaded_files:
            return jsonify({'success': False, 'error': 'File not found'}), 404
        
        if not selected_groups:
            return jsonify({'success': False, 'error': 'No groups selected'}), 400
        
        if not sender_email or not sender_password:
            return jsonify({'success': False, 'error': 'Email credentials required'}), 400
        
        # Get the processed data
        file_path = uploaded_files[file_id]
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # Process data based on group type (assuming recruiter for now)
        result = group_candidate_data_by_recruiter(df)
        
        if not result['success']:
            return jsonify({'success': False, 'error': result['error']}), 500
        
        groups = result['data']
        sent_count = 0
        failed_count = 0
        failed_details = []
        
        for group_index in selected_groups:
            try:
                group = groups[int(group_index)]
                
                # Generate email content for candidate group
                email_content = generate_candidate_email_content(group)
                
                # Send email
                success = send_email_via_smtp(
                    to_email=group.get('group_email', ''),
                    subject=f"Candidate Summary - {group.get('group_name', 'Group')}",
                    body=email_content,
                    email_provider=email_provider,
                    sender_email=sender_email,
                    sender_password=sender_password
                )
                
                if success:
                    sent_count += 1
                else:
                    failed_count += 1
                    failed_details.append(f"{group.get('group_name', 'Unknown')}: Failed to send")
                    
            except Exception as e:
                failed_count += 1
                failed_details.append(f"Group {group_index}: {str(e)}")
        
        return jsonify({
            'success': sent_count > 0,
            'sent_count': sent_count,
            'failed_count': failed_count,
            'details': '; '.join(failed_details) if failed_details else ''
        })
        
    except Exception as e:
        logger.error(f"Error sending candidate emails: {e}")
        return jsonify({'success': False, 'error': f'Error sending emails: {str(e)}'}), 500

@app.route('/candidate-summary/open-outlook', methods=['POST'])
def open_candidate_outlook_emails():
    """Open candidate emails in Outlook"""
    try:
        data = request.get_json()
        file_id = data.get('file_id')
        sheet_name = data.get('sheet_name')
        selected_groups = data.get('selected_groups', [])
        
        if not file_id or not sheet_name:
            return jsonify({'success': False, 'error': 'File ID and sheet name required'}), 400
        
        if file_id not in uploaded_files:
            return jsonify({'success': False, 'error': 'File not found'}), 404
        
        if not selected_groups:
            return jsonify({'success': False, 'error': 'No groups selected'}), 400
        
        # Get the processed data
        file_path = uploaded_files[file_id]
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # Process data based on group type (assuming recruiter for now)
        result = group_candidate_data_by_recruiter(df)
        
        if not result['success']:
            return jsonify({'success': False, 'error': result['error']}), 500
        
        groups = result['data']
        opened_count = 0
        failed_count = 0
        failed_details = []
        
        for group_index in selected_groups:
            try:
                group = groups[int(group_index)]
                
                # Generate email content for candidate group
                email_content = generate_candidate_email_content(group)
                
                # Open in Outlook
                success = open_outlook_email(
                    to_email=group.get('group_email', ''),
                    subject=f"Candidate Summary - {group.get('group_name', 'Group')}",
                    body=email_content
                )
                
                if success:
                    opened_count += 1
                else:
                    failed_count += 1
                    failed_details.append(f"{group.get('group_name', 'Unknown')}: Failed to open")
                    
            except Exception as e:
                failed_count += 1
                failed_details.append(f"Group {group_index}: {str(e)}")
        
        return jsonify({
            'success': opened_count > 0,
            'opened_count': opened_count,
            'failed_count': failed_count,
            'details': '; '.join(failed_details) if failed_details else ''
        })
        
    except Exception as e:
        logger.error(f"Error opening candidate Outlook emails: {e}")
        return jsonify({'success': False, 'error': f'Error opening Outlook: {str(e)}'}), 500

@app.route('/candidate-summary/test-connection', methods=['POST'])
def test_candidate_email_connection():
    """Test email connection for candidate summary"""
    try:
        data = request.get_json()
        email_provider = data.get('email_provider', 'gmail')
        sender_email = data.get('sender_email', '')
        sender_password = data.get('sender_password', '')
        
        if not sender_email or not sender_password:
            return jsonify({'success': False, 'error': 'Email and password required'}), 400
        
        # Test connection
        success = test_email_connection_internal(email_provider, sender_email, sender_password)
        
        if success:
            return jsonify({'success': True, 'message': 'Connection successful'})
        else:
            return jsonify({'success': False, 'error': 'Connection failed'})
            
    except Exception as e:
        logger.error(f"Error testing candidate email connection: {e}")
        return jsonify({'success': False, 'error': f'Connection test failed: {str(e)}'}), 500

@app.route('/candidate-summary/cleanup/<file_id>', methods=['DELETE'])
def cleanup_candidate_file(file_id):
    """Clean up uploaded candidate file after processing"""
    try:
        candidate_uploads_folder = os.path.join(app.config['UPLOAD_FOLDER'], '..', 'candidate_uploads')
        file_path = os.path.join(candidate_uploads_folder, file_id)
        
        if os.path.exists(file_path):
            os.remove(file_path)
            return jsonify({'success': True, 'message': 'File cleaned up successfully'})
        else:
            return jsonify({'success': False, 'error': 'File not found'}), 404
    except Exception as e:
        logger.error(f"Candidate file cleanup failed: {e}")
        return jsonify({'error': f'Cleanup failed: {str(e)}'}), 500

def generate_candidate_email_content(group):
    """Generate email content for candidate group"""
    try:
        group_name = group.get('group_name', 'Group')
        group_email = group.get('group_email', '')
        items = group.get('items', [])
        
        # Generate table HTML for candidates
        table_html = generate_candidate_table_html(items)
        
        email_content = f"""
        <div style="font-family: Arial, sans-serif; max-width: 800px; margin: 0 auto;">
            <div style="background: linear-gradient(135deg, #3b82f6 0%, #1d4ed8 100%); color: white; padding: 2rem; border-radius: 1rem 1rem 0 0; text-align: center;">
                <h1 style="margin: 0; font-size: 2rem;">Candidate Summary</h1>
                <p style="margin: 0.5rem 0 0 0; opacity: 0.9;">Excel Data Processing & Email Management System</p>
            </div>
            
            <div style="background: white; padding: 2rem; border-radius: 0 0 1rem 1rem; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);">
                <h2 style="color: #1e293b; margin-bottom: 1rem;">Candidate Summary for {group_name}</h2>
                
                <p style="color: #64748b; margin-bottom: 1.5rem;">
                    Email: {group_email}<br>
                    Total Candidates: {len(items)}
                </p>
                
                <p style="color: #374151; line-height: 1.6; margin-bottom: 1.5rem;">
                    We are pleased to present the candidate summary for your review. This comprehensive overview includes all relevant candidate information, application status, and key details to help you make informed decisions.
                </p>
                
                {table_html}
                
                <p style="color: #374151; line-height: 1.6; margin-top: 1.5rem;">
                    Please review the candidate information and let us know if you need any additional details or have questions about any specific candidates.
                </p>
                
                <p style="color: #374151; line-height: 1.6;">
                    Best regards,<br>
                    <strong>Recruitment Team</strong>
                </p>
            </div>
        </div>
        """
        
        return email_content
        
    except Exception as e:
        logger.error(f"Error generating candidate email content: {e}")
        return f"<p>Error generating email content: {str(e)}</p>"

def generate_candidate_table_html(items):
    """Generate HTML table for candidate data"""
    try:
        if not items:
            return "<p>No candidate data available.</p>"
        
        # Generate table rows
        rows_html = "".join([
            f"""
            <tr>
                <td>{idx + 1}</td>
                <td>{item.get('candidate_name', '')}</td>
                <td>{item.get('candidate_email', '')}</td>
                <td>{item.get('position', '')}</td>
                <td>{item.get('status', '')}</td>
                <td>{item.get('experience', '')}</td>
                <td>{item.get('skills', '')}</td>
                <td>{item.get('location', '')}</td>
                <td>{item.get('phone', '')}</td>
                <td>{item.get('application_date', '')}</td>
                <td>{item.get('interview_date', '')}</td>
            </tr>
            """ for idx, item in enumerate(items)
        ])
        
        table_html = f"""
        <p style="margin: 8px 0;">&nbsp;</p>
        <table border="1" cellpadding="3" cellspacing="0" style="border-collapse: collapse; font-size: 11px; margin: 8px 0;">
            <thead>
                <tr>
                    <th style="background-color:#ffff00;">SI. No</th>
                    <th style="background-color:#ffff00;">Candidate Name</th>
                    <th style="background-color:#ffff00;">Email</th>
                    <th style="background-color:#ffff00;">Position</th>
                    <th style="background-color:#ffff00;">Status</th>
                    <th style="background-color:#ffff00;">Experience</th>
                    <th style="background-color:#ffff00;">Skills</th>
                    <th style="background-color:#ffff00;">Location</th>
                    <th style="background-color:#ffff00;">Phone</th>
                    <th style="background-color:#ffff00;">Application Date</th>
                    <th style="background-color:#ffff00;">Interview Date</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
            </tbody>
        </table>
        <p style="margin: 8px 0;">&nbsp;</p>
        """
        return table_html
        
    except Exception as e:
        logger.error(f"Error generating candidate table HTML: {e}")
        return "<p>Error generating table: " + str(e) + "</p>"

if __name__ == '__main__':
    # Test COM availability at startup
    _test_com_availability()
    app.run(debug=True, host='0.0.0.0', port=5000)
