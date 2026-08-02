"""
Microsoft Office Custom XML Injector Web Interface

Supports: Word, Excel, PowerPoint, Visio documents
All Microsoft Office Open XML formats (.docx, .xlsx, .pptx, etc.)

Features:
- Multiple custom XML parts with custom names
- Detection of existing custom XML
- Support for 20+ Office formats

Deploy with:
  docker build -t office-xml-injector .
  docker run -p 8877:8877 office-xml-injector
  
Access at: http://localhost:8877
"""

from flask import Flask, request, render_template_string, send_file, flash, Response, jsonify
from functools import wraps
import os, zipfile, shutil, xml.etree.ElementTree as ET
from werkzeug.utils import secure_filename
from dotenv import load_dotenv
import tempfile
from datetime import datetime
import logging
from logging.handlers import RotatingFileHandler
import json

load_dotenv()

# Configure logging. Keep the file bounded so repeated requests cannot grow it
# indefinitely. Container logs are bounded separately in docker-compose.yml.
LOG_DIR = os.environ.get('LOG_DIR', 'logs')
LOG_FILE = os.environ.get('LOG_FILE', os.path.join(LOG_DIR, 'app.log'))
LOG_MAX_BYTES = int(os.environ.get('LOG_MAX_BYTES', 5 * 1024 * 1024))
LOG_BACKUP_COUNT = int(os.environ.get('LOG_BACKUP_COUNT', 3))

os.makedirs(os.path.dirname(LOG_FILE) or '.', exist_ok=True)

logging.basicConfig(
    level=os.environ.get('LOG_LEVEL', 'INFO').upper(),
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        RotatingFileHandler(
            LOG_FILE,
            maxBytes=LOG_MAX_BYTES,
            backupCount=LOG_BACKUP_COUNT,
            encoding='utf-8'
        ),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

app = Flask(__name__)

# Configuration from environment variables
app.secret_key = os.environ.get('SECRET_KEY', 'your-secret-key-change-this-in-production')
max_size = int(os.environ.get('MAX_CONTENT_LENGTH', 16 * 1024 * 1024))
app.config['MAX_CONTENT_LENGTH'] = max_size

UPLOAD_FOLDER = tempfile.gettempdir()
AUTH_USERNAME = os.environ.get('AUTH_USERNAME', '')
AUTH_PASSWORD = os.environ.get('AUTH_PASSWORD', '')

# Supported file extensions with descriptions
SUPPORTED_FORMATS = {
    # Word Documents
    '.docx': {'name': 'Word Document', 'icon': '📄', 'app': 'Word'},
    '.docm': {'name': 'Word Macro-Enabled Document', 'icon': '📄', 'app': 'Word'},
    '.dotx': {'name': 'Word Template', 'icon': '📄', 'app': 'Word'},
    '.dotm': {'name': 'Word Macro-Enabled Template', 'icon': '📄', 'app': 'Word'},
    
    # Excel Spreadsheets
    '.xlsx': {'name': 'Excel Workbook', 'icon': '📊', 'app': 'Excel'},
    '.xlsm': {'name': 'Excel Macro-Enabled Workbook', 'icon': '📊', 'app': 'Excel'},
    '.xltx': {'name': 'Excel Template', 'icon': '📊', 'app': 'Excel'},
    '.xltm': {'name': 'Excel Macro-Enabled Template', 'icon': '📊', 'app': 'Excel'},
    
    # PowerPoint Presentations
    '.pptx': {'name': 'PowerPoint Presentation', 'icon': '📽️', 'app': 'PowerPoint'},
    '.pptm': {'name': 'PowerPoint Macro-Enabled Presentation', 'icon': '📽️', 'app': 'PowerPoint'},
    '.potx': {'name': 'PowerPoint Template', 'icon': '📽️', 'app': 'PowerPoint'},
    '.potm': {'name': 'PowerPoint Macro-Enabled Template', 'icon': '📽️', 'app': 'PowerPoint'},
    '.ppsx': {'name': 'PowerPoint Show', 'icon': '📽️', 'app': 'PowerPoint'},
    '.ppsm': {'name': 'PowerPoint Macro-Enabled Show', 'icon': '📽️', 'app': 'PowerPoint'},
    
    # Visio Diagrams
    '.vsdx': {'name': 'Visio Drawing', 'icon': '🔷', 'app': 'Visio'},
    '.vsdm': {'name': 'Visio Macro-Enabled Drawing', 'icon': '🔷', 'app': 'Visio'},
    '.vstx': {'name': 'Visio Template', 'icon': '🔷', 'app': 'Visio'},
    '.vstm': {'name': 'Visio Macro-Enabled Template', 'icon': '🔷', 'app': 'Visio'},
}

VALID_EXTENSIONS = tuple(SUPPORTED_FORMATS.keys())

# Group formats by application
FORMATS_BY_APP = {}
for ext, info in SUPPORTED_FORMATS.items():
    app_name = info['app']
    if app_name not in FORMATS_BY_APP:
        FORMATS_BY_APP[app_name] = []
    FORMATS_BY_APP[app_name].append({
        'ext': ext,
        'name': info['name'],
        'icon': info['icon']
    })

# MIME type mappings
MIME_TYPES = {
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.docm': 'application/vnd.ms-word.document.macroEnabled.12',
    '.dotx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
    '.dotm': 'application/vnd.ms-word.template.macroEnabled.12',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12',
    '.xltx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
    '.xltm': 'application/vnd.ms-excel.template.macroEnabled.12',
    '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    '.pptm': 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
    '.potx': 'application/vnd.openxmlformats-officedocument.presentationml.template',
    '.potm': 'application/vnd.ms-powerpoint.template.macroEnabled.12',
    '.ppsx': 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
    '.ppsm': 'application/vnd.ms-powerpoint.slideshow.macroEnabled.12',
    '.vsdx': 'application/vnd.ms-visio.drawing',
    '.vsdm': 'application/vnd.ms-visio.drawing.macroEnabled.12',
    '.vstx': 'application/vnd.ms-visio.template',
    '.vstm': 'application/vnd.ms-visio.template.macroEnabled.12',
}

# Basic auth decorator
def check_auth(username, password):
    """Check if username/password is valid"""
    if not AUTH_USERNAME or not AUTH_PASSWORD:
        return True
    return username == AUTH_USERNAME and password == AUTH_PASSWORD

def authenticate():
    """Send 401 response"""
    return Response(
        'Authentication required', 401,
        {'WWW-Authenticate': 'Basic realm="Login Required"'}
    )

def requires_auth(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not AUTH_USERNAME or not AUTH_PASSWORD:
            return f(*args, **kwargs)
        auth = request.authorization
        if not auth or not check_auth(auth.username, auth.password):
            logger.warning(f"Failed authentication attempt from {request.remote_addr}")
            return authenticate()
        return f(*args, **kwargs)
    return decorated

HTML_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
    <title>Office XML Injector</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
        }
        .container {
            max-width: 900px;
            margin: 40px auto;
            background: white;
            border-radius: 12px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            padding: 40px;
        }
        h1 {
            color: #333;
            margin-bottom: 10px;
            font-size: 28px;
        }
        .subtitle {
            color: #666;
            margin-bottom: 30px;
            font-size: 14px;
        }
        .form-group {
            margin-bottom: 25px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            color: #333;
            font-weight: 600;
            font-size: 14px;
        }
        input[type="file"] {
            width: 100%;
            padding: 12px;
            border: 2px dashed #667eea;
            border-radius: 8px;
            background: #f8f9ff;
            cursor: pointer;
            transition: all 0.3s;
        }
        input[type="file"]:hover {
            border-color: #764ba2;
            background: #f0f1ff;
        }
        input[type="text"] {
            width: 100%;
            padding: 10px 12px;
            border: 2px solid #e0e0e0;
            border-radius: 8px;
            font-size: 14px;
            transition: border 0.3s;
        }
        input[type="text"]:focus {
            outline: none;
            border-color: #667eea;
        }
        textarea {
            width: 100%;
            padding: 12px;
            border: 2px solid #e0e0e0;
            border-radius: 8px;
            font-family: 'Courier New', monospace;
            font-size: 13px;
            resize: vertical;
            min-height: 150px;
            transition: border 0.3s;
        }
        textarea:focus {
            outline: none;
            border-color: #667eea;
        }
        select {
            width: 100%;
            padding: 10px 12px;
            border: 2px solid #e0e0e0;
            border-radius: 8px;
            font-size: 14px;
            background: white;
            cursor: pointer;
            transition: border 0.3s;
        }
        select:focus {
            outline: none;
            border-color: #667eea;
        }
        .hint {
            font-size: 12px;
            color: #666;
            margin-top: 5px;
        }
        button {
            width: 100%;
            padding: 14px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 8px;
            font-size: 16px;
            font-weight: 600;
            cursor: pointer;
            transition: transform 0.2s, box-shadow 0.2s;
        }
        button:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
        }
        button:active {
            transform: translateY(0);
        }
        .btn-secondary {
            background: linear-gradient(135deg, #48c774 0%, #3a9c5f 100%);
            padding: 10px 20px;
            font-size: 14px;
            width: auto;
            display: inline-flex;
            align-items: center;
            gap: 8px;
        }
        .btn-danger {
            background: linear-gradient(135deg, #f14668 0%, #c92a49 100%);
            padding: 8px 16px;
            font-size: 13px;
            width: auto;
        }
        .alert {
            padding: 12px 16px;
            border-radius: 8px;
            margin-bottom: 20px;
            font-size: 14px;
        }
        .alert-success {
            background: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }
        .alert-error {
            background: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }
        .alert-warning {
            background: #fff3cd;
            color: #856404;
            border: 1px solid #ffc107;
        }
        .alert-info {
            background: #d1ecf1;
            color: #0c5460;
            border: 1px solid #bee5eb;
        }
        .file-limit {
            background: #fff3cd;
            border: 1px solid #ffc107;
            color: #856404;
            padding: 10px;
            border-radius: 6px;
            margin-bottom: 20px;
            font-size: 13px;
        }
        .existing-xml-section {
            background: #fff3cd;
            border: 2px solid #ffc107;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 25px;
            display: none;
        }
        .existing-xml-section.has-xml {
            display: block;
        }
        .existing-xml-section h3 {
            color: #856404;
            font-size: 16px;
            margin-bottom: 12px;
            display: flex;
            align-items: center;
            gap: 8px;
        }
        .xml-item {
            background: white;
            border: 1px solid #ffc107;
            border-radius: 6px;
            padding: 12px;
            margin-bottom: 8px;
        }
        .xml-item-name {
            font-weight: 600;
            color: #856404;
            margin-bottom: 4px;
        }
        .xml-item-preview {
            font-size: 12px;
            color: #666;
            font-family: monospace;
            white-space: pre-wrap;
            word-break: break-all;
            max-height: 60px;
            overflow: hidden;
        }
        .supported-formats {
            background: #e3f2fd;
            border: 1px solid #2196f3;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 25px;
        }
        .supported-formats h3 {
            color: #1976d2;
            font-size: 16px;
            margin-bottom: 15px;
        }
        .format-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 12px;
        }
        .format-app {
            background: white;
            border: 1px solid #2196f3;
            border-radius: 6px;
            padding: 12px;
        }
        .format-app-title {
            font-weight: 600;
            color: #1976d2;
            margin-bottom: 8px;
            display: flex;
            align-items: center;
            gap: 6px;
        }
        .format-details {
            font-size: 11px;
            color: #666;
            margin-top: 4px;
        }
        .xml-parts-container {
            border: 2px solid #e0e0e0;
            border-radius: 8px;
            padding: 20px;
            background: #f8f9fa;
        }
        .xml-part {
            background: white;
            border: 1px solid #dee2e6;
            border-radius: 6px;
            padding: 15px;
            margin-bottom: 15px;
            position: relative;
        }
        .xml-part-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 12px;
        }
        .xml-part-number {
            font-weight: 600;
            color: #667eea;
            font-size: 14px;
        }
        .add-xml-btn-container {
            text-align: center;
            margin-top: 15px;
        }
        .footer {
            margin-top: 30px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
            text-align: center;
            color: #666;
            font-size: 12px;
        }
        .stats {
            display: flex;
            justify-content: center;
            gap: 30px;
            margin-top: 10px;
            flex-wrap: wrap;
        }
        .stat {
            text-align: center;
        }
        .stat-number {
            font-size: 24px;
            font-weight: 700;
            color: #667eea;
        }
        .stat-label {
            font-size: 11px;
            color: #999;
            text-transform: uppercase;
        }
        .collapse-toggle {
            cursor: pointer;
            user-select: none;
            color: #1976d2;
            font-size: 13px;
            margin-top: 10px;
            display: inline-block;
        }
        .collapse-toggle:hover {
            text-decoration: underline;
        }
        .collapsible-content {
            max-height: 0;
            overflow: hidden;
            transition: max-height 0.3s ease;
        }
        .collapsible-content.open {
            max-height: 2000px;
        }

        :root {
            --ink: #172033;
            --muted: #647089;
            --line: #dfe6f1;
            --surface: #ffffff;
            --surface-soft: #f6f8fc;
            --brand: #5b5ce2;
            --brand-dark: #4143b9;
            --brand-soft: #eef0ff;
            --success: #138a63;
            --warning: #946200;
            --shadow: 0 24px 70px rgba(28, 36, 72, .22);
        }

        html { scroll-behavior: smooth; }
        body {
            color: var(--ink);
            background:
                radial-gradient(circle at 8% 8%, rgba(137, 150, 255, .42), transparent 28rem),
                radial-gradient(circle at 92% 88%, rgba(194, 112, 240, .35), transparent 26rem),
                #eef1ff;
            padding: clamp(14px, 3vw, 42px);
            line-height: 1.5;
        }
        body::before {
            content: '';
            position: fixed;
            inset: 0;
            pointer-events: none;
            background: linear-gradient(120deg, rgba(255,255,255,.18), transparent 40%);
        }
        .skip-link {
            position: fixed;
            left: 16px;
            top: -60px;
            z-index: 20;
            background: var(--ink);
            color: white;
            padding: 10px 14px;
            border-radius: 8px;
            text-decoration: none;
        }
        .skip-link:focus { top: 16px; }
        .container {
            max-width: 1120px;
            margin: 0 auto;
            padding: 0;
            overflow: hidden;
            border: 1px solid rgba(255,255,255,.72);
            border-radius: 24px;
            box-shadow: var(--shadow);
            background: rgba(255,255,255,.88);
            backdrop-filter: blur(18px);
        }
        .app-header {
            display: grid;
            grid-template-columns: 1fr auto;
            gap: 24px;
            align-items: start;
            padding: clamp(28px, 5vw, 56px);
            color: white;
            background: linear-gradient(135deg, #272b68 0%, #5152c9 58%, #7760dc 100%);
        }
        .brand-lockup { display: flex; align-items: center; gap: 12px; margin-bottom: 22px; }
        .brand-mark {
            display: grid;
            place-items: center;
            width: 42px;
            height: 42px;
            border-radius: 12px;
            color: #292c72;
            background: #fff;
            font-weight: 800;
            box-shadow: 0 8px 18px rgba(10, 14, 48, .2);
        }
        .eyebrow, .section-kicker {
            margin: 0;
            color: #aeb5ff;
            font-size: 11px;
            font-weight: 800;
            letter-spacing: .12em;
            text-transform: uppercase;
        }
        .app-header h1 {
            margin: 0;
            color: white;
            font-size: clamp(28px, 4vw, 46px);
            line-height: 1.08;
            letter-spacing: -.035em;
        }
        .subtitle {
            max-width: 650px;
            margin: 14px 0 0;
            color: #d9dcff;
            font-size: clamp(15px, 2vw, 18px);
        }
        .header-badge {
            align-self: start;
            padding: 8px 12px;
            border: 1px solid rgba(255,255,255,.22);
            border-radius: 999px;
            color: #e9eaff;
            background: rgba(255,255,255,.1);
            font-size: 12px;
            font-weight: 700;
        }
        .main-content { padding: clamp(22px, 4vw, 48px); }
        .section-heading {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 16px;
            margin-bottom: 18px;
        }
        .section-heading h2 {
            margin: 3px 0 0;
            color: var(--ink);
            font-size: 21px;
            letter-spacing: -.02em;
        }
        .section-intro { margin: -7px 0 20px; color: var(--muted); font-size: 14px; }
        .section-count {
            flex: 0 0 auto;
            padding: 6px 10px;
            border-radius: 999px;
            color: var(--brand-dark);
            background: var(--brand-soft);
            font-size: 12px;
            font-weight: 800;
        }
        .file-limit {
            display: flex;
            align-items: center;
            gap: 12px;
            margin-bottom: 24px;
            padding: 13px 16px;
            border: 1px solid #f0d38c;
            border-radius: 12px;
            color: var(--warning);
            background: #fff9e9;
            font-size: 13px;
        }
        .notice-icon {
            display: grid;
            place-items: center;
            flex: 0 0 auto;
            width: 24px;
            height: 24px;
            border-radius: 50%;
            color: white;
            background: #d89b19;
            font-weight: 800;
        }
        .supported-formats, .xml-parts-container {
            margin-bottom: 28px;
            border: 1px solid var(--line);
            border-radius: 16px;
            background: var(--surface-soft);
        }
        .supported-formats { padding: 22px; }
        .supported-formats h3 { margin: 0; color: var(--ink); font-size: 21px; }
        .format-grid { grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 14px; }
        .format-app {
            min-width: 0;
            padding: 16px;
            border: 1px solid var(--line);
            border-radius: 13px;
            background: var(--surface);
            box-shadow: 0 4px 12px rgba(35, 43, 77, .04);
        }
        .format-app-title {
            margin-bottom: 13px;
            color: var(--ink);
            font-size: 15px;
        }
        .app-icon {
            display: inline-grid;
            place-items: center;
            width: 26px;
            height: 26px;
            margin-right: 4px;
            border-radius: 8px;
            color: var(--brand-dark);
            background: var(--brand-soft);
            font-size: 12px;
            font-weight: 800;
        }
        .format-list { display: grid; gap: 8px; list-style: none; }
        .format-list li { display: flex; align-items: baseline; gap: 8px; color: var(--muted); font-size: 12px; }
        .format-list code { color: var(--brand-dark); font-size: 11px; font-weight: 800; }
        .format-details { margin-top: 13px; color: var(--muted); font-size: 11px; }
        .collapse-toggle {
            display: inline-flex;
            margin-top: 18px;
            padding: 8px 11px;
            border: 1px solid var(--line);
            border-radius: 8px;
            color: var(--brand-dark);
            background: white;
            font-weight: 700;
        }
        .collapse-toggle:hover { text-decoration: none; background: var(--brand-soft); }
        .collapsible-content p { color: var(--muted) !important; }
        .alert { border-radius: 12px; }
        .form-group { margin-bottom: 28px; }
        .form-section {
            padding: 24px;
            border: 1px solid var(--line);
            border-radius: 16px;
            background: var(--surface);
        }
        label { color: var(--ink); }
        .file-drop {
            position: relative;
            display: grid;
            place-items: center;
            gap: 7px;
            min-height: 172px;
            padding: 24px;
            border: 1.5px dashed #8e96ed;
            border-radius: 14px;
            color: var(--muted);
            background: #fafaff;
            text-align: center;
            cursor: pointer;
            transition: border-color .2s, background .2s, transform .2s;
        }
        .file-drop:hover, .file-drop:focus-within, .file-drop.is-dragover {
            border-color: var(--brand);
            background: var(--brand-soft);
            transform: translateY(-1px);
        }
        .file-drop input[type=file] {
            position: absolute;
            inset: 0;
            width: 100%;
            height: 100%;
            padding: 0;
            opacity: 0;
            cursor: pointer;
        }
        .drop-icon { color: var(--brand); font-size: 32px; font-weight: 800; }
        .drop-title { color: var(--ink); font-size: 16px; font-weight: 800; }
        .drop-copy { font-size: 13px; }
        .file-name { color: var(--brand-dark); font-size: 13px; font-weight: 800; }
        .hint { color: var(--muted); }
        input[type=text], textarea, select {
            border: 1px solid var(--line);
            border-radius: 10px;
            color: var(--ink);
            background: white;
            box-shadow: 0 1px 2px rgba(28, 36, 72, .04);
        }
        input[type=text]:focus, textarea:focus, select:focus, button:focus-visible, .collapse-toggle:focus-visible {
            outline: 3px solid rgba(91, 92, 226, .22);
            outline-offset: 2px;
            border-color: var(--brand);
        }
        textarea { min-height: 180px; line-height: 1.55; }
        .xml-parts-container { padding: 14px; }
        .xml-part { margin-bottom: 12px; padding: 18px; border: 1px solid var(--line); border-radius: 12px; }
        .xml-part-number { color: var(--brand-dark); }
        .add-xml-btn-container { margin-top: 14px; }
        button {
            min-height: 46px;
            border-radius: 10px;
            background: linear-gradient(135deg, var(--brand), var(--brand-dark));
            box-shadow: 0 8px 16px rgba(65, 67, 185, .18);
        }
        button:hover { transform: translateY(-1px); box-shadow: 0 10px 22px rgba(65, 67, 185, .24); }
        .btn-secondary { min-height: 40px; color: var(--brand-dark); background: var(--brand-soft); box-shadow: none; }
        .btn-secondary:hover { color: var(--brand-dark); background: #e3e5ff; box-shadow: none; }
        .btn-danger { min-height: 34px; padding: 7px 11px; color: #a52d42; background: #fff0f3; box-shadow: none; }
        .btn-danger:hover { color: #8c2035; background: #ffe2e8; box-shadow: none; }
        .actions { display: flex; align-items: center; gap: 14px; }
        .submit-button { display: flex; align-items: center; justify-content: center; gap: 10px; }
        .submit-button:disabled { cursor: wait; opacity: .72; transform: none; }
        .form-status { min-height: 20px; color: var(--muted); font-size: 13px; }
        .existing-xml-section { padding: 22px; border: 1px solid #efd38c; border-radius: 16px; background: #fffaf0; }
        .existing-xml-section h3 { margin: 0; color: var(--ink); font-size: 21px; }
        .xml-item { border: 1px solid #f0dca9; border-radius: 10px; }
        .xml-item-name { color: var(--warning); }
        .xml-item-preview { max-height: 78px; color: var(--muted); }
        .footer { margin-top: 36px; padding-top: 26px; border-top: 1px solid var(--line); }
        .stats { gap: 0; justify-content: stretch; }
        .stat { flex: 1; padding: 0 16px; border-right: 1px solid var(--line); }
        .stat:first-child { padding-left: 0; }
        .stat:last-child { padding-right: 0; border-right: 0; }
        .stat-number { color: var(--brand-dark); font-size: 22px; }
        .stat-label { color: var(--muted); letter-spacing: .08em; }
        @media (max-width: 850px) {
            .format-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
            .app-header { grid-template-columns: 1fr; }
            .header-badge { justify-self: start; }
        }
        @media (max-width: 560px) {
            body { padding: 0; }
            .container { border-radius: 0; }
            .main-content { padding: 18px; }
            .app-header { padding: 30px 20px; }
            .format-grid { grid-template-columns: 1fr; }
            .form-section, .supported-formats, .existing-xml-section { padding: 16px; }
            .section-heading { display: block; }
            .section-count { display: inline-block; margin-top: 10px; }
            .actions { display: block; }
            .actions button { width: 100%; }
            .stats { display: grid; grid-template-columns: repeat(3, 1fr); }
            .stat { padding: 0 8px; }
            .stat-number { font-size: 18px; }
        }
        @media (prefers-reduced-motion: reduce) {
            *, *::before, *::after { scroll-behavior: auto !important; transition-duration: .01ms !important; animation-duration: .01ms !important; }
        }
    </style>
</head>
<body>
    <a class="skip-link" href="#main-content">Skip to the form</a>
    <div class="container">
        <header class="app-header">
            <div>
                <div class="brand-lockup">
                    <div class="brand-mark" aria-hidden="true">XML</div>
                    <p class="eyebrow">Office Open XML utility</p>
                </div>
                <h1>Microsoft Office XML Injector</h1>
                <p class="subtitle">Add custom XML data to Word, Excel, PowerPoint, and Visio files in a few steps.</p>
            </div>
            <div class="header-badge">Local &amp; private by default</div>
        </header>

        <main class="main-content" id="main-content">
        <div class="file-limit" role="note" aria-label="Upload limit">
            <span class="notice-icon" aria-hidden="true">!</span>
            <span><strong>Upload limit:</strong> {{ max_size_mb }}MB per document.</span>
        </div>
        
        <section id="existingXmlSection" class="existing-xml-section" aria-live="polite" aria-labelledby="existing-xml-heading">
            <div class="section-heading">
                <div>
                    <p class="section-kicker">Document check</p>
                    <h2 id="existing-xml-heading">Existing custom XML detected</h2>
                </div>
                <span class="section-count">Review before adding</span>
            </div>
            <p class="section-intro">This document already contains custom XML parts. New parts will be added alongside them.</p>
            <div id="existingXmlList"></div>
        </section>
        
        <section class="supported-formats" aria-labelledby="formats-heading">
            <div class="section-heading">
                <div>
                    <p class="section-kicker">Works with</p>
                    <h2 id="formats-heading">Supported file formats</h2>
                </div>
                <span class="section-count">{{ format_count }} formats</span>
            </div>
            <div class="format-grid">
                {% for app, formats in formats_by_app.items() %}
                <div class="format-app">
                    <div class="format-app-title">
                        <span class="app-icon" aria-hidden="true">{{ app[0] }}</span>{{ app }}
                    </div>
                    <ul class="format-list">
                        {% for fmt in formats %}
                        <li><code>{{ fmt.ext }}</code><span>{{ fmt.name }}</span></li>
                        {% endfor %}
                    </ul>
                    <div class="format-details">{{ formats|length }} format(s)</div>
                </div>
                {% endfor %}
            </div>
            <button type="button" class="collapse-toggle" id="formatsToggle" aria-expanded="false" aria-controls="formatsList" onclick="toggleFormats()">Show all supported extensions</button>
            <div class="collapsible-content" id="formatsList">
                <p style="margin-top: 15px; font-size: 12px;">
                    <strong>All supported extensions:</strong><br>
                    {{ all_extensions }}
                </p>
            </div>
        </section>
        
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}
        
        <form method="POST" enctype="multipart/form-data" id="uploadForm">
            <section class="form-section form-group" aria-labelledby="upload-heading">
                <div class="section-heading">
                    <div>
                        <p class="section-kicker">Step 1</p>
                        <h2 id="upload-heading">Choose an Office document</h2>
                    </div>
                </div>
                <label class="file-drop" for="file" id="fileDrop">
                    <input type="file" id="file" name="file" accept="{{ accepted_extensions }}" required onchange="handleFileSelected(this)">
                    <span class="drop-icon" aria-hidden="true">↑</span>
                    <span class="drop-title">Drop a file here or browse</span>
                    <span class="drop-copy">Word, Excel, PowerPoint, or Visio · {{ format_count }} formats</span>
                    <span class="file-name" id="fileName">No file selected</span>
                </label>
                <p class="hint" id="fileHint">Your original file stays unchanged. A new processed copy will be downloaded.</p>
            </section>
            
            <section class="form-section form-group" aria-labelledby="xml-heading">
                <div class="section-heading">
                    <div>
                        <p class="section-kicker">Step 2</p>
                        <h2 id="xml-heading">Define custom XML parts</h2>
                    </div>
                    <span class="section-count">One or more</span>
                </div>
                <p class="section-intro">Give each part an optional name, then add the XML content you want embedded.</p>
                <div class="xml-parts-container" id="xmlPartsContainer">
                    <div class="xml-part" data-part-index="0">
                        <div class="xml-part-header">
                            <span class="xml-part-number">XML Part #1</span>
                        </div>
                        <div style="margin-bottom: 18px;">
                            <label for="part_name_0" style="margin-bottom: 4px;">Part Name (optional)</label>
                            <input type="text" id="part_name_0" name="part_name_0" placeholder="e.g., metadata, config, custom_data">
                            <p class="hint">If empty, will be named "item1.xml", "item2.xml", etc.</p>
                        </div>
                        <div>
                            <label for="part_content_0">Content</label>
                            <textarea id="part_content_0" name="part_content_0" placeholder="Enter XML content..." required></textarea>
                        </div>
                    </div>
                </div>
                <div class="add-xml-btn-container">
                    <button type="button" class="btn-secondary" onclick="addXmlPart()">
                        + Add Another XML Part
                    </button>
                </div>
            </section>
            
            <div class="actions">
                <button type="submit" class="submit-button" id="submitButton"><span aria-hidden="true">→</span><span class="button-label">Process document</span></button>
                <div class="form-status" id="formStatus" role="status" aria-live="polite"></div>
            </div>
        </form>
        
        <div class="footer">
            <div class="stats">
                <div class="stat">
                    <div class="stat-number">{{ format_count }}</div>
                    <div class="stat-label">Formats</div>
                </div>
                <div class="stat">
                    <div class="stat-number">{{ max_size_mb }}MB</div>
                    <div class="stat-label">Max Size</div>
                </div>
                <div class="stat">
                    <div class="stat-number">8877</div>
                    <div class="stat-label">Port</div>
                </div>
            </div>
            <p style="margin-top: 15px;">Runs locally or on your own Docker host.</p>
        </div>
        </main>
    </div>

    <script>
        let partCounter = 1;

        function addXmlPart() {
            const container = document.getElementById('xmlPartsContainer');
            const newPart = document.createElement('div');
            newPart.className = 'xml-part';
            newPart.setAttribute('data-part-index', partCounter);
            
            newPart.innerHTML = `
                <div class="xml-part-header">
                    <span class="xml-part-number">XML Part #${partCounter + 1}</span>
                    <button type="button" class="btn-danger" onclick="removeXmlPart(this)">✕ Remove</button>
                </div>
                <div style="margin-bottom: 18px;">
                    <label for="part_name_${partCounter}">Part Name (optional)</label>
                    <input type="text" id="part_name_${partCounter}" name="part_name_${partCounter}" placeholder="e.g., metadata, config, custom_data">
                    <p class="hint">If empty, will be auto-numbered</p>
                </div>
                <div>
                    <label for="part_content_${partCounter}">Content</label>
                    <textarea id="part_content_${partCounter}" name="part_content_${partCounter}" placeholder="Enter XML content..." required></textarea>
                </div>
            `;
            
            container.appendChild(newPart);
            partCounter++;
        }

        function removeXmlPart(button) {
            const part = button.closest('.xml-part');
            part.remove();
            updatePartNumbers();
        }

        function updatePartNumbers() {
            const parts = document.querySelectorAll('.xml-part');
            parts.forEach((part, index) => {
                const numberSpan = part.querySelector('.xml-part-number');
                if (numberSpan) {
                    numberSpan.textContent = `XML Part #${index + 1}`;
                }
            });
        }

        function toggleFormats() {
            const content = document.getElementById('formatsList');
            const toggle = document.getElementById('formatsToggle');
            const isOpen = content.classList.toggle('open');
            toggle.setAttribute('aria-expanded', String(isOpen));
            toggle.textContent = isOpen ? 'Hide supported extensions' : 'Show all supported extensions';
        }

        function escapeHtml(value) {
            const element = document.createElement('div');
            element.textContent = value || '';
            return element.innerHTML;
        }

        function handleFileSelected(input) {
            const fileName = document.getElementById('fileName');
            const fileDrop = document.getElementById('fileDrop');
            const file = input.files[0];

            fileName.textContent = file ? file.name : 'No file selected';
            fileDrop.classList.toggle('has-file', Boolean(file));
            checkExistingXml(file);
        }

        function setupFileDrop() {
            const drop = document.getElementById('fileDrop');
            const input = document.getElementById('file');

            ['dragenter', 'dragover'].forEach(eventName => {
                drop.addEventListener(eventName, event => {
                    event.preventDefault();
                    drop.classList.add('is-dragover');
                });
            });
            ['dragleave', 'drop'].forEach(eventName => {
                drop.addEventListener(eventName, event => {
                    event.preventDefault();
                    drop.classList.remove('is-dragover');
                });
            });
            drop.addEventListener('drop', event => {
                const files = event.dataTransfer.files;
                if (!files.length) return;
                input.files = files;
                handleFileSelected(input);
            });
        }

        function setupFormStatus() {
            const form = document.getElementById('uploadForm');
            const button = document.getElementById('submitButton');
            const label = button.querySelector('.button-label');
            const status = document.getElementById('formStatus');

            form.addEventListener('submit', () => {
                button.disabled = true;
                label.textContent = 'Processing document…';
                status.textContent = 'Checking the document and preparing your download.';
            });
        }

        setupFileDrop();
        setupFormStatus();

        async function checkExistingXml(file) {
            if (!file) return;
            
            const formData = new FormData();
            formData.append('file', file);
            
            try {
                const response = await fetch('/check_xml', {
                    method: 'POST',
                    body: formData
                });
                
                const data = await response.json();
                
                const section = document.getElementById('existingXmlSection');
                const list = document.getElementById('existingXmlList');
                
                if (data.existing_xml && data.existing_xml.length > 0) {
                    section.classList.add('has-xml');
                    list.innerHTML = '';
                    
                    data.existing_xml.forEach(item => {
                        const div = document.createElement('div');
                        div.className = 'xml-item';
                        div.innerHTML = `
                            <div class="xml-item-name">${escapeHtml(item.name)}</div>
                            <div class="xml-item-preview">${escapeHtml(item.preview)}</div>
                        `;
                        list.appendChild(div);
                    });
                } else {
                    section.classList.remove('has-xml');
                }
            } catch (error) {
                section.classList.remove('has-xml');
            }
        }
    </script>
</body>
</html>
"""

def detect_existing_xml(file_path):
    """Detect existing custom XML parts in a document"""
    existing_xml = []
    work_dir = tempfile.mkdtemp()
    
    try:
        if not zipfile.is_zipfile(file_path):
            return existing_xml
        
        with zipfile.ZipFile(file_path, 'r') as zin:
            zin.extractall(work_dir)
        
        customxml_dir = os.path.join(work_dir, 'customXml')
        if os.path.exists(customxml_dir):
            for filename in os.listdir(customxml_dir):
                if filename.endswith('.xml') and not filename.endswith('.rels'):
                    file_path = os.path.join(customxml_dir, filename)
                    try:
                        with open(file_path, 'r', encoding='utf-8') as f:
                            content = f.read()
                            preview = content[:200] + '...' if len(content) > 200 else content
                            existing_xml.append({
                                'name': filename,
                                'preview': preview
                            })
                    except Exception as e:
                        logger.warning(f"Could not read {filename}: {e}")
        
        return existing_xml
    except Exception as e:
        logger.error(f"Error detecting XML: {str(e)}")
        return existing_xml
    finally:
        if os.path.exists(work_dir):
            shutil.rmtree(work_dir)

@app.route('/check_xml', methods=['POST'])
@requires_auth
def check_xml():
    """API endpoint to check for existing XML in uploaded file"""
    if 'file' not in request.files:
        return jsonify({'existing_xml': []})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'existing_xml': []})
    
    try:
        # Save temporarily
        temp_path = os.path.join(UPLOAD_FOLDER, f'check_{datetime.now().timestamp()}_{secure_filename(file.filename)}')
        file.save(temp_path)
        
        existing_xml = detect_existing_xml(temp_path)
        
        # Cleanup
        os.remove(temp_path)
        
        return jsonify({'existing_xml': existing_xml})
    except Exception as e:
        logger.error(f"Error in check_xml: {str(e)}")
        return jsonify({'existing_xml': []})

def inject_custom_xml(input_path, output_path, xml_parts):
    """Inject multiple custom XML parts into an Office Open XML file"""
    work_dir = tempfile.mkdtemp()
    
    try:
        logger.info(f"Processing file: {os.path.basename(input_path)}")
        
        if not zipfile.is_zipfile(input_path):
            raise ValueError("File is not a valid Office document (not a ZIP file)")
        
        with zipfile.ZipFile(input_path, 'r') as zin:
            zin.extractall(work_dir)
        
        customxml_dir = os.path.join(work_dir, 'customXml')
        os.makedirs(customxml_dir, exist_ok=True)
        
        # Find existing items
        existing = [f for f in os.listdir(customxml_dir) if f.startswith('item') and f.endswith('.xml')]
        indices = []
        for f in existing:
            try:
                i = int(f[4:-4])
                indices.append(i)
            except:
                pass
        next_index = (max(indices) + 1) if indices else 1
        
        # Process each XML part
        added_parts = []
        for part in xml_parts:
            part_name = part.get('name', '').strip()
            content = part['content']
            
            # Determine filename
            if part_name:
                # Sanitize custom name
                safe_name = ''.join(c for c in part_name if c.isalnum() or c in ('_', '-'))
                if not safe_name.endswith('.xml'):
                    safe_name += '.xml'
                item_name = safe_name
            else:
                item_name = f'item{next_index}.xml'
                next_index += 1
            
            item_path = os.path.join(customxml_dir, item_name)
            
            # Create XML
            root = ET.Element('customData')
            content_elem = ET.SubElement(root, 'content')
            content_elem.text = content
            tree = ET.ElementTree(root)
            tree.write(item_path, encoding='utf-8', xml_declaration=True)
            
            added_parts.append(item_name)
        
        # Update [Content_Types].xml
        ct_path = os.path.join(work_dir, '[Content_Types].xml')
        ct_tree = ET.parse(ct_path)
        ct_root = ct_tree.getroot()
        
        for item_name in added_parts:
            part_name = f'/customXml/{item_name}'
            exists = False
            for el in ct_root:
                if el.tag.endswith('Override') and el.get('PartName') == part_name:
                    exists = True
                    break
            
            if not exists:
                override = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Override')
                override.set('PartName', part_name)
                override.set('ContentType', 'application/xml')
                ct_root.append(override)
        
        ct_tree.write(ct_path, encoding='utf-8', xml_declaration=False)
        
        # Update _rels/.rels
        rels_path = os.path.join(work_dir, '_rels', '.rels')
        if os.path.exists(rels_path):
            rels_tree = ET.parse(rels_path)
            rels_root = rels_tree.getroot()
        else:
            rels_root = ET.Element('Relationships')
            rels_root.set('xmlns', 'http://schemas.openxmlformats.org/package/2006/relationships')
            rels_tree = ET.ElementTree(rels_root)
        
        # Add relationships for each part
        existing_ids = {rel.get('Id') for rel in rels_root if rel.get('Id')}
        counter = 1
        
        for item_name in added_parts:
            new_id = f'rIdCustom{counter}'
            while new_id in existing_ids:
                counter += 1
                new_id = f'rIdCustom{counter}'
            
            rel = ET.Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
            rel.set('Id', new_id)
            rel.set('Type', 'http://schemas.openxmlformats.org/office/2006/relationships/customXml')
            rel.set('Target', f'customXml/{item_name}')
            rels_root.append(rel)
            existing_ids.add(new_id)
            counter += 1
        
        rels_tree.write(rels_path, encoding='utf-8', xml_declaration=False)
        
        # Repack
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root_dir, dirs, files in os.walk(work_dir):
                for f in files:
                    fp = os.path.join(root_dir, f)
                    arc = os.path.relpath(fp, work_dir)
                    zout.write(fp, arc)
        
        logger.info(f"Successfully created: {os.path.basename(output_path)} with {len(added_parts)} XML part(s)")
        return True
    except Exception as e:
        logger.error(f"Error processing file: {str(e)}")
        raise e
    finally:
        if os.path.exists(work_dir):
            shutil.rmtree(work_dir)

@app.route('/', methods=['GET', 'POST'])
@requires_auth
def index():
    max_size_mb = app.config['MAX_CONTENT_LENGTH'] / (1024 * 1024)
    format_count = len(SUPPORTED_FORMATS)
    accepted_extensions = ','.join(VALID_EXTENSIONS)
    all_extensions = ', '.join(VALID_EXTENSIONS)
    
    if request.method == 'POST':
        logger.info(f"Upload request from {request.remote_addr}")
        
        if 'file' not in request.files:
            logger.warning("No file in request")
            flash('No file uploaded', 'error')
            return render_template_string(HTML_TEMPLATE, 
                max_size_mb=max_size_mb, 
                format_count=format_count,
                accepted_extensions=accepted_extensions,
                formats_by_app=FORMATS_BY_APP,
                all_extensions=all_extensions)
        
        file = request.files['file']
        if file.filename == '':
            logger.warning("Empty filename")
            flash('No file selected', 'error')
            return render_template_string(HTML_TEMPLATE, 
                max_size_mb=max_size_mb, 
                format_count=format_count,
                accepted_extensions=accepted_extensions,
                formats_by_app=FORMATS_BY_APP,
                all_extensions=all_extensions)
        
        file_ext = os.path.splitext(file.filename)[1].lower()
        if file_ext not in VALID_EXTENSIONS:
            logger.warning(f"Invalid file type: {file.filename}")
            flash(f'Unsupported file type. Please upload one of: {", ".join(VALID_EXTENSIONS)}', 'error')
            return render_template_string(HTML_TEMPLATE, 
                max_size_mb=max_size_mb, 
                format_count=format_count,
                accepted_extensions=accepted_extensions,
                formats_by_app=FORMATS_BY_APP,
                all_extensions=all_extensions)
        
        # Collect all XML parts from form
        xml_parts = []
        part_index = 0
        while True:
            content_key = f'part_content_{part_index}'
            name_key = f'part_name_{part_index}'
            
            if content_key not in request.form:
                break
            
            content = request.form.get(content_key, '').strip()
            if content:
                xml_parts.append({
                    'name': request.form.get(name_key, ''),
                    'content': content
                })
            
            part_index += 1
        
        if not xml_parts:
            logger.warning("No XML content provided")
            flash('At least one XML part with content is required', 'error')
            return render_template_string(HTML_TEMPLATE, 
                max_size_mb=max_size_mb, 
                format_count=format_count,
                accepted_extensions=accepted_extensions,
                formats_by_app=FORMATS_BY_APP,
                all_extensions=all_extensions)
        
        input_path = None
        output_path = None
        
        try:
            filename = secure_filename(file.filename)
            timestamp = datetime.now().timestamp()
            input_path = os.path.join(UPLOAD_FOLDER, f'input_{timestamp}_{filename}')
            file.save(input_path)
            
            if not os.path.exists(input_path) or os.path.getsize(input_path) == 0:
                raise ValueError("Failed to save uploaded file or file is empty")
            
            # Detect existing XML
            existing_xml = detect_existing_xml(input_path)
            if existing_xml:
                flash(f'Note: Document already contains {len(existing_xml)} custom XML part(s)', 'info')
            
            base_name = os.path.splitext(filename)[0]
            output_filename = f'{base_name}_with_customxml{file_ext}'
            output_path = os.path.join(UPLOAD_FOLDER, f'output_{timestamp}_{output_filename}')
            
            inject_custom_xml(input_path, output_path, xml_parts)
            
            if not os.path.exists(output_path) or os.path.getsize(output_path) == 0:
                raise ValueError("Failed to create output file or file is empty")
            
            logger.info(f"Successfully processed {filename} with {len(xml_parts)} XML part(s)")
            
            mime_type = MIME_TYPES.get(file_ext, 'application/octet-stream')
            
            response = send_file(
                output_path,
                as_attachment=True,
                download_name=output_filename,
                mimetype=mime_type
            )
            
            @response.call_on_close
            def cleanup():
                try:
                    if input_path and os.path.exists(input_path):
                        os.remove(input_path)
                    if output_path and os.path.exists(output_path):
                        os.remove(output_path)
                except Exception as e:
                    logger.error(f"Cleanup error: {str(e)}")
            
            return response
            
        except Exception as e:
            logger.error(f"Error processing file: {str(e)}", exc_info=True)
            flash(f'Error processing file: {str(e)}', 'error')
            
            try:
                if input_path and os.path.exists(input_path):
                    os.remove(input_path)
                if output_path and os.path.exists(output_path):
                    os.remove(output_path)
            except Exception as cleanup_error:
                logger.error(f"Cleanup error: {str(cleanup_error)}")
            
            return render_template_string(HTML_TEMPLATE, 
                max_size_mb=max_size_mb, 
                format_count=format_count,
                accepted_extensions=accepted_extensions,
                formats_by_app=FORMATS_BY_APP,
                all_extensions=all_extensions)
    
    return render_template_string(HTML_TEMPLATE, 
        max_size_mb=max_size_mb, 
        format_count=format_count,
        accepted_extensions=accepted_extensions,
        formats_by_app=FORMATS_BY_APP,
        all_extensions=all_extensions)

if __name__ == '__main__':
    logger.info(f"Starting Microsoft Office XML Injector on port 8877")
    logger.info(f"Supported formats: {len(SUPPORTED_FORMATS)} ({', '.join(VALID_EXTENSIONS)})")
    logger.info(f"Max file size: {app.config['MAX_CONTENT_LENGTH'] / (1024 * 1024)}MB")
    logger.info(f"Authentication: {'Enabled' if AUTH_USERNAME and AUTH_PASSWORD else 'Disabled'}")
    
    app.run(host='0.0.0.0', port=8877, debug=False)
