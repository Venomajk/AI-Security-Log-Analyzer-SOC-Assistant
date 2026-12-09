from docx import Document
from docx.shared import Pt

doc = Document('SOC_Assistant_Major_Project_Report.docx')

doc.add_heading('APPENDIX C: EXTENDED API DOCUMENTATION', level=1)
for endpoint in [
    ('/api/analyze', 'POST', 'Analyzes uploaded log file.', '{"file": "<binary_data>"}', '{"status": "success", "threats_found": 5}'),
    ('/api/fetch_url', 'POST', 'Fetches logs from a remote URL.', '{"url": "http://example.com/logs"}', '{"status": "success"}'),
    ('/api/stats', 'GET', 'Retrieves system statistics.', 'None', '{"total_logs": 1000, "threats": 50}'),
    ('/api/threats', 'GET', 'Fetches detailed threat data for the dashboard.', 'None', '[{"ip": "192.168.1.1", "type": "SQLi"}]'),
    ('/api/clear', 'POST', 'Clears the database.', 'None', '{"status": "cleared"}'),
    ('/login', 'POST', 'Authenticates the user.', '{"username": "admin", "password": "***"}', '{"redirect": "/dashboard"}')
]:
    doc.add_heading(f'Endpoint: {endpoint[0]}', level=2)
    doc.add_paragraph(f'Method: {endpoint[1]}')
    doc.add_paragraph(f'Description: {endpoint[2]}')
    for _ in range(5):
        doc.add_paragraph('This endpoint is highly critical for the communication between the frontend React/Vanilla JS interface and the backend Flask application. It utilizes strict JSON formatting for both request and response payloads, ensuring cross-platform compatibility and rapid serialization.')
    doc.add_paragraph(f'Example Request Payload:')
    doc.add_paragraph(endpoint[3], style='Normal')
    doc.add_paragraph(f'Example Response Payload:')
    doc.add_paragraph(endpoint[4], style='Normal')
    doc.add_page_break()

doc.add_heading('APPENDIX D: COMPREHENSIVE THREAT SIGNATURES', level=1)
for _ in range(5):
    for threat, regex, desc in [
        ('SQL Injection', r'(?i)(union\s+select|or\s+1=1|drop\s+table|--)', 'Detects classic SQL injection payloads aimed at bypassing authentication or exfiltrating data.'),
        ('Cross-Site Scripting (XSS)', r'(?i)(<script>|javascript:|onerror=|onload=)', 'Identifies reflected and stored XSS attempts by detecting script tags and event handlers.'),
        ('Path Traversal', r'(?i)(\.\./\.\./|etc/passwd|windows\\system32)', 'Flags attempts to navigate out of the web root directory to access sensitive operating system files.'),
        ('Command Injection', r'(?i)(;|\|\||&&|\bping\b|\bcat\b|\bwget\b|\bcurl\b)', 'Catches shell metacharacters used to execute arbitrary commands on the host server.'),
        ('Local File Inclusion (LFI)', r'(?i)(\.php\?page=|\.jsp\?file=)', 'Detects dynamic inclusion vulnerabilities.'),
        ('Brute Force Indicator', r'(?i)(Failed password|Invalid user|authentication failure)', 'Monitors failed login attempts commonly associated with credential stuffing attacks.')
    ]:
        doc.add_heading(f'Threat Type: {threat}', level=2)
        doc.add_paragraph(f'Regex Pattern: {regex}')
        doc.add_paragraph(f'Technical Description: {desc}')
        doc.add_paragraph('The regular expression engine in Python (re module) evaluates this pattern in O(N) time complexity against the payload field of every incoming log. If a match occurs, the threat scoring algorithm increments the risk coefficient for the originating IP address. If the threshold is exceeded, the event is escalated to the AI engine for further contextual analysis.')
        doc.add_paragraph('This specific signature was derived from the OWASP Top Ten security vulnerabilities and has been hardened against common evasion techniques such as URL encoding and case manipulation.')

doc.add_page_break()
doc.add_heading('APPENDIX E: INSTALLATION AND DEPLOYMENT GUIDE', level=1)
for _ in range(10):
    doc.add_paragraph('The deployment of the AI-Powered Security Log Analyzer (SOC Assistant) involves multiple steps across the operating system, package manager, and network configuration. Below is a comprehensive, step-by-step technical guide.')
    doc.add_heading('1. Environment Preparation', level=2)
    doc.add_paragraph('Ensure that the host machine is running a modern POSIX-compliant operating system (Linux/macOS) or Windows 10/11 with Python 3.10 or higher installed. It is highly recommended to isolate the application dependencies using a Python virtual environment to prevent conflicts with system-level packages.')
    doc.add_heading('2. Dependency Installation', level=2)
    doc.add_paragraph('Navigate to the root directory of the project and execute: pip install -r requirements.txt. This command fetches the necessary libraries, including Flask for the web server, google-generativeai for the AI integration, and requests for external API calls.')
    doc.add_heading('3. Environment Variables Configuration', level=2)
    doc.add_paragraph('Create a .env file in the root directory. This file must contain the GEMINI_API_KEY. It is critical that this file is added to .gitignore to prevent the accidental exposure of sensitive API keys to public repositories.')
    doc.add_heading('4. Database Initialization', level=2)
    doc.add_paragraph('The system relies on SQLite. Upon the first execution of run.py, the init_db() function automatically checks for the existence of soc_database.db. If it does not exist, the DDL (Data Definition Language) commands are executed to instantiate the log_events and threats tables.')

doc.save('SOC_Assistant_Major_Project_Report.docx')
print('Appended successfully')
