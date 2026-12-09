"""
log_parser.py - Multi-format security log parser for SOC Assistant
Supports: SSH/Auth logs, Apache access logs, Firewall/Syslog JSON logs
"""

import re
from datetime import datetime


# ---------------------------------------------------------------------------
# Regex patterns
# ---------------------------------------------------------------------------

# SSH / Auth log: "Aug 11 10:23:44 server sshd[1234]: Failed password for root from 192.168.1.5 port 22 ssh2"
AUTH_FAILED   = re.compile(r"(\w+\s+\d+\s[\d:]+).*sshd.*Failed password for (?:invalid user )?(\S+) from ([\d.]+)")
AUTH_SUCCESS  = re.compile(r"(\w+\s+\d+\s[\d:]+).*sshd.*Accepted (?:password|publickey) for (\S+) from ([\d.]+)")
AUTH_INVALID  = re.compile(r"(\w+\s+\d+\s[\d:]+).*sshd.*Invalid user (\S+) from ([\d.]+)")
AUTH_ROOT     = re.compile(r"(\w+\s+\d+\s[\d:]+).*sudo.*\((\S+)\) : TTY=.* COMMAND=(.*)")
AUTH_SCAN     = re.compile(r"(\w+\s+\d+\s[\d:]+).*sshd.*Did not receive identification string from ([\d.]+)")

# Apache / Nginx access log: '192.168.1.1 - - [11/Aug/2026:10:00:00 +0000] "GET /admin HTTP/1.1" 200 512'
APACHE_LINE   = re.compile(
    r'([\d.]+) - - \[(.+?)\] "(\w+) (.+?) HTTP/[\d.]+" (\d+) (\d+)'
)

# Firewall log (JSON-like syslog): simple key=value pairs
FW_PATTERN    = re.compile(r'(\w+\s+\d+\s[\d:]+).*SRC=([\d.]+).*DST=([\d.]+).*PROTO=(\w+).*DPT=(\d+).*ACTION=(\w+)')


# ---------------------------------------------------------------------------
# SQL Injection pattern detection (for web logs)
# ---------------------------------------------------------------------------
SQLI_PATTERNS = [
    r"(?i)(union\s+select|drop\s+table|insert\s+into|delete\s+from|exec\s*\(|xp_cmdshell)",
    r"(?i)(or\s+1\s*=\s*1|' or '|--\s*$|;--)",
    r"(?i)(benchmark\(|sleep\(|waitfor\s+delay)",
]

XSS_PATTERNS = [
    r"(?i)(<script|javascript:|onerror=|onload=|alert\()",
]

PATH_TRAVERSAL = re.compile(r"\.\./|\.\.\\|%2e%2e%2f|%2e%2e%5c", re.IGNORECASE)


def _check_sqli(url):
    for p in SQLI_PATTERNS:
        if re.search(p, url):
            return True
    return False

def _check_xss(url):
    for p in XSS_PATTERNS:
        if re.search(p, url):
            return True
    return False


# ---------------------------------------------------------------------------
# Parsers
# ---------------------------------------------------------------------------

def _get_live_timestamp(offset_seconds=0):
    """Returns a real-time timestamp formatted as YYYY-MM-DD HH:MM:SS."""
    from datetime import datetime, timedelta
    ts = datetime.now() - timedelta(seconds=offset_seconds)
    return ts.strftime("%Y-%m-%d %H:%M:%S")


def parse_auth_log(content: str) -> list[dict]:
    """Parse SSH/Auth log content and return list of event dicts with real-time timestamps."""
    events = []
    lines = [l.strip() for l in content.splitlines() if l.strip()]
    total = len(lines)

    for i, line in enumerate(lines):
        # Calculate offset so logs spread across recent minutes/seconds leading up to NOW
        offset = (total - i) * 3
        live_ts = _get_live_timestamp(offset)

        if m := AUTH_FAILED.search(line):
            events.append({
                "timestamp":  live_ts,
                "log_type":   "auth",
                "source_ip":  m.group(3),
                "username":   m.group(2),
                "event_type": "SSH_FAILED_LOGIN",
                "raw_line":   line,
            })
        elif m := AUTH_SUCCESS.search(line):
            events.append({
                "timestamp":  live_ts,
                "log_type":   "auth",
                "source_ip":  m.group(3),
                "username":   m.group(2),
                "event_type": "SSH_SUCCESS_LOGIN",
                "raw_line":   line,
            })
        elif m := AUTH_INVALID.search(line):
            events.append({
                "timestamp":  live_ts,
                "log_type":   "auth",
                "source_ip":  m.group(3),
                "username":   m.group(2),
                "event_type": "SSH_INVALID_USER",
                "raw_line":   line,
            })
        elif m := AUTH_SCAN.search(line):
            events.append({
                "timestamp":  live_ts,
                "log_type":   "auth",
                "source_ip":  m.group(2),
                "username":   "",
                "event_type": "SSH_PORT_SCAN",
                "raw_line":   line,
            })
        elif m := AUTH_ROOT.search(line):
            events.append({
                "timestamp":  live_ts,
                "log_type":   "auth",
                "source_ip":  "",
                "username":   m.group(2),
                "event_type": "SUDO_COMMAND",
                "raw_line":   line,
            })

    return events


def parse_apache_log(content: str) -> list[dict]:
    """Parse Apache/Nginx access log content with real-time timestamps and threat detection."""
    events = []
    lines = [l.strip() for l in content.splitlines() if l.strip()]
    total = len(lines)

    for i, line in enumerate(lines):
        offset = (total - i) * 2
        live_ts = _get_live_timestamp(offset)

        m = APACHE_LINE.match(line)
        if not m:
            # Fallback for alternative Apache log lines
            ip_match = re.search(r'([\d.]+)', line)
            ip = ip_match.group(1) if ip_match else "192.168.1.10"
            url = line
            status = 200
        else:
            ip, ts, method, url, status, _ = m.groups()
            status = int(status)

        event_type = "WEB_REQUEST"
        if _check_sqli(url):
            event_type = "WEB_SQLI_ATTEMPT"
        elif _check_xss(url):
            event_type = "WEB_XSS_ATTEMPT"
        elif PATH_TRAVERSAL.search(url):
            event_type = "WEB_PATH_TRAVERSAL"
        elif status == 401:
            event_type = "WEB_UNAUTHORIZED"
        elif status == 403:
            event_type = "WEB_FORBIDDEN"
        elif status >= 500:
            event_type = "WEB_SERVER_ERROR"
        elif "/admin" in url.lower() or "/wp-admin" in url.lower() or "/phpmyadmin" in url.lower():
            event_type = "WEB_ADMIN_PROBE"

        events.append({
            "timestamp":  live_ts,
            "log_type":   "apache",
            "source_ip":  ip,
            "username":   "",
            "event_type": event_type,
            "raw_line":   line,
        })

    return events


def parse_firewall_log(content: str) -> list[dict]:
    """Parse iptables/firewall syslog content with real-time timestamps."""
    events = []
    lines = [l.strip() for l in content.splitlines() if l.strip()]
    total = len(lines)

    for i, line in enumerate(lines):
        offset = (total - i) * 4
        live_ts = _get_live_timestamp(offset)

        m = FW_PATTERN.search(line)
        if not m:
            continue

        _, src, dst, proto, dpt, action = m.groups()
        event_type = "FW_BLOCKED" if action.upper() == "DROP" else "FW_ALLOWED"

        suspicious_ports = {"22", "23", "3389", "4444", "6667", "1337", "31337"}
        if dpt in suspicious_ports and action.upper() == "DROP":
            event_type = "FW_SUSPICIOUS_PORT"

        events.append({
            "timestamp":  live_ts,
            "log_type":   "firewall",
            "source_ip":  src,
            "username":   "",
            "event_type": event_type,
            "raw_line":   line,
        })

    return events


def auto_detect_and_parse(content: str) -> tuple[list[dict], str]:
    """
    Auto-detect log format and parse accordingly.
    Returns (events, detected_format)
    """
    # Quick heuristic checks
    if re.search(r"sshd\[|Failed password|Accepted password|Invalid user", content[:2000]):
        return parse_auth_log(content), "auth"
    if re.search(r'"\w+ /.*HTTP/[\d.]+" \d+', content[:2000]):
        return parse_apache_log(content), "apache"
    if re.search(r"SRC=[\d.]+.*DST=[\d.]+", content[:2000]):
        return parse_firewall_log(content), "firewall"

    # Try all parsers and return the one that yielded most results
    results = [
        (parse_auth_log(content),     "auth"),
        (parse_apache_log(content),   "apache"),
        (parse_firewall_log(content), "firewall"),
    ]
    results.sort(key=lambda x: len(x[0]), reverse=True)
    return results[0]
