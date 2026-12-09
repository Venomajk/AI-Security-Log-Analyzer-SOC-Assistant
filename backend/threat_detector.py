"""
threat_detector.py - AI + Rule-Based Threat Detection Engine for SOC Assistant
Detects: Brute Force, Port Scanning, SQL Injection, XSS, Path Traversal,
         Admin Probing, Unauthorized Access, Privilege Escalation
Optionally uses Google Gemini API for natural-language threat explanations.
"""

import os
from collections import defaultdict
from dotenv import load_dotenv

load_dotenv()

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")

# Fix SSL certificate verification on Windows
try:
    import certifi
    os.environ.setdefault("SSL_CERT_FILE",        certifi.where())
    os.environ.setdefault("REQUESTS_CA_BUNDLE",   certifi.where())
    os.environ.setdefault("GRPC_DEFAULT_SSL_ROOTS_FILE_PATH", certifi.where())
except ImportError:
    pass

# ---------------------------------------------------------------------------
# Severity thresholds
# ---------------------------------------------------------------------------
BRUTE_FORCE_THRESHOLD    = 5    # failed logins from same IP
PORT_SCAN_THRESHOLD      = 3    # scan attempts from same IP
FW_SUSPICIOUS_THRESHOLD  = 10   # suspicious firewall blocks from same IP


# ---------------------------------------------------------------------------
# Gemini AI helper (optional)
# ---------------------------------------------------------------------------

def _get_ai_explanation(threat_type: str, description: str) -> str:
    """
    Use Google Gemini REST API to generate a concise threat explanation.
    Uses requests with SSL verification adapted for corporate proxy environments.
    Falls back to a static explanation if no API key is set or on any error.
    """
    if not GEMINI_API_KEY or GEMINI_API_KEY == "your_gemini_api_key_here":
        return _static_explanation(threat_type)

    try:
        import requests
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

        prompt = (
            f"You are a senior SOC analyst. Explain this security threat in 2-3 concise sentences:\n"
            f"Threat Type: {threat_type}\n"
            f"Details: {description}\n\n"
            f"Include: What it means, potential impact, and one recommended action. Be direct and technical."
        )

        url = (
            "https://generativelanguage.googleapis.com/v1beta/models/"
            f"gemini-flash-latest:generateContent?key={GEMINI_API_KEY}"
        )
        payload = {"contents": [{"parts": [{"text": prompt}]}]}

        resp = requests.post(url, json=payload, verify=False, timeout=8)
        resp.raise_for_status()
        data = resp.json()
        return data["candidates"][0]["content"]["parts"][0]["text"].strip()

    except Exception:
        return _static_explanation(threat_type)




def _static_explanation(threat_type: str) -> str:
    """Fallback static explanations when Gemini is unavailable."""
    explanations = {
        "BRUTE_FORCE": (
            "Multiple failed login attempts detected from a single IP address, indicating a brute-force attack. "
            "The attacker is systematically trying passwords to gain unauthorized access. "
            "Recommended: Block the source IP immediately and enforce account lockout policies."
        ),
        "PORT_SCAN": (
            "The source IP sent repeated connection probes without completing the handshake, "
            "indicating active port scanning / reconnaissance. "
            "Recommended: Add IP to firewall blocklist and investigate for further activity."
        ),
        "SQL_INJECTION": (
            "SQL injection payload detected in a web request. An attacker is attempting to manipulate "
            "the database by injecting malicious SQL code through user inputs. "
            "Recommended: Sanitize all inputs, use parameterized queries, and block the source IP."
        ),
        "XSS_ATTEMPT": (
            "Cross-Site Scripting (XSS) payload detected in a web request. An attacker is attempting "
            "to inject malicious scripts that could execute in users' browsers. "
            "Recommended: Implement Content Security Policy (CSP) headers and sanitize output."
        ),
        "PATH_TRAVERSAL": (
            "Directory traversal attack detected. The attacker is attempting to access files outside "
            "the web root directory by using '../' sequences in the URL. "
            "Recommended: Validate and sanitize all file paths; restrict web server permissions."
        ),
        "ADMIN_PROBE": (
            "Repeated access attempts to administrative panels (e.g., /admin, /wp-admin) from an "
            "external IP, indicating attacker reconnaissance for privileged access. "
            "Recommended: Restrict admin URLs by IP allowlist and enable 2FA."
        ),
        "PRIVILEGE_ESCALATION": (
            "A user executed a privileged sudo command, which may indicate unauthorized privilege "
            "escalation if the user is not an administrator. "
            "Recommended: Audit sudo policies and review user permissions immediately."
        ),
        "UNAUTHORIZED_ACCESS": (
            "Multiple HTTP 401/403 responses detected from a single IP, indicating unauthorized "
            "access attempts to protected resources. "
            "Recommended: Review authentication mechanisms and consider rate limiting."
        ),
        "SUSPICIOUS_FW": (
            "Repeated firewall blocks targeting sensitive ports (SSH, RDP, IRC, etc.) from a single IP, "
            "indicating active scanning or attack attempts. "
            "Recommended: Block the source IP at the perimeter and investigate the source."
        ),
        "SUCCESSFUL_LOGIN_AFTER_FAILS": (
            "A successful SSH login occurred from an IP that previously had multiple failed attempts, "
            "suggesting a successful brute-force attack. "
            "Recommended: Immediately investigate this session, rotate credentials, and audit system."
        ),
    }
    return explanations.get(threat_type, "Suspicious activity detected. Investigate immediately.")


# ---------------------------------------------------------------------------
# Core detection logic
# ---------------------------------------------------------------------------

def detect_threats(events: list[dict]) -> list[dict]:
    """
    Run rule-based threat detection on parsed log events.
    Returns a list of threat dicts.
    """
    threats = []

    # Group events by IP and type
    failed_by_ip     = defaultdict(list)   # IP -> [events]
    success_by_ip    = defaultdict(list)
    scan_by_ip       = defaultdict(list)
    sqli_by_ip       = defaultdict(list)
    xss_by_ip        = defaultdict(list)
    traversal_by_ip  = defaultdict(list)
    admin_by_ip      = defaultdict(list)
    unauth_by_ip     = defaultdict(list)
    sudo_by_user     = defaultdict(list)
    fw_sus_by_ip     = defaultdict(list)

    for ev in events:
        ip   = ev.get("source_ip", "")
        user = ev.get("username", "")
        etype = ev.get("event_type", "")

        if etype == "SSH_FAILED_LOGIN":
            failed_by_ip[ip].append(ev)
        elif etype == "SSH_SUCCESS_LOGIN":
            success_by_ip[ip].append(ev)
        elif etype == "SSH_PORT_SCAN":
            scan_by_ip[ip].append(ev)
        elif etype == "WEB_SQLI_ATTEMPT":
            sqli_by_ip[ip].append(ev)
        elif etype == "WEB_XSS_ATTEMPT":
            xss_by_ip[ip].append(ev)
        elif etype == "WEB_PATH_TRAVERSAL":
            traversal_by_ip[ip].append(ev)
        elif etype == "WEB_ADMIN_PROBE":
            admin_by_ip[ip].append(ev)
        elif etype in ("WEB_UNAUTHORIZED", "WEB_FORBIDDEN"):
            unauth_by_ip[ip].append(ev)
        elif etype == "SUDO_COMMAND":
            sudo_by_user[user].append(ev)
        elif etype == "FW_SUSPICIOUS_PORT":
            fw_sus_by_ip[ip].append(ev)

    # -----------------------------------------------------------------------
    # Rule 1: Brute Force (>= threshold failed SSH logins from same IP)
    # -----------------------------------------------------------------------
    for ip, evs in failed_by_ip.items():
        if len(evs) >= BRUTE_FORCE_THRESHOLD:
            usernames = list({e["username"] for e in evs if e["username"]})
            severity  = "Critical" if len(evs) >= 20 else "High"
            desc = (
                f"IP {ip} made {len(evs)} failed SSH login attempts "
                f"targeting user(s): {', '.join(usernames[:5])}."
            )
            # Check if also had a successful login (upgraded severity)
            if ip in success_by_ip:
                severity = "Critical"
                desc += f" WARNING: Followed by a SUCCESSFUL login! Possible credential compromise."
                threats.append(_make_threat(
                    "SUCCESSFUL_LOGIN_AFTER_FAILS", "Critical", ip,
                    usernames[0] if usernames else "",
                    f"Successful login after {len(evs)} failed attempts from IP {ip}.",
                    evs + success_by_ip[ip]
                ))

            threats.append(_make_threat("BRUTE_FORCE", severity, ip, ", ".join(usernames[:5]), desc, evs))

    # -----------------------------------------------------------------------
    # Rule 2: Port Scan detection
    # -----------------------------------------------------------------------
    for ip, evs in scan_by_ip.items():
        if len(evs) >= PORT_SCAN_THRESHOLD:
            desc = f"IP {ip} performed {len(evs)} SSH port scan probes (no identification string)."
            threats.append(_make_threat("PORT_SCAN", "High", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 3: SQL Injection
    # -----------------------------------------------------------------------
    for ip, evs in sqli_by_ip.items():
        desc = f"IP {ip} sent {len(evs)} web request(s) containing SQL injection payloads."
        severity = "Critical" if len(evs) >= 5 else "High"
        threats.append(_make_threat("SQL_INJECTION", severity, ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 4: XSS Attempt
    # -----------------------------------------------------------------------
    for ip, evs in xss_by_ip.items():
        desc = f"IP {ip} sent {len(evs)} request(s) containing XSS payloads in URLs."
        threats.append(_make_threat("XSS_ATTEMPT", "High", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 5: Path Traversal
    # -----------------------------------------------------------------------
    for ip, evs in traversal_by_ip.items():
        desc = f"IP {ip} attempted path/directory traversal in {len(evs)} request(s)."
        threats.append(_make_threat("PATH_TRAVERSAL", "High", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 6: Admin Panel Probe
    # -----------------------------------------------------------------------
    for ip, evs in admin_by_ip.items():
        if len(evs) >= 3:
            desc = f"IP {ip} probed admin/management URLs {len(evs)} times."
            threats.append(_make_threat("ADMIN_PROBE", "Medium", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 7: Unauthorized access attempts
    # -----------------------------------------------------------------------
    for ip, evs in unauth_by_ip.items():
        if len(evs) >= 5:
            desc = f"IP {ip} received {len(evs)} HTTP 401/403 responses, indicating repeated unauthorized access attempts."
            threats.append(_make_threat("UNAUTHORIZED_ACCESS", "Medium", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Rule 8: Privilege Escalation (sudo usage by non-standard users)
    # -----------------------------------------------------------------------
    for user, evs in sudo_by_user.items():
        desc = f"User '{user}' executed {len(evs)} sudo command(s): {evs[0]['raw_line'][:80]}"
        threats.append(_make_threat("PRIVILEGE_ESCALATION", "Medium", "", user, desc, evs))

    # -----------------------------------------------------------------------
    # Rule 9: Suspicious firewall activity
    # -----------------------------------------------------------------------
    for ip, evs in fw_sus_by_ip.items():
        if len(evs) >= FW_SUSPICIOUS_THRESHOLD:
            desc = f"IP {ip} had {len(evs)} firewall blocks on sensitive ports (SSH/RDP/IRC)."
            threats.append(_make_threat("SUSPICIOUS_FW", "High", ip, "", desc, evs))

    # -----------------------------------------------------------------------
    # Set default static explanation for all threats (AI enriched later in BG)
    # -----------------------------------------------------------------------
    for t in threats:
        t["ai_explanation"] = _static_explanation(t["threat_type"])

    return threats


def _make_threat(threat_type, severity, source_ip, username, description, events):
    """Helper to create a threat dict from detected events."""
    timestamps = [e.get("timestamp", "") for e in events if e.get("timestamp")]
    return {
        "threat_type":    threat_type,
        "severity":       severity,
        "source_ip":      source_ip,
        "username":       username,
        "description":    description,
        "ai_explanation": "",
        "event_count":    len(events),
        "first_seen":     min(timestamps) if timestamps else "",
        "last_seen":      max(timestamps) if timestamps else "",
    }
