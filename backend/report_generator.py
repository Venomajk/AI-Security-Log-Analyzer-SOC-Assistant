"""
report_generator.py - Incident Report Generator for SOC Assistant
Generates a formatted text-based security incident report.
"""

from datetime import datetime


SEVERITY_EMOJI = {
    "Critical": "🔴",
    "High":     "🟠",
    "Medium":   "🟡",
    "Low":      "🟢",
}


def generate_report(threats: list[dict], stats: dict, top_ips: list[dict]) -> str:
    """
    Generate a full-text incident report from threat data.
    Returns the report as a string.
    """
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total = len(threats)

    lines = []
    lines.append("=" * 72)
    lines.append("         AI-POWERED SOC ASSISTANT — SECURITY INCIDENT REPORT")
    lines.append("=" * 72)
    lines.append(f"  Generated  : {now}")
    lines.append(f"  Total Threats Detected: {total}")
    lines.append("-" * 72)

    # ── Executive Summary ──────────────────────────────────────────────────
    lines.append("\n[EXECUTIVE SUMMARY]")
    lines.append(
        f"  This report summarizes {total} security threat(s) detected during log analysis. "
        "Immediate attention is required for Critical and High severity items."
    )
    lines.append("")

    # ── Severity Breakdown ─────────────────────────────────────────────────
    lines.append("[SEVERITY BREAKDOWN]")
    for sev in ["Critical", "High", "Medium", "Low"]:
        count = stats.get(sev, 0)
        emoji = SEVERITY_EMOJI.get(sev, "⚪")
        lines.append(f"  {emoji} {sev:<10}: {count} threat(s)")
    lines.append("")

    # ── Top Attacking IPs ──────────────────────────────────────────────────
    if top_ips:
        lines.append("[TOP ATTACKING IP ADDRESSES]")
        for i, entry in enumerate(top_ips[:10], 1):
            lines.append(f"  {i:>2}. {entry['source_ip']:<20} — {entry['total']} event(s)")
        lines.append("")

    # ── Threat Details ─────────────────────────────────────────────────────
    lines.append("[DETAILED THREAT ANALYSIS]")
    lines.append("-" * 72)

    for i, t in enumerate(threats, 1):
        emoji = SEVERITY_EMOJI.get(t["severity"], "⚪")
        lines.append(f"\n  [{i}] {emoji} [{t['severity'].upper()}] {t['threat_type'].replace('_', ' ')}")
        if t.get("source_ip"):
            lines.append(f"      Source IP  : {t['source_ip']}")
        if t.get("username"):
            lines.append(f"      Username   : {t['username']}")
        lines.append(f"      Events     : {t['event_count']}")
        if t.get("first_seen"):
            lines.append(f"      First Seen : {t['first_seen']}")
        if t.get("last_seen"):
            lines.append(f"      Last Seen  : {t['last_seen']}")
        lines.append(f"      Details    : {t['description']}")
        if t.get("ai_explanation"):
            # Word-wrap AI explanation at 65 chars
            explanation = t["ai_explanation"]
            lines.append("      AI Analysis:")
            for chunk in _wrap(explanation, 65):
                lines.append(f"        {chunk}")
        lines.append("  " + "-" * 68)

    # ── Recommendations ────────────────────────────────────────────────────
    lines.append("\n[RECOMMENDED IMMEDIATE ACTIONS]")
    recommendations = _build_recommendations(threats)
    for r in recommendations:
        lines.append(f"  • {r}")

    lines.append("\n" + "=" * 72)
    lines.append("  END OF REPORT — AI-Powered SOC Assistant")
    lines.append("=" * 72)

    return "\n".join(lines)


def _wrap(text: str, width: int) -> list[str]:
    """Simple word-wrap utility."""
    words  = text.split()
    lines  = []
    current = ""
    for word in words:
        if len(current) + len(word) + 1 <= width:
            current = f"{current} {word}".strip()
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines


def _build_recommendations(threats: list[dict]) -> list[str]:
    """Generate context-aware recommendations based on detected threats."""
    recs = set()
    types = {t["threat_type"] for t in threats}
    ips   = {t["source_ip"] for t in threats if t.get("source_ip")}

    if "BRUTE_FORCE" in types or "SUCCESSFUL_LOGIN_AFTER_FAILS" in types:
        recs.add("Implement SSH key-based authentication and disable password login.")
        recs.add("Configure fail2ban or similar tool to auto-block brute-force IPs.")
        recs.add("Enforce multi-factor authentication (MFA) for all remote access.")

    if "PORT_SCAN" in types:
        recs.add("Enable port-knocking or move SSH to a non-standard port.")
        recs.add("Deploy an IDS/IPS (e.g., Snort/Suricata) to detect reconnaissance.")

    if "SQL_INJECTION" in types:
        recs.add("Use parameterized queries / prepared statements in all database calls.")
        recs.add("Deploy a Web Application Firewall (WAF) to filter malicious requests.")

    if "XSS_ATTEMPT" in types:
        recs.add("Implement Content Security Policy (CSP) headers on the web server.")
        recs.add("Sanitize and encode all user-supplied data before rendering.")

    if "PATH_TRAVERSAL" in types:
        recs.add("Validate and canonicalize all file path inputs on the server.")
        recs.add("Restrict web server user permissions to the web root only.")

    if "ADMIN_PROBE" in types:
        recs.add("Restrict /admin and management URLs to trusted IP ranges only.")
        recs.add("Enable 2FA for all administrative interfaces.")

    if "PRIVILEGE_ESCALATION" in types:
        recs.add("Audit sudoers file and remove unnecessary sudo privileges.")
        recs.add("Monitor and log all privileged command executions.")

    if ips:
        blocked = ", ".join(list(ips)[:5])
        recs.add(f"Block the following IP(s) at the firewall immediately: {blocked}{'...' if len(ips) > 5 else ''}.")

    if not recs:
        recs.add("Continue monitoring logs regularly and update security policies.")

    return sorted(recs)
