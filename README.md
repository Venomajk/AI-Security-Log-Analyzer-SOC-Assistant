# 🛡️ AI-Powered Security Log Analyzer (SOC Assistant)

> **Final Year Project** — An AI-powered Security Operations Center (SOC) assistant built with Python and Flask. Analyzes security logs, detects threats using AI + rule-based detection, and presents findings through a modern web dashboard.

---

## ✨ Features

| Feature | Description |
|---|---|
| **Multi-Format Log Parser** | Supports SSH/Auth, Apache/Nginx, and Firewall (iptables) logs |
| **AI Threat Detection** | Detects Brute Force, SQLi, XSS, Path Traversal, Port Scans, and more |
| **AI Explanations** | Optional Google Gemini API integration for natural-language threat analysis |
| **Interactive Dashboard** | Dark-mode SOC dashboard with real-time charts and threat tables |
| **Incident Reports** | One-click downloadable incident reports with recommendations |

---

## 🚀 Quick Start (VS Code)

### Step 1: Open the project folder in VS Code
```
File → Open Folder → soc-assistant/
```

### Step 2: Open the integrated terminal
```
Terminal → New Terminal  (or press Ctrl+`)
```

### Step 3: Install dependencies (auto-installed on first run, or manually):
```bash
pip install -r requirements.txt
```

### Step 4: Run the project
```bash
python run.py
```

### Step 5: Open in browser
```
http://localhost:5000
```

---

## 🤖 Enable AI Threat Explanations (Optional)

1. Get a **free** API key from [Google AI Studio](https://aistudio.google.com/)
2. Copy `.env.example` to `.env`:
   ```bash
   copy .env.example .env
   ```
3. Edit `.env` and replace `your_gemini_api_key_here` with your key
4. Restart the server

> Without a key, the app works in **offline mode** with built-in rule-based explanations.

---

## 📁 Project Structure

```
soc-assistant/
├── backend/
│   ├── app.py                  # Flask REST API
│   ├── log_parser.py           # Multi-format log parser
│   ├── threat_detector.py      # AI + rule-based detection engine
│   ├── report_generator.py     # Incident report generator
│   ├── database.py             # SQLite database handler
│   └── sample_logs/            # Demo log files
│       ├── auth.log
│       ├── apache_access.log
│       └── firewall.log
├── frontend/
│   ├── index.html              # SOC dashboard
│   ├── style.css               # Premium dark theme
│   └── app.js                  # Dashboard logic & Chart.js
├── requirements.txt
├── run.py                      # ← Start here!
└── README.md
```

---

## 🎯 Detected Threat Types

| Threat | Severity | Log Source |
|---|---|---|
| Brute Force Attack | 🔴 Critical / 🟠 High | Auth/SSH |
| Successful Login After Fails | 🔴 Critical | Auth/SSH |
| Port Scanning | 🟠 High | Auth/SSH |
| SQL Injection | 🔴 Critical / 🟠 High | Apache/Web |
| XSS Attempt | 🟠 High | Apache/Web |
| Path Traversal | 🟠 High | Apache/Web |
| Admin Panel Probe | 🟡 Medium | Apache/Web |
| Unauthorized Access | 🟡 Medium | Apache/Web |
| Privilege Escalation | 🟡 Medium | Auth/SSH |
| Suspicious Firewall Activity | 🟠 High | Firewall |

---

## 🛠️ Tech Stack

- **Backend**: Python 3, Flask
- **Database**: SQLite (zero setup)
- **AI**: Google Gemini API (optional) + Rule-based engine
- **Frontend**: HTML5, Vanilla CSS, JavaScript, Chart.js

---

*Built as a Final Year Project — AI-Powered SOC Assistant*
