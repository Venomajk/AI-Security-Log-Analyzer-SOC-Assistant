"""
database.py - SQLite database handler for SOC Assistant
Stores parsed log events and detected threats.
"""

import sqlite3
import os
from datetime import datetime

DB_PATH = os.path.join(os.path.dirname(__file__), "soc_assistant.db")


def get_connection():
    """Returns a new SQLite connection with row_factory for dict-like access."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Initialize the database schema."""
    conn = get_connection()
    cursor = conn.cursor()

    # Table for raw parsed log events
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS log_events (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp   TEXT,
            log_type    TEXT,
            source_ip   TEXT,
            username    TEXT,
            event_type  TEXT,
            raw_line    TEXT,
            created_at  TEXT DEFAULT (datetime('now'))
        )
    """)

    # Table for detected threats
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS threats (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            threat_type     TEXT,
            severity        TEXT,
            source_ip       TEXT,
            username        TEXT,
            description     TEXT,
            ai_explanation  TEXT,
            event_count     INTEGER DEFAULT 1,
            first_seen      TEXT,
            last_seen       TEXT,
            created_at      TEXT DEFAULT (datetime('now'))
        )
    """)

    # Add Geo-IP columns safely if they don't exist
    try:
        cursor.execute("ALTER TABLE threats ADD COLUMN latitude REAL")
        cursor.execute("ALTER TABLE threats ADD COLUMN longitude REAL")
        cursor.execute("ALTER TABLE threats ADD COLUMN country TEXT")
        cursor.execute("ALTER TABLE threats ADD COLUMN city TEXT")
    except sqlite3.OperationalError:
        # Columns likely already exist
        pass

    conn.commit()
    conn.close()
    print("[DB] Database initialized with GeoIP support.")


def insert_log_event(timestamp, log_type, source_ip, username, event_type, raw_line):
    conn = get_connection()
    c = conn.cursor()
    c.execute("""
        INSERT INTO log_events (timestamp, log_type, source_ip, username, event_type, raw_line)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (timestamp, log_type, source_ip, username, event_type, raw_line))
    conn.commit()
    conn.close()


def insert_threat(threat_type, severity, source_ip, username, description, ai_explanation, event_count=1, first_seen=None, last_seen=None, lat=None, lon=None, country=None, city=None):
    conn = get_connection()
    c = conn.cursor()
    c.execute("""
        INSERT INTO threats (
            threat_type, severity, source_ip, username, 
            description, ai_explanation, event_count, first_seen, last_seen,
            latitude, longitude, country, city
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (threat_type, severity, source_ip, username, description, ai_explanation, event_count, first_seen, last_seen, lat, lon, country, city))
    conn.commit()
    conn.close()


def get_all_threats():
    """Retrieve all threats ordered by severity."""
    conn = get_connection()
    severity_order = "CASE severity WHEN 'Critical' THEN 1 WHEN 'High' THEN 2 WHEN 'Medium' THEN 3 WHEN 'Low' THEN 4 ELSE 5 END"
    rows = conn.execute(f"SELECT * FROM threats ORDER BY {severity_order}, created_at DESC").fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_all_log_events(limit=500):
    """Retrieve recent log events."""
    conn = get_connection()
    rows = conn.execute("SELECT * FROM log_events ORDER BY created_at DESC LIMIT ?", (limit,)).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_threat_stats():
    """Return count breakdown by severity."""
    conn = get_connection()
    rows = conn.execute("SELECT severity, COUNT(*) as count FROM threats GROUP BY severity").fetchall()
    conn.close()
    return {r["severity"]: r["count"] for r in rows}


def get_top_ips(limit=10):
    """Return top attacking IPs."""
    conn = get_connection()
    rows = conn.execute(
        "SELECT source_ip, SUM(event_count) as total FROM threats WHERE source_ip != '' GROUP BY source_ip ORDER BY total DESC LIMIT ?",
        (limit,)
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def clear_all_data():
    """Clear all stored data (used before re-analyzing a new log file)."""
    conn = get_connection()
    conn.execute("DELETE FROM log_events")
    conn.execute("DELETE FROM threats")
    conn.commit()
    conn.close()
