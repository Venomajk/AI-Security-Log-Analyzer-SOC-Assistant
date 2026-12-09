"""
run.py — Single entry point to launch the SOC Assistant
Run this file from the project root: python run.py
"""

import sys
import os
import subprocess

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
BACKEND_DIR = os.path.join(PROJECT_DIR, "backend")


def check_dependencies():
    """Check and install required packages."""
    try:
        import flask
        import flask_cors
        import dotenv
    except ImportError:
        print("[SETUP] Installing required packages...")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "-r",
             os.path.join(PROJECT_DIR, "requirements.txt")],
            stdout=subprocess.DEVNULL
        )
        print("[SETUP] Packages installed successfully!")


def main():
    check_dependencies()

    # Add backend to path so imports work
    sys.path.insert(0, BACKEND_DIR)

    # Initialize DB and start Flask
    from database import init_db
    init_db()

    from app import app
    print("\n" + "="*55)
    print("  [SOC Assistant] AI Security Log Analyzer")
    print("="*55)
    print("  Dashboard: http://localhost:5000")
    print("  Press Ctrl+C to stop the server")
    print("="*55 + "\n")

    app.run(debug=False, host="0.0.0.0", port=5000, use_reloader=False)


if __name__ == "__main__":
    main()
