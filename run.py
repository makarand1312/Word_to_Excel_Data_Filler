"""
Main entry point for Intelligent Excel-Word Data Extraction & Auto-Fill Platform.
Usage:
    python run.py [--port 8080]
"""

import os
import sys
import argparse

# Ensure safe UTF-8 console output
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Ensure project root is in python path
ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from app.server import make_app
import tornado.ioloop
import logging

if __name__ == "__main__":
    default_port = int(os.environ.get("PORT", 8080))
    default_host = os.environ.get("HOST", "0.0.0.0" if "PORT" in os.environ else "127.0.0.1")

    parser = argparse.ArgumentParser(description="Run Intelligent Excel-Word AutoFill Platform")
    parser.add_argument("--port", type=int, default=default_port, help="Port to listen on (default: $PORT or 8080)")
    parser.add_argument("--host", type=str, default=default_host, help="Host interface (default: $HOST or 127.0.0.1; 0.0.0.0 when $PORT is set)")
    args = parser.parse_args()

    port = args.port
    host = args.host
    app = make_app()
    app.listen(port, address=host)

    print("\n" + "="*70)
    print("[SERVER] Intelligent Excel-Word Data Extraction & Auto-Fill Platform")
    print(f"[ONLINE] Server running at: http://{host}:{port}/")
    print("[INFO] Open your web browser to upload documents or test sample dataset.")
    print("="*70 + "\n")

    try:
        tornado.ioloop.IOLoop.current().start()
    except KeyboardInterrupt:
        print("\nStopping AutoFill Platform...")
