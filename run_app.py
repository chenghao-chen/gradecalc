"""Launcher used for the packaged .exe: starts the app and opens it in the browser.

Also works unpackaged:  python run_app.py
"""
import os
import sys


def main():
    # Inside the .exe, PyInstaller unpacks files to sys._MEIPASS; otherwise use this folder.
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    sys.path.insert(0, base)
    app = os.path.join(base, "app.py")

    from streamlit.web import cli as stcli

    sys.argv = [
        "streamlit", "run", app,
        "--global.developmentMode=false",
        "--server.address=localhost",          # only this computer can reach it
        "--server.headless=false",             # open the browser automatically
        "--server.fileWatcherType=none",
        "--browser.gatherUsageStats=false",
        "--client.toolbarMode=minimal",
    ]
    if os.environ.get("GRADECALC_PORT"):
        sys.argv.append(f"--server.port={os.environ['GRADECALC_PORT']}")
    if os.environ.get("GRADECALC_NO_BROWSER"):
        sys.argv.append("--server.headless=true")
    print("Starting the Grade Calculator... your browser will open shortly.")
    print("Keep this window open while you use the app; close it to quit.")
    sys.exit(stcli.main())


if __name__ == "__main__":
    main()
