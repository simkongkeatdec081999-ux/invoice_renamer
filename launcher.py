"""Entry point for the packaged .exe: starts the Streamlit app and opens the browser."""
import multiprocessing
import os
import sys

# imported only so PyInstaller bundles their dependencies (app.py / extractor.py are shipped as data files)
import extractor  # noqa: F401
import pandas  # noqa: F401


def resource_path(name: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


if __name__ == "__main__":
    multiprocessing.freeze_support()
    from streamlit.web import cli as stcli

    sys.argv = [
        "streamlit", "run", resource_path("app.py"),
        "--global.developmentMode=false",
        "--server.headless=false",
        "--server.port=8501",
        "--browser.gatherUsageStats=false",
    ]
    sys.exit(stcli.main())
