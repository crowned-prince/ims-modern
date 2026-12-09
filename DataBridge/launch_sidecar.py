from __future__ import annotations

import os
import sys
from pathlib import Path


def main() -> int:
    # In PyInstaller onedir mode, the executable and app.py are side by side.
    # In source mode, use the directory containing this script.
    app_root = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    app_file = app_root / "app.py"
    if not app_file.is_file():
        raise FileNotFoundError(f"DataBridge app.py was not packaged next to the launcher: {app_file}")

    os.chdir(app_root)
    sys.path.insert(0, str(app_root))

    # Streamlit's Click entry point reads sys.argv. Place server options before
    # the target script so options passed by IMS Modern are parsed consistently.
    supplied = list(sys.argv[1:])
    server_options = [arg for arg in supplied if arg.startswith(("--server.", "--browser."))]
    app_arguments = [arg for arg in supplied if arg not in server_options]
    sys.argv = ["streamlit", "run", *server_options, str(app_file), *app_arguments]

    from streamlit.web.cli import main as streamlit_main

    result = streamlit_main()
    return int(result or 0)


if __name__ == "__main__":
    raise SystemExit(main())
