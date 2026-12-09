from __future__ import annotations

import os
import sys
from pathlib import Path


def main() -> int:
    # In PyInstaller onedir mode, the executable and app.py are side by side.
    # In source mode, use the directory containing this script.
    app_root = (
        Path(sys.executable).resolve().parent
        if getattr(sys, "frozen", False)
        else Path(__file__).resolve().parent
    )
    app_file = app_root / "app.py"
    if not app_file.is_file():
        raise FileNotFoundError(
            f"DataBridge app.py was not packaged next to the launcher: {app_file}"
        )

    os.chdir(app_root)
    # Make app-local modules (databridge/, profiles/) importable in the frozen
    # one-folder build. PyInstaller's bundled dependencies remain in _internal.
    sys.path.insert(0, str(app_root))

    # IMS Modern supplies Streamlit configuration through STREAMLIT_* environment
    # variables. Keep the CLI invocation minimal: older/newer Streamlit Click
    # parsers have differed in how they handle options around the entrypoint.
    # All configuration is therefore resolved before this stable entrypoint.
    os.environ.setdefault("STREAMLIT_GLOBAL_DEVELOPMENT_MODE", "false")
    sys.argv = ["streamlit", "run", str(app_file)]

    from streamlit.web.cli import main as streamlit_main

    result = streamlit_main()
    return int(result or 0)


if __name__ == "__main__":
    raise SystemExit(main())
