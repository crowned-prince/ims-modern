from __future__ import annotations

import importlib.util
import os
import sys
import types
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]


class DataBridgeStartupContract(unittest.TestCase):
    def test_streamlit_launch_uses_only_the_documented_entrypoint_command(self) -> None:
        launcher = (ROOT / "DataBridge" / "launch_sidecar.py").read_text(encoding="utf-8")
        self.assertIn('sys.argv = ["streamlit", "run", str(app_file)]', launcher)
        self.assertNotIn("server.portFallback", launcher)
        self.assertNotIn("server_options", launcher)

    def test_host_passes_streamlit_configuration_through_environment(self) -> None:
        host = (ROOT / "src" / "IMS.Modern" / "DataBridgeHost.cs").read_text(encoding="utf-8")
        required = (
            'STREAMLIT_SERVER_ADDRESS',
            'STREAMLIT_SERVER_PORT',
            'STREAMLIT_SERVER_HEADLESS',
            'STREAMLIT_SERVER_ENABLE_CORS',
            'STREAMLIT_SERVER_ENABLE_XSRF_PROTECTION',
            'STREAMLIT_SERVER_FILE_WATCHER_TYPE',
            'STREAMLIT_BROWSER_GATHER_USAGE_STATS',
        )
        for setting in required:
            with self.subTest(setting=setting):
                self.assertIn(setting, host)
        self.assertNotIn('ArgumentList.Add("--server.portFallback', host)
        self.assertNotIn('ArgumentList.Add("--server.', host)

    def test_host_captures_sidecar_output_and_reports_diagnostic_log(self) -> None:
        host = (ROOT / "src" / "IMS.Modern" / "DataBridgeHost.cs").read_text(encoding="utf-8")
        self.assertIn('RedirectStandardOutput = true', host)
        self.assertIn('RedirectStandardError = true', host)
        self.assertIn('BeginOutputReadLine()', host)
        self.assertIn('BeginErrorReadLine()', host)
        self.assertIn('DataBridge-startup-', host)
        self.assertIn('Diagnostic log:', host)
        self.assertIn('TakeLast(24)', host)

    def test_pyinstaller_build_keeps_redirectable_standard_streams(self) -> None:
        build = (ROOT / "DataBridge" / "build_sidecar.ps1").read_text(encoding="utf-8")
        self.assertIn("'--console'", build)
        self.assertNotIn("'--noconsole'", build)

    def test_launcher_invokes_streamlit_with_entrypoint_and_no_legacy_flags(self) -> None:
        launcher_path = ROOT / "DataBridge" / "launch_sidecar.py"
        spec = importlib.util.spec_from_file_location("ims_databridge_launcher_test", launcher_path)
        self.assertIsNotNone(spec)
        self.assertIsNotNone(spec.loader)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)

        captured: dict[str, object] = {}
        def fake_main() -> int:
            captured["argv"] = list(sys.argv)
            return 0

        streamlit_module = types.ModuleType("streamlit")
        streamlit_module.__path__ = []  # type: ignore[attr-defined]
        web_module = types.ModuleType("streamlit.web")
        web_module.__path__ = []  # type: ignore[attr-defined]
        cli_module = types.ModuleType("streamlit.web.cli")
        cli_module.main = fake_main  # type: ignore[attr-defined]

        previous_cwd = Path.cwd()
        previous_path = list(sys.path)
        try:
            with patch.dict(sys.modules, {
                "streamlit": streamlit_module,
                "streamlit.web": web_module,
                "streamlit.web.cli": cli_module,
            }), patch.object(sys, "argv", [str(launcher_path), "--server.port=12345"]):
                self.assertEqual(module.main(), 0)
            argv = captured["argv"]
            self.assertEqual(argv[0:2], ["streamlit", "run"])
            self.assertEqual(argv[2], str((ROOT / "DataBridge" / "app.py").resolve()))
            self.assertEqual(len(argv), 3)
        finally:
            os.chdir(previous_cwd)
            sys.path[:] = previous_path


if __name__ == "__main__":
    unittest.main(verbosity=2)
