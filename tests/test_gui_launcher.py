import os
from pathlib import Path
import subprocess
import tempfile
import unittest


class GuiLauncherTests(unittest.TestCase):
    def test_launcher_checks_dependencies_outside_project_with_minimal_path(self):
        launcher = Path(__file__).resolve().parents[1] / "启动销售报告.command"
        with tempfile.TemporaryDirectory() as cwd:
            result = subprocess.run(
                ["/bin/bash", str(launcher), "--check"],
                cwd=cwd,
                env={**os.environ, "PATH": "/usr/bin:/bin"},
                text=True,
                capture_output=True,
                timeout=30,
            )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("3.13", result.stdout)
        self.assertIn("Startup check OK", result.stdout)
