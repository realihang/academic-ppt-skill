"""Verify command-line and package imports with invalid input."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class ScriptEntrypointTest(unittest.TestCase):
    def test_invalid_archive_reports_error_without_creating_output(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "invalid.pptx"
            target = Path(temp) / "result.pptx"
            source.write_bytes(b"invalid archive")
            commands = {
                "clone_slides": ["--slides", "1", "--reference", str(source)],
                "apply_presenter_effects": ["--source", str(source)],
                "finalize_presentation": ["--source", str(source)],
                "refresh_page_numbers": ["--source", str(source)],
            }
            for name, args in commands.items():
                for entry in ([f"scripts/{name}.py"], ["-m", f"scripts.{name}"]):
                    with self.subTest(entry=entry):
                        run = subprocess.run(
                            [
                                sys.executable,
                                *entry,
                                *args,
                                "--output",
                                str(target),
                            ],
                            capture_output=True,
                            cwd=ROOT,
                            timeout=20,
                        )
                        self.assertEqual(run.returncode, 1)
                        self.assertTrue(run.stderr)
                        self.assertNotIn(b"Traceback", run.stderr)
                        self.assertFalse(target.exists())


if __name__ == "__main__":
    unittest.main()
