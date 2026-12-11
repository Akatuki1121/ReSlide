import tempfile
import unittest
from pathlib import Path

import reslide


class GuiLoggingTests(unittest.TestCase):
    def test_log_path_is_platform_specific(self):
        home = Path("/home/test-user")
        self.assertEqual(
            reslide.gui_log_path("darwin", home),
            home / "Library" / "Logs" / "ReSlide" / "reslide.log",
        )
        self.assertEqual(
            reslide.gui_log_path("win32", home, Path("/local/appdata")),
            Path("/local/appdata") / "ReSlide" / "Logs" / "reslide.log",
        )
        self.assertEqual(
            reslide.gui_log_path("linux", home),
            home / ".local" / "state" / "ReSlide" / "reslide.log",
        )

    def test_exception_traceback_is_appended_without_gui(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "Logs" / "reslide.log"
            try:
                raise ValueError("合成ログ検証")
            except ValueError as error:
                result = reslide.append_gui_exception_log(
                    type(error), error, error.__traceback__, path
                )

            self.assertEqual(result, path)
            content = path.read_text(encoding="utf-8")
            self.assertIn("Traceback (most recent call last)", content)
            self.assertIn("ValueError: 合成ログ検証", content)

            try:
                raise RuntimeError("追記検証")
            except RuntimeError as error:
                reslide.append_gui_exception_log(
                    type(error), error, error.__traceback__, path
                )
            content = path.read_text(encoding="utf-8")
            self.assertIn("ValueError: 合成ログ検証", content)
            self.assertIn("RuntimeError: 追記検証", content)


if __name__ == "__main__":
    unittest.main()
