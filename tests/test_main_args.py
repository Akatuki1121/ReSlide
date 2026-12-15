import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import reslide
from pptx import Presentation


class MainArgsTests(unittest.TestCase):
    def test_no_args_returns_2(self):
        self.assertEqual(reslide.main([]), 2)

    def test_check_update_without_file(self):
        result = {"status": "up_to_date", "current": reslide.__version__}
        with mock.patch.object(reslide, "check_update", return_value=result):
            self.assertEqual(reslide.main(["--check-update"]), 0)

    def test_gui_without_file_opens_empty(self):
        with mock.patch.object(reslide, "run_gui", return_value=0) as run_gui:
            self.assertEqual(reslide.main(["--gui"]), 0)
        src, prs, slides, cfg, resolver = run_gui.call_args.args
        self.assertIsNone(src)
        self.assertIsNone(prs)
        self.assertIsNone(slides)
        self.assertIsNone(resolver)

    def test_gui_with_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.pptx"
            Presentation().save(str(path))
            with mock.patch.object(reslide, "run_gui", return_value=0) as run_gui:
                self.assertEqual(reslide.main(["--gui", str(path)]), 0)
        src = run_gui.call_args.args[0]
        self.assertEqual(src, path)


if __name__ == "__main__":
    unittest.main()
