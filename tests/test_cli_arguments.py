import io
import unittest
from contextlib import redirect_stderr

import reslide


class CliArgumentTests(unittest.TestCase):
    def test_gui_without_pptx_is_accepted(self):
        args = reslide.build_argument_parser().parse_args(["--gui"])
        self.assertTrue(args.gui)
        self.assertIsNone(args.pptx)

    def test_check_update_without_pptx_is_accepted(self):
        args = reslide.build_argument_parser().parse_args(["--check-update"])
        self.assertTrue(args.check_update)
        self.assertIsNone(args.pptx)

    def test_normal_execution_without_pptx_returns_usage_error(self):
        stderr = io.StringIO()
        with redirect_stderr(stderr):
            with self.assertRaises(SystemExit) as raised:
                reslide.main([])

        self.assertEqual(raised.exception.code, 2)
        self.assertIn("usage:", stderr.getvalue())


if __name__ == "__main__":
    unittest.main()
