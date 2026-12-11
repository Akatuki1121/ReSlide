import tempfile
import unittest
from pathlib import Path
from unittest import mock

import reslide


class FakeResponse:
    def __init__(self, chunks, content_length=None):
        self.chunks = iter(chunks)
        self.headers = {}
        if content_length is not None:
            self.headers["Content-Length"] = str(content_length)

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        return False

    def read(self, size=-1):
        item = next(self.chunks, b"")
        if isinstance(item, Exception):
            raise item
        return item


class UpdateDownloadTests(unittest.TestCase):
    def test_existing_asset_is_reused_without_request(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "ReSlide-1.3.1.msi"
            target.write_bytes(b"already downloaded")
            with mock.patch("reslide.urllib.request.urlopen") as urlopen:
                result = reslide.download_update_asset(
                    "https://example.test/ReSlide-1.3.1.msi",
                    dest_dir=directory,
                )
            self.assertEqual(result, target)
            self.assertEqual(target.read_bytes(), b"already downloaded")
            urlopen.assert_not_called()

    def test_download_uses_downloading_file_then_renames_atomically(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "ReSlide-1.3.1.msi"
            response = FakeResponse([b"part one", b"part two"], content_length=16)
            progress = []
            with mock.patch(
                "reslide.urllib.request.urlopen", return_value=response
            ), mock.patch("reslide.os.replace", wraps=reslide.os.replace) as replace:
                result = reslide.download_update_asset(
                    "https://example.test/ReSlide-1.3.1.msi",
                    dest_dir=directory,
                    progress=progress.append,
                )
            self.assertEqual(result, target)
            self.assertEqual(target.read_bytes(), b"part onepart two")
            replace.assert_called_once()
            source_path, destination_path = replace.call_args.args
            self.assertEqual(Path(source_path).name, target.name + ".downloading")
            self.assertEqual(Path(destination_path), target)
            self.assertEqual(progress[-1], 100)
            self.assertFalse(Path(str(target) + ".downloading").exists())

    def test_failed_download_removes_partial_file(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "ReSlide-1.3.1.msi"
            response = FakeResponse([b"partial", OSError("connection lost")])
            with mock.patch("reslide.urllib.request.urlopen", return_value=response):
                with self.assertRaisesRegex(OSError, "connection lost"):
                    reslide.download_update_asset(
                        "https://example.test/ReSlide-1.3.1.msi",
                        dest_dir=directory,
                    )
            self.assertFalse(target.exists())
            self.assertFalse(Path(str(target) + ".downloading").exists())


class MsiUpdateHelperTests(unittest.TestCase):
    def test_windows_helper_contains_install_and_restart_commands(self):
        msi_path = r"C:\Users\Tester\AppData\Local\Temp\ReSlideUpdate\ReSlide-1.3.1.msi"
        install_exe = r"C:\Users\Tester\AppData\Local\Programs\ReSlide\ReSlide.exe"
        command = reslide.build_msi_update_helper_command(
            msi_path, install_exe_path=install_exe, system="win32"
        )
        self.assertIsNotNone(command)
        joined = "\n".join(command)
        self.assertIn(msi_path, joined)
        self.assertIn("/qn", joined)
        self.assertIn("/norestart", joined)
        self.assertIn(install_exe, joined)
        self.assertIn("Start-Sleep -Seconds 2", joined)
        self.assertIn("Start-Process -FilePath 'msiexec.exe'", joined)
        self.assertIn("if (-not $installed)", joined)
        self.assertIn("$arguments = '/i ' + [char]34 + $msi + [char]34", joined)
        self.assertIn("Start-Process -FilePath $installExe -ArgumentList '--gui'", joined)

    def test_non_windows_does_not_build_helper(self):
        self.assertIsNone(
            reslide.build_msi_update_helper_command(
                "/tmp/ReSlide-1.3.1.msi", system="darwin"
            )
        )
        self.assertIsNone(
            reslide.build_msi_update_helper_command(
                "/tmp/ReSlide-1.3.1.msi", system="linux"
            )
        )
        with mock.patch.object(reslide.sys, "platform", "darwin"):
            with mock.patch.object(reslide.subprocess, "Popen") as popen:
                self.assertFalse(
                    reslide.start_msi_update_helper("/tmp/ReSlide-1.3.1.msi")
                )
                popen.assert_not_called()


if __name__ == "__main__":
    unittest.main()
