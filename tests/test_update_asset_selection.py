import unittest

import reslide


class UpdateAssetSelectionTests(unittest.TestCase):
    def test_msi_is_preferred_when_release_has_both_assets(self):
        response = {
            "tag_name": "v1.3.0",
            "assets": [
                {"name": "ReSlide-v1.3.0.zip", "browser_download_url": "https://example.test/ReSlide-v1.3.0.zip"},
                {"name": "ReSlide-1.3.0-win-x64-ja.msi", "browser_download_url": "https://example.test/ReSlide-1.3.0-win-x64-ja.msi"},
            ],
        }
        result = reslide.interpret_update_response(response, "1.2.1")
        self.assertEqual(result["download_kind"], "msi")
        self.assertEqual(result["download_url"], "https://example.test/ReSlide-1.3.0-win-x64-ja.msi")
        self.assertEqual(reslide.update_banner_info(result)["download_kind"], "msi")

    def test_zip_is_used_when_release_has_no_msi(self):
        response = {
            "tag_name": "v1.3.0",
            "assets": [
                {"name": "ReSlide-v1.3.0.zip", "browser_download_url": "https://example.test/ReSlide-v1.3.0.zip"}
            ],
        }
        result = reslide.interpret_update_response(response, "1.2.1")
        self.assertEqual(result["download_kind"], "zip")
        self.assertEqual(result["download_url"], "https://example.test/ReSlide-v1.3.0.zip")

    def test_unsupported_assets_leave_release_page_fallback(self):
        result = reslide.interpret_update_response(
            {"tag_name": "v1.3.0", "assets": [{"name": "source.tar.gz"}]}, "1.2.1"
        )
        self.assertIsNone(result["download_url"])
        self.assertEqual(reslide.update_banner_info(result)["download_label"], "Releasesを開く")


if __name__ == "__main__":
    unittest.main()


class UpdateAssetLanguageTests(unittest.TestCase):
    ASSETS = [
        {"name": "ReSlide-1.6.0.zip", "browser_download_url": "https://example.test/ReSlide-1.6.0.zip"},
        {"name": "ReSlide-1.6.0-win-x64-ja.msi", "browser_download_url": "https://example.test/ReSlide-1.6.0-win-x64-ja.msi"},
        {"name": "ReSlide-1.6.0-win-x64-en.msi", "browser_download_url": "https://example.test/ReSlide-1.6.0-win-x64-en.msi"},
    ]

    def test_msi_matching_display_language_is_picked(self):
        ja = reslide.pick_release_asset(self.ASSETS, "ja")
        en = reslide.pick_release_asset(self.ASSETS, "en")
        self.assertTrue(ja["url"].endswith("-ja.msi"))
        self.assertTrue(en["url"].endswith("-en.msi"))

    def test_other_language_msi_is_fallback(self):
        only_ja = [a for a in self.ASSETS if not a["name"].endswith("-en.msi")]
        picked = reslide.pick_release_asset(only_ja, "en")
        self.assertEqual(picked["kind"], "msi")
        self.assertTrue(picked["url"].endswith("-ja.msi"))
