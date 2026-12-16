import json
import tempfile
import unittest
from pathlib import Path

import reslide


class GuiLocalizationTests(unittest.TestCase):
    def test_language_files_have_matching_keys(self):
        root = Path(__file__).resolve().parent
        ja = json.loads((root / "Strings.ja.json").read_text(encoding="utf-8"))
        en = json.loads((root / "Strings.en.json").read_text(encoding="utf-8"))
        self.assertEqual(set(ja), set(en))

    def test_language_setting_round_trips_without_losing_other_keys(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
            path.write_text(json.dumps({"theme": "dark", "recent_files": ["deck.pptx"]}), encoding="utf-8")
            self.assertTrue(reslide.save_gui_language("en", path))
            self.assertEqual(reslide.load_gui_language(path), "en")
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(saved["theme"], "dark")
            self.assertEqual(saved["recent_files"], ["deck.pptx"])
            self.assertEqual(saved["language"], "en")

    def test_auto_language_uses_system_locale(self):
        self.assertEqual(reslide.resolve_gui_language("auto", "ja_JP"), "ja")
        self.assertEqual(reslide.resolve_gui_language("auto", "en_US"), "en")
        self.assertEqual(reslide.resolve_gui_language("auto", "fr_FR"), "en")
        self.assertEqual(reslide.resolve_gui_language("ja", "en_US"), "ja")
        self.assertEqual(reslide.resolve_gui_language("en", "ja_JP"), "en")

    def test_english_finding_row_uses_english_type_and_detail(self):
        findings = {1: [{
            "type": "見出しの繰り返し",
            "head": "Risk",
            "detail": "日本語の詳細",
            "detail_en": "“Risk” appears in three elements.",
            "elem": object(),
        }]}
        strings = {"Finding_Type_Repeat": "Repeated heading"}
        row = reslide.build_structure_rows(findings, "en", strings)[0]
        self.assertEqual(row["type"], "Repeated heading")
        self.assertEqual(row["detail"], "“Risk” appears in three elements.")
        self.assertEqual(row["no"], 1)
        self.assertEqual(row["slide"], 1)


if __name__ == "__main__":
    unittest.main()
