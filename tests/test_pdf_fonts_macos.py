"""macOS font resolution tests without requiring a macOS host."""
import sys
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
VENDOR = ROOT / "vendor" / "pylib2"
if VENDOR.is_dir():
    sys.path.insert(0, str(VENDOR))
sys.path.insert(0, str(ROOT / "src"))

import pdf_fonts  # noqa: E402
import pdf_text  # noqa: E402


class MacOSFontResolutionTests(unittest.TestCase):
    def setUp(self):
        self._saved_cache = dict(pdf_fonts._CACHE)
        self._saved_synth = set(pdf_text._SYNTHETIC_BOLD_FONTS)
        pdf_fonts._CACHE.clear()
        pdf_text._SYNTHETIC_BOLD_FONTS.clear()

    def tearDown(self):
        pdf_fonts._CACHE.clear()
        pdf_fonts._CACHE.update(self._saved_cache)
        pdf_text._SYNTHETIC_BOLD_FONTS.clear()
        pdf_text._SYNTHETIC_BOLD_FONTS.update(self._saved_synth)

    def _run_with_files(self, existing_paths, family, bold=False, italic=False,
                        failing_subfonts=None, asset_paths=None):
        existing = {p.replace("\\", "/") for p in existing_paths}
        failing = {(p.replace("\\", "/"), sf) for p, sf in (failing_subfonts or ())}
        calls = []

        def fake_isfile(path):
            return path.replace("\\", "/") in existing

        def fake_ttfont(name, path, subfontIndex=0):
            norm = path.replace("\\", "/")
            if (norm, subfontIndex) in failing:
                raise ValueError("missing subfont %r in %s" % (subfontIndex, norm))
            calls.append((name, norm, subfontIndex))
            return mock.MagicMock(fontName=name)

        def fake_assets(filename):
            if asset_paths is None:
                return []
            return list(asset_paths.get(filename, ()))

        with mock.patch.object(pdf_fonts.os.path, "isfile", side_effect=fake_isfile), \
             mock.patch.object(pdf_fonts, "_macos_asset_paths", side_effect=fake_assets), \
             mock.patch.object(pdf_fonts, "TTFont", side_effect=fake_ttfont), \
             mock.patch.object(pdf_fonts.pdfmetrics, "registerFont"), \
             mock.patch.object(pdf_fonts.pdfmetrics, "registerFontFamily"):
            font_name = pdf_fonts._registered_font(family, bold=bold, italic=italic)
        return font_name, calls

    def test_all_families_have_macos_candidates(self):
        sample_family = {
            "song": "宋体",
            "times": "Times New Roman",
            "arial": "Arial",
            "deng": "等线",
            "hei": "黑体",
            "kai": "楷体",
            "fang": "仿宋",
            "calibri": "Calibri",
            "yahei": "微软雅黑",
        }
        for key, filenames in ((k, v[1]) for k, v in pdf_fonts._FAMILIES.items()):
            self.assertIn(key, sample_family)
            for bold in (False, True):
                for italic in (False, True):
                    variant = int(bold) + 2 * int(italic)
                    requested = filenames[variant]
                    if italic and requested is None:
                        continue
                    filename = requested or filenames[0]
                    default_synth = bool(bold and requested is None)
                    candidates = list(pdf_fonts._font_candidates(key, filename, variant, default_synth))
                    mac_candidates = [
                        c for c in candidates
                        if "/Library/" in c[0].replace("\\", "/") or "DFonts" in c[0]
                    ]
                    self.assertTrue(
                        mac_candidates,
                        "No macOS candidates for key=%s bold=%s italic=%s" % (key, bold, italic),
                    )

    def test_songti_uses_regular_and_bold_subfonts_not_black_index_zero(self):
        songti = "/System/Library/Fonts/Supplemental/Songti.ttc"
        reg_name, reg_calls = self._run_with_files([songti], "宋体", bold=False)
        self.assertEqual(reg_calls, [(reg_name, songti, "STSongti-SC-Regular")])
        self.assertNotIn(reg_name, pdf_text._SYNTHETIC_BOLD_FONTS)

        bold_name, bold_calls = self._run_with_files([songti], "宋体", bold=True)
        self.assertEqual(bold_calls, [(bold_name, songti, "STSongti-SC-Bold")])
        self.assertNotIn(bold_name, pdf_text._SYNTHETIC_BOLD_FONTS)
        self.assertNotEqual(reg_name, bold_name)

    def test_songti_bold_falls_back_to_synthetic_bold_if_bold_subfont_missing(self):
        songti = "/System/Library/Fonts/Supplemental/Songti.ttc"
        bold_name, bold_calls = self._run_with_files(
            [songti],
            "宋体",
            bold=True,
            failing_subfonts={(songti, "STSongti-SC-Bold"), (songti, 1)},
        )
        self.assertEqual(bold_calls, [(bold_name, songti, "STSongti-SC-Regular")])
        self.assertIn(bold_name, pdf_text._SYNTHETIC_BOLD_FONTS)

    def test_dengxian_research_title_works_on_macos_without_office(self):
        pingfang = "/System/Library/Fonts/PingFang.ttc"
        bold_name, bold_calls = self._run_with_files([pingfang], "等线", bold=True)
        reg_name, reg_calls = self._run_with_files([pingfang], "等线", bold=False)
        self.assertEqual(bold_calls, [(bold_name, pingfang, "PingFangSC-Semibold")])
        self.assertEqual(reg_calls, [(reg_name, pingfang, "PingFangSC-Regular")])
        self.assertNotEqual(bold_name, reg_name)

        pdf_fonts._CACHE.clear()
        asset_pingfang = "/System/Library/AssetsV2/com_apple_MobileAsset_Font7/abc/AssetData/PingFang.ttc"
        asset_name, asset_calls = self._run_with_files(
            [asset_pingfang],
            "等线",
            bold=True,
            asset_paths={"PingFang.ttc": [asset_pingfang]},
        )
        self.assertEqual(asset_calls, [(asset_name, asset_pingfang, "PingFangSC-Semibold")])

        pdf_fonts._CACHE.clear()
        stheiti_med = "/System/Library/Fonts/STHeiti Medium.ttc"
        heiti_name, heiti_calls = self._run_with_files([stheiti_med], "等线", bold=True)
        self.assertEqual(heiti_calls, [(heiti_name, stheiti_med, "STHeitiSC-Medium")])

    def test_exact_font_in_macos_office_or_user_dir_preferred_over_fallback(self):
        office_dengb = "/Applications/Microsoft Word.app/Contents/Resources/DFonts/Dengb.ttf"
        pingfang = "/System/Library/Fonts/PingFang.ttc"
        name, calls = self._run_with_files([office_dengb, pingfang], "等线", bold=True)
        self.assertEqual(calls, [(name, office_dengb, 0)])
        self.assertNotIn(name, pdf_text._SYNTHETIC_BOLD_FONTS)

    def test_calibri_italic_fallback_on_macos(self):
        arial_italic = "/System/Library/Fonts/Supplemental/Arial Italic.ttf"
        name, calls = self._run_with_files([arial_italic], "Calibri", italic=True)
        self.assertEqual(calls, [(name, arial_italic, 0)])


if __name__ == "__main__":
    unittest.main()
