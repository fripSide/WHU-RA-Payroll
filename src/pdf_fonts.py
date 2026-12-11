"""Embed fonts selected by the Word template rather than imposing a PDF font."""
import glob
import os
import threading

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from pdf_text import register_synthetic_bold


_LOCK = threading.Lock()
_CACHE = {}
_FAMILIES = {
    "song": (("宋体", "simsun", "宋体-简", "songti sc", "stsong"),
             ("simsun.ttc", None, None, None)),
    "times": (("times new roman", "timesnewromanpsmt"),
              ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf")),
    "arial": (("arial",), ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf")),
    "deng": (("等线", "dengxian"), ("Deng.ttf", "Dengb.ttf", None, None)),
    "hei": (("黑体", "simhei"), ("simhei.ttf", None, None, None)),
    "kai": (("楷体", "kaiti", "楷体_gb2312"), ("simkai.ttf", None, None, None)),
    "fang": (("仿宋", "fangsong", "仿宋_gb2312"), ("simfang.ttf", None, None, None)),
    "calibri": (("calibri",), ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf")),
    "yahei": (("微软雅黑", "microsoft yahei"), ("msyh.ttc", "msyhbd.ttc", None, None)),
}

_MAC_SANS_REGULAR = (
    ("PingFang.ttc", ("PingFangSC-Regular",), False),
    ("STHeiti Light.ttc", ("STHeitiSC-Light", 0), False),
    ("STHeiti Medium.ttc", ("STHeitiSC-Medium", 0), False),
    ("Arial Unicode.ttf", (0,), False),
)
_MAC_SANS_BOLD = (
    ("PingFang.ttc", ("PingFangSC-Semibold", "PingFangSC-Medium"), False),
    ("PingFang.ttc", ("PingFangSC-Regular",), True),
    ("STHeiti Medium.ttc", ("STHeitiSC-Medium", 0), False),
    ("STHeiti Light.ttc", ("STHeitiSC-Light", 0), True),
    ("Arial Unicode.ttf", (0,), True),
)
_MAC_TIMES_FILES = (
    "Times New Roman.ttf",
    "Times New Roman Bold.ttf",
    "Times New Roman Italic.ttf",
    "Times New Roman Bold Italic.ttf",
)
_MAC_ARIAL_FILES = (
    "Arial.ttf",
    "Arial Bold.ttf",
    "Arial Italic.ttf",
    "Arial Bold Italic.ttf",
)

_MAC_FALLBACKS = {
    ("song", 0): (
        ("Songti.ttc", ("STSongti-SC-Regular", 6, 0), False),
        ("STSong.ttf", (0,), False),
        ("Arial Unicode.ttf", (0,), False),
    ),
    ("song", 1): (
        ("Songti.ttc", ("STSongti-SC-Bold", 1), False),
        ("Songti.ttc", ("STSongti-SC-Regular", 6, 0), True),
        ("STSong.ttf", (0,), True),
        ("Arial Unicode.ttf", (0,), True),
    ),
    ("deng", 0): _MAC_SANS_REGULAR,
    ("deng", 1): _MAC_SANS_BOLD,
    ("yahei", 0): _MAC_SANS_REGULAR,
    ("yahei", 1): _MAC_SANS_BOLD,
    ("hei", 0): (
        ("STHeiti Medium.ttc", ("STHeitiSC-Medium", 0), False),
        ("PingFang.ttc", ("PingFangSC-Medium", "PingFangSC-Regular"), False),
        ("STHeiti Light.ttc", ("STHeitiSC-Light", 0), False),
        ("Arial Unicode.ttf", (0,), False),
    ),
    ("hei", 1): (
        ("STHeiti Medium.ttc", ("STHeitiSC-Medium", 0), True),
        ("PingFang.ttc", ("PingFangSC-Semibold",), False),
        ("PingFang.ttc", ("PingFangSC-Medium", "PingFangSC-Regular"), True),
        ("Arial Unicode.ttf", (0,), True),
    ),
    ("kai", 0): (
        ("Kaiti.ttc", ("STKaitiSC-Regular", 0), False),
        ("STKaiti.ttf", (0,), False),
        ("Songti.ttc", ("STSongti-SC-Regular", 6, 0), False),
    ),
    ("kai", 1): (
        ("Kaiti.ttc", ("STKaitiSC-Bold",), False),
        ("Kaiti.ttc", ("STKaitiSC-Regular", 0), True),
        ("STKaiti.ttf", (0,), True),
        ("Songti.ttc", ("STSongti-SC-Bold", 1), False),
    ),
    ("fang", 0): (
        ("STFangsong.ttf", (0,), False),
        ("FangSong.ttf", (0,), False),
        ("Songti.ttc", ("STSongti-SC-Regular", 6, 0), False),
    ),
    ("fang", 1): (
        ("STFangsong.ttf", (0,), True),
        ("FangSong.ttf", (0,), True),
        ("Songti.ttc", ("STSongti-SC-Bold", 1), False),
        ("Songti.ttc", ("STSongti-SC-Regular", 6, 0), True),
    ),
}


def _macos_font_dirs():
    return (
        os.path.expanduser("~/Library/Fonts"),
        "/Library/Fonts",
        "/Library/Fonts/Microsoft",
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts",
        "/System/Library/Fonts/Supplemental",
        "/System/Library/Fonts",
    )


def _macos_asset_paths(filename):
    assets_root = "/System/Library/AssetsV2"
    if not os.path.isdir(assets_root):
        return []
    pattern = os.path.join(assets_root, "com_apple_MobileAsset_Font*", "*", "AssetData", filename)
    return sorted(glob.glob(pattern))


def _iter_macos_file_paths(filename):
    for directory in _macos_font_dirs():
        yield os.path.join(directory, filename)
    for asset_path in _macos_asset_paths(filename):
        yield asset_path


def _macos_specs(key, variant):
    if key == "times":
        return ((_MAC_TIMES_FILES[variant], (0,), False),)
    if key in ("arial", "calibri"):
        return ((_MAC_ARIAL_FILES[variant], (0,), False),)
    return _MAC_FALLBACKS.get((key, variant), ())


def _font_candidates(key, filename, variant, default_synthetic):
    if filename:
        yield os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts", filename), 0, default_synthetic
        for path in _iter_macos_file_paths(filename):
            yield path, 0, default_synthetic
    for mac_file, subfonts, synthetic_bold in _macos_specs(key, variant):
        for path in _iter_macos_file_paths(mac_file):
            for subfont in subfonts:
                yield path, subfont, synthetic_bold


def _registered_font(family, bold=False, italic=False):
    key = next((key for key, (aliases, _) in _FAMILIES.items()
                if family.strip().casefold() in aliases), None)
    if key is None:
        raise ValueError("不支持嵌入原模板字体“%s”，请使用 Word 另存 PDF。" % family)
    cache_key = key, bool(bold), bool(italic)
    with _LOCK:
        if cache_key in _CACHE:
            return _CACHE[cache_key]
        variant = int(bool(bold)) + 2 * int(bool(italic))
        filenames = _FAMILIES[key][1]
        # SimSun has no separate bold face. Word synthesizes that weight too.
        requested = filenames[variant]
        default_synthetic = bool(bold and requested is None)
        if italic and requested is None:
            raise ValueError("原模板字体“%s”的斜体不可用，请使用 Word 另存 PDF。" % family)
        filename = requested or filenames[0]
        name = "Template_%s_%s" % (key, variant)
        failures = []
        for path, subfont, synthetic_bold in _font_candidates(key, filename, variant, default_synthetic):
            if not os.path.isfile(path):
                continue
            try:
                pdfmetrics.registerFont(TTFont(name, path, subfontIndex=subfont))
                pdfmetrics.registerFontFamily(name, normal=name, bold=name, italic=name, boldItalic=name)
                if synthetic_bold:
                    register_synthetic_bold(name)
                _CACHE[cache_key] = name
                return name
            except Exception as exc:
                failures.append(str(exc))
        detail = "（字体文件无法嵌入）" if failures else ""
        raise ValueError("找不到可嵌入的原模板字体“%s”%s，请安装该字体后重试。" % (family, detail))


def _covers(font_name, text):
    glyphs = pdfmetrics.getFont(font_name).face.charToGlyph
    return all(char.isspace() or glyphs.get(ord(char), 0) for char in text)


def font_for_text(properties, text, styles, script):
    family = properties.get("font") or styles.theme_font(script)
    if not family:
        raise ValueError("原模板没有指定字体，请在 Word 模板中设置默认字体后重试。")
    face = _registered_font(family, properties.get("bold", False), properties.get("italic", False))
    if _covers(face, text):
        return face
    # Arial's CJK glyphs are normally supplied by Word's Chinese font fallback.
    # Use the template's own Hans theme, not a hard-coded Song/Hei replacement.
    fallback = styles.theme_font("eastAsia") if script == "eastAsia" else ""
    if fallback and fallback.casefold() != family.casefold():
        face = _registered_font(fallback, properties.get("bold", False), properties.get("italic", False))
        if _covers(face, text):
            return face
    raise ValueError("原模板字体“%s”缺少所需字符，请使用 Word 检查字体后重试。" % family)
