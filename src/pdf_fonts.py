"""Embed fonts selected by the Word template rather than imposing a PDF font."""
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


def _font_paths(key, filename, variant):
    if filename:
        yield os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts", filename)
    mac = {
        "song": "Songti.ttc",
        "times": ("Times New Roman.ttf", "Times New Roman Bold.ttf",
                  "Times New Roman Italic.ttf", "Times New Roman Bold Italic.ttf")[variant],
        "arial": ("Arial.ttf", "Arial Bold.ttf", "Arial Italic.ttf", "Arial Bold Italic.ttf")[variant],
    }.get(key)
    if mac:
        yield os.path.join("/System/Library/Fonts/Supplemental", mac)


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
        synthetic_bold = bool(bold and requested is None)
        if italic and requested is None:
            raise ValueError("原模板字体“%s”的斜体不可用，请使用 Word 另存 PDF。" % family)
        filename = requested or filenames[0]
        name = "Template_%s_%s" % (key, variant)
        failures = []
        for path in _font_paths(key, filename, variant):
            if not os.path.isfile(path):
                continue
            try:
                pdfmetrics.registerFont(TTFont(name, path, subfontIndex=0))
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
