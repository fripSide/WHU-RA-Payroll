"""Paragraph drawing helpers for Word's synthesized bold font faces."""

from reportlab.lib.rl_accel import fp_str
from reportlab.platypus import Paragraph


_SYNTHETIC_BOLD_FONTS = set()


def register_synthetic_bold(font_name):
    """Mark an independently registered regular-font alias as synthesized bold."""
    _SYNTHETIC_BOLD_FONTS.add(font_name)


class _TemplateTextObject:
    """Keep font weight changes inside the text object's ordered PDF commands.

    Canvas commands are buffered separately from text commands. Sending a line
    width to the canvas here would apply the last fragment's width to the whole
    paragraph. The stroke width must accompany its fragment in the text stream.
    """

    def __init__(self, text_object):
        object.__setattr__(self, "_text_object", text_object)

    def __getattr__(self, name):
        return getattr(self._text_object, name)

    def __setattr__(self, name, value):
        setattr(self._text_object, name, value)

    def __delattr__(self, name):
        delattr(self._text_object, name)

    def _apply_font_weight(self, font_name, size):
        text = self._text_object
        synthetic = font_name in _SYNTHETIC_BOLD_FONTS
        text.setTextRenderMode(2 if synthetic else 0)
        if synthetic:
            color = getattr(text, "_fillColorObj", text._canvas._fillColorObj)
            text.setStrokeColor(color)
            text._code.append("%s w" % fp_str(max(0.1, size * 0.02)))

    def setFont(self, font_name, size, leading=None):
        self._text_object.setFont(font_name, size, leading)
        self._apply_font_weight(font_name, size)

    def _setFont(self, font_name, size):
        self._text_object._setFont(font_name, size)
        self._apply_font_weight(font_name, size)

    def setFillColor(self, color, alpha=None):
        self._text_object.setFillColor(color, alpha=alpha)
        self._text_object.setStrokeColor(color, alpha=alpha)

    def setFillGray(self, gray, alpha=None):
        self._text_object.setFillGray(gray, alpha=alpha)
        self._text_object.setStrokeGray(gray, alpha=alpha)

    def getCode(self):
        self._text_object.setTextRenderMode(0)
        return self._text_object.getCode()


class TemplateParagraph(Paragraph):
    """Render missing bold faces without changing the template's font family.

    Real bold font files remain ordinary ReportLab fonts. Only aliases marked
    with ``register_synthetic_bold`` use a light fill-and-stroke emboldening,
    matching the approach used when Word has no separate bold face available.
    Every font transition is handled, including transitions after line wraps.
    """

    def beginText(self, x, y):
        return _TemplateTextObject(super().beginText(x, y))
