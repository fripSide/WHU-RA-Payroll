"""Resolve the bundled Word forms' run formatting without imposing a PDF font.

Word font choices are script-specific. In particular, an eastAsiaTheme value
must be resolved through the document theme rather than through its ASCII face.
Glyph substitution belongs to the renderer; an explicit Arial choice stays Arial
here even when the installed Arial file does not contain the requested Han glyph.
"""
from lxml import etree
from docx.oxml.ns import qn


_THEME_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
_FALSE = {"0", "false", "off", "no"}


def _on(node):
    return node is not None and (node.get(qn("w:val")) or "1").lower() not in _FALSE


def _ancestor(node, tag):
    wanted = qn("w:" + tag)
    while node is not None:
        if node.tag == wanted:
            return node
        node = node.getparent()
    return None


class TemplateStyles:
    """Resolve document, table, paragraph, character and direct run properties."""

    def __init__(self, document):
        self.document = document
        styles = document.styles.element
        self._styles = {
            style.get(qn("w:styleId")): style
            for style in styles.findall(qn("w:style"))
        }
        self._defaults = styles.find(
            qn("w:docDefaults") + "/" + qn("w:rPrDefault") + "/" + qn("w:rPr")
        )
        self._default_styles = {}
        for style in self._styles.values():
            if (style.get(qn("w:default")) or "0").lower() not in _FALSE:
                self._default_styles[style.get(qn("w:type"))] = style.get(qn("w:styleId"))
        self._chains = {}
        self._theme = self._read_theme(document.part)

    @staticmethod
    def _read_theme(part):
        theme_part = getattr(part, "theme_part", None)
        if theme_part is None:
            for relationship in part.rels.values():
                if relationship.reltype == _THEME_REL and not relationship.is_external:
                    theme_part = relationship.target_part
                    break
        if theme_part is None:
            return None
        return etree.fromstring(
            theme_part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True)
        )

    def theme_font(self, script="eastAsia", major=False):
        """Return the theme's Han or Latin face, without a renderer fallback."""
        if script not in ("eastAsia", "ascii"):
            raise ValueError("Unsupported font script: %s" % script)
        if self._theme is None:
            return ""
        prefix = "{%s}" % _THEME_NS
        family = self._theme.find(
            prefix + "themeElements/" + prefix + "fontScheme/"
            + prefix + ("majorFont" if major else "minorFont")
        )
        if family is None:
            return ""
        face = family.find(prefix + ("ea" if script == "eastAsia" else "latin"))
        if face is not None and face.get("typeface"):
            return face.get("typeface")
        if script == "eastAsia":
            for face in family.findall(prefix + "font"):
                if face.get("script") == "Hans":
                    return face.get("typeface") or ""
        return ""

    def _style_chain(self, style_id):
        if not style_id:
            return ()
        if style_id in self._chains:
            return self._chains[style_id]
        chain = []
        visited = set()
        current = style_id
        while current and current not in visited:
            visited.add(current)
            style = self._styles.get(current)
            if style is None:
                break
            chain.append(style)
            base = style.find(qn("w:basedOn"))
            current = base.get(qn("w:val")) if base is not None else None
        resolved = tuple(reversed(chain))
        self._chains[style_id] = resolved
        return resolved

    def _apply(self, state, properties, script, toggle=False):
        if properties is None:
            return
        fonts = properties.find(qn("w:rFonts"))
        if fonts is not None:
            # A direct script font replaces inherited theme attributes too.
            # Within the same rFonts element, the theme attribute takes priority.
            theme = fonts.get(qn("w:" + script + "Theme"))
            family = fonts.get(qn("w:" + script))
            if theme:
                family = self.theme_font(script, major=theme.startswith("major")) or family
            if family:
                state["font"] = family
        size = properties.find(qn("w:sz"))
        if size is not None:
            try:
                points = float(size.get(qn("w:val"))) / 2
                if points > 0:
                    state["size"] = points
            except (TypeError, ValueError):
                pass
        for tag, name in (("b", "bold"), ("i", "italic")):
            node = properties.find(qn("w:" + tag))
            if node is not None:
                if toggle:
                    # In style definitions these are toggle properties; a false
                    # value leaves the inherited value alone. Direct rPr is absolute.
                    if _on(node):
                        state[name] = not state[name]
                else:
                    state[name] = _on(node)
        highlighted = properties.find(qn("w:highlight"))
        if highlighted is not None:
            state["highlight"] = (highlighted.get(qn("w:val")) or "yellow") != "none"

    def _apply_style(self, state, style_id, script):
        for style in self._style_chain(style_id):
            self._apply(state, style.find(qn("w:rPr")), script, toggle=True)

    def resolve(self, run_or_text_node, script="eastAsia"):
        """Return effective font, point size, bold, italic and highlight values.

        Accept a python-docx Run, a w:r element or one of its text descendants.
        A paragraph element is also useful when obtaining its inherited defaults.
        Paragraph-mark rPr is deliberately excluded: it formats the paragraph mark,
        while pStyle/rStyle and the run's own rPr control the rendered run text.
        """
        if script not in ("eastAsia", "ascii"):
            raise ValueError("Unsupported font script: %s" % script)
        node = getattr(run_or_text_node, "_element", run_or_text_node)
        run = _ancestor(node, "r")
        paragraph = _ancestor(node, "p")
        table = _ancestor(node, "tbl")
        state = {"font": "", "size": 10.5, "bold": False,
                 "italic": False, "highlight": False}
        self._apply(state, self._defaults, script)

        table_style = None
        if table is not None:
            selected = table.find(qn("w:tblPr") + "/" + qn("w:tblStyle"))
            table_style = selected.get(qn("w:val")) if selected is not None else None
            self._apply_style(
                state, table_style or self._default_styles.get("table"), script
            )

        paragraph_style = None
        if paragraph is not None:
            selected = paragraph.find(qn("w:pPr") + "/" + qn("w:pStyle"))
            paragraph_style = selected.get(qn("w:val")) if selected is not None else None
        self._apply_style(
            state, paragraph_style or self._default_styles.get("paragraph"), script
        )

        direct = run.find(qn("w:rPr")) if run is not None else None
        selected = direct.find(qn("w:rStyle")) if direct is not None else None
        character_style = selected.get(qn("w:val")) if selected is not None else None
        self._apply_style(
            state, character_style or self._default_styles.get("character"), script
        )
        self._apply(state, direct, script)
        return state
