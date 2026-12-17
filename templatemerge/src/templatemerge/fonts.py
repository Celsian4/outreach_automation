"""Change the font of an email's HTML (the ``Font`` setting and column).

Only markup is changed: ``font-family`` (and Word's ``mso-ascii``/``mso-hansi``
font) declarations in ``<style>`` blocks and in tags' ``style`` attributes, the
``face`` of ``<font>`` tags, and one added base rule. Text is never touched,
``@font-face`` definitions are kept, and East Asian / right-to-left font
declarations (``mso-fareast``, ``mso-bidi``) are left as they are. Word's theme
font declarations (``mso-ascii-theme-font``, ``mso-hansi-theme-font``) are
removed, because Word would otherwise prefer the theme font.
"""

from __future__ import annotations

import re

SAME_AS_TEMPLATE = "same as template"
MAX_FONT_NAME = 64

_NAME = re.compile(r"[^\W_][\w .\-]*")


class FontError(ValueError):
    """A font value that isn't a plain font name."""


def parse_font(text: str) -> str | None:
    """``None`` for blank (use the standard), ``""`` for "same as template", else the font name."""
    name = " ".join(str(text).split())
    if not name:
        return None
    if name.casefold() == SAME_AS_TEMPLATE:
        return ""
    if len(name) > MAX_FONT_NAME or not _NAME.fullmatch(name):
        raise FontError(
            f'"{text.strip()[:80]}" isn\'t a font name; write one font such as Calibri or Times New Roman '
            f"(letters, digits, spaces, dots and hyphens, at most {MAX_FONT_NAME} characters), "
            f"or {SAME_AS_TEMPLATE}")
    return name


# A declaration value: quoted names (never spanning an attribute boundary), character
# entities such as &quot; (whose ";" doesn't end the value), or plain characters.
_VALUE = r"""(?:"[^"<>=]*"|'[^'<>=]*'|&\#?\w+;|[^;"'}<>])+"""
_FAMILY = re.compile(r"(?<![\w-])((?:mso-(?:ascii|hansi)-)?font-family\s*:\s*)(" + _VALUE + ")", re.IGNORECASE)
_SHORTHAND = re.compile(r"(?<![\w-])font\s*:\s*" + _VALUE, re.IGNORECASE)
_THEME = re.compile(r"(?<![\w-])mso-(?:ascii|hansi)-theme-font\s*:\s*[^;\"'}<>]*;?", re.IGNORECASE)
_FACE = re.compile(r"""(\sface\s*=\s*)("[^"]*"|'[^']*'|[^\s>]+)""", re.IGNORECASE)
_FONT_FACE_RULE = re.compile(r"@font-face\s*\{[^}]*\}", re.IGNORECASE)
_STYLE_OR_TAG = re.compile(r"(<style\b[^>]*>)(.*?)(</style\s*>)|<[A-Za-z][^>]*>", re.IGNORECASE | re.DOTALL)
_HEAD_END = re.compile(r"</head\s*>", re.IGNORECASE)
_BODY_START = re.compile(r"<body\b", re.IGNORECASE)

BASE_SELECTORS = "body, p, div, span, td, th, li, a, font, h1, h2, h3, h4, h5, h6"


def _declarations(text: str, quoted: str) -> str:
    def family(m: re.Match[str]) -> str:
        important = " !important" if re.search(r"!\s*important\s*$", m.group(2), re.IGNORECASE) else ""
        return m.group(1) + quoted + important

    text = _THEME.sub("", text)
    text = _FAMILY.sub(family, text)
    return _SHORTHAND.sub(lambda m: m.group(0) + ";font-family:" + quoted, text)


def _style_block(css: str, quoted: str) -> str:
    out, last = [], 0
    for m in _FONT_FACE_RULE.finditer(css):
        out.append(_declarations(css[last:m.start()], quoted))
        out.append(m.group(0))
        last = m.end()
    out.append(_declarations(css[last:], quoted))
    return "".join(out)


def apply_font(html: str, font: str) -> str:
    """``html`` with every font set to ``font`` (a name from ``parse_font``); ``""`` changes nothing."""
    if not font:
        return html
    in_css = f'"{font}"'
    in_attribute = f"&quot;{font}&quot;"

    def one(m: re.Match[str]) -> str:
        if m.group(1) is not None:
            return m.group(1) + _style_block(m.group(2), in_css) + m.group(3)
        tag = _declarations(m.group(0), in_attribute)
        if tag[:5].casefold() == "<font" and not tag[5:6].isalnum():
            tag = _FACE.sub(lambda f: f'{f.group(1)}"{font}"', tag)
        return tag

    html = _STYLE_OR_TAG.sub(one, html)
    rule = f"<style>{BASE_SELECTORS} {{font-family:{in_css};}}</style>"
    head_end = _HEAD_END.search(html)
    if head_end:
        return html[:head_end.start()] + rule + html[head_end.start():]
    body = _BODY_START.search(html)
    if body:
        return html[:body.start()] + rule + html[body.start():]
    return rule + html
