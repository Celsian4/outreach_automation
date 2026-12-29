"""Write vba/tests/cases.txt: inputs and the Python engine's answers, for the VBA self-test.

Run from the templatemerge folder:  python scripts/export_vba_cases.py

Python is the reference implementation. Each case names a function (``fn``), its
arguments and either the expected result or the expected error message. Paths are
POSIX-style here; the VBA path helpers accept both separators.
"""

from __future__ import annotations

import sys
from pathlib import Path
from datetime import datetime
from typing import Any, Callable
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "scripts"))

import vba_cases  # noqa: E402
from templatemerge import celltext, fonts, merge, overrides, rowplan  # noqa: E402
from templatemerge.model import Batch, Problem, Row, Settings, TemplateInfo  # noqa: E402
from templatemerge.model import normalise_name, resolve_path  # noqa: E402

OUT = ROOT / "vba" / "tests" / "cases.txt"

#: Text that must survive every function unchanged where it isn't markup (Review Focus 1).
UNICODE = ["Jos\u00e9", "Zo\u00eb", "\u201cquotes\u201d", "a\u00a0b", "\U0001F600 smile"]


def flag(value: bool) -> str:
    return "1" if value else "0"


class Cases:
    def __init__(self) -> None:
        self.items: list[dict] = []
        self.counts: dict[str, int] = {}

    def add(self, fn: str, args: dict[str, Any], call: Callable[[], Any],
            errors: tuple[type[BaseException], ...] = ()) -> None:
        n = self.counts.get(fn, 0) + 1
        self.counts[fn] = n
        case: dict[str, Any] = {"name": f"{fn}#{n}", "fn": fn, "args": args}
        try:
            case["expect"] = call()
        except errors as exc:
            case["error"] = str(exc)
        self.items.append(case)


def model_cases(c: Cases) -> None:
    for name in [" First Name ", "FIRST\tname", "To", "a\u00a0b", "\u3000x\u2003y\u205fz", "", *UNICODE]:
        c.add("normalise_name", {"name": name}, lambda name=name: normalise_name(name))
    for folder, text in [
        ("/wb", "t.oft"), ("/wb", "Templates\\a.oft"), ("/wb", "Templates/a.oft"),
        ("/wb", "/abs/a.oft"), ("/wb", "C:\\x\\a.oft"), ("/wb", "\\\\server\\share\\a.pdf"),
        ("/wb/sub", "./b.pdf"), ("/wb", "a\\..\\b.pdf"), ("/wb", "Jos\u00e9 \U0001F600.pdf"),
    ]:
        c.add("resolve_path", {"folder": folder, "text": text},
              lambda folder=folder, text=text: str(resolve_path(Path(folder), text)))


def override_cases(c: Cases) -> None:
    for text in [" a@x.com; ;b@x.com ;", "", "  ", "one", "a;b;;c", "Jos\u00e9@x.com;\u00a0b@x.com\u00a0"]:
        c.add("split_list", {"text": text}, lambda text=text: overrides.split_list(text))
    std = ["a@x.com", "b@x.com"]
    for cell in ["", "  ", "c@x.com", "c@x.com; d@x.com", "+c@x.com", "+ c@x.com;d@x.com", "+",
                 "(none)", " (NONE) ", "(none);x", "\u00a0c@x.com\u00a0"]:
        for allow_add in (True, False):
            for allow_none in (True, False):
                c.add("apply_list",
                      {"standard": std, "cell": cell, "allow_add": flag(allow_add),
                       "allow_none": flag(allow_none)},
                      lambda cell=cell, a=allow_add, n=allow_none: overrides.apply_list(
                          std, cell, allow_add=a, allow_none=n),
                      errors=(overrides.OverrideError,))
    for cell in ["", "  ", "(none)", "(None) ", "text", "\u00a0", "+more"]:
        c.add("section_action", {"cell": cell}, lambda cell=cell: overrides.section_action(cell))


CELL_TEXTS = [
    'AT&T <Legal> "x" it\'s', "**Hi** *there* [site](https://a.com/?q=1&r=2)",
    "[mail me](mailto:j@x.com)", "[x](javascript:alert(1))", "5 * 3 = 15", "a\nb", "a\r\nb", "a\rb",
    "Hi {FirstName}", "**a*b**", "*a **b** c*", "***a**", "** a**", "**a **", "*a*b*", "**x\ny**",
    "*a*", "**", "****", "* x *", "x*y*z", "[a](HTTPS://X.COM/A_B)", "[a [b]](https://x.com)",
    "[a](https://x.com/(y))", "[**b**](https://x.com)", "**[a](https://x.com)**", "  padded \t",
    "tab\tin", "\u00a0nbsp\u00a0", "\U0001F600 *emoji* **\U0001F600**", *UNICODE,
]
PARAGRAPH_TEXTS = [
    "one\ntwo\n\n three ", "one\n   \ntwo", "  \n ", "a\n\n\nb", "a\r\n\r\nb", "a\n\t \n**b**\n\nc",
    "", "single", "a\n\u00a0\nb", "x\n \n\n \ny",
]


def celltext_cases(c: Cases) -> None:
    for text in CELL_TEXTS:
        c.add("cell_to_inline_html", {"text": text}, lambda text=text: celltext.cell_to_inline_html(text))
    for text in PARAGRAPH_TEXTS:
        c.add("cell_to_paragraphs", {"text": text}, lambda text=text: celltext.cell_to_paragraphs(text))


SAMPLE_HTML = (ROOT / "tests" / "fixtures" / "outlook_sample.html").read_text(encoding="utf-8")

FIELD_VALUES = {"firstname": "Jane", "company": "AT&T", "id": "A B&C/\u00e9\U0001F600~._-",
                "co": "{Company} [Intro] <b>x</b>\r\nline2\nline3\rcr", "to": "j@x.com",
                "jose": "Jos\u00e9 \u201cZo\u00eb\u201d \U0001F600",
                "site": "https://example.org/a b?x=1&y=\"2\"#\u00e9", "mail": "jo.b+c@x.org, k@y.org"}

FIELD_HTML = [
    "<p>{Company}</p>", "<p>Hi {<span class=SpellE>FirstName</span>},</p>",
    "<p>{First<span\nstyle='color:red'>Name</span>}</p>", "<p>{FirstName} at {Company}</p>",
    "<p>{{x}}</p>", "<p>{{{FirstName}}}</p>",
    "<style>p {margin:0} {Hidden}</style><!-- {AlsoHidden} --><p>{FirstName}</p>",
    "<STYLE type=x>{a}</style ><p>{Co}</p><script>{b}</SCRIPT>", "<p><![if !supportLists]>1.<![endif]>{FirstName}</p>",
    "<p>{<span>FirstName</span>} {firstname} {Co}</p>", "<p>{First Name} {<span>First</span>&nbsp;Name}</p>",
    "<p>{ First Name }</p>", "<p>{First&nbsp;&nbsp;Name}{&nbsp;Co&nbsp;}</p>",
    "<p>{First-Name} {{literal}} {FirstName} [\\Intro] [/ Intro] [/Intro] [Intro] {a}</p>",
    "<style>p {margin:0}</style><p>ok</p>",
    '<p><a href="https://x.com/?id={ID}&amp;n=%7bFirstName%7d" title="For {FirstName}">link</a></p>',
    "<style>a[href^='{x}'] {color:red}</style><p>x</p>",
    "<img src={ID} alt='{Jose}' data-x=\"%7BCo%7D\"><a HREF = '{Missing}'>m</a>",
    "<a href=\"{ID}\" broken=\"{Co}>x</a>", "<!-- unclosed {Co} <p>{FirstName}</p>", "<p>a < b {Co} </p>",
    "<p>{Jose} \U0001F600 {FirstName}</p>", "<p>{x</p><p>y}</p>", "{" + "a" * 45 + "}",
    "<p>{Co}} {{Co} {Co\n}</p>", "<p>[ /Intro] [/Intro x] [/" + "b" * 41 + "] [\\]</p>",
    '<p><a href="{Site}">s</a> <a href=\'%7bSite%7d\'>t</a> <a href={Site}>u</a> <img SRC="{Site}" alt="{Site}"></p>',
    '<a href="mailto:{To}?subject={ID}">m</a> <a href="MAILTO:{Mail}">n</a> <a href=mailto:{Mail}>o</a>',
    '<a href=" {Site}">sp</a> <a href="{Site}{ID}">two</a> <a href="mailto: {Mail}">gap</a> <a title="{Site}">no</a>',
    "<!-->{Co}<p>x</p>", "<td 5x={Co} -y={ID} a.b={Co}>v</td>", "<p>{Missing} {Company}</p>", SAMPLE_HTML,
]
FIELD_TEXTS = [
    "Proposal for {Company}", "{FIRSTNAME}", "{{x}} {FirstName}", "{{x}}", "{Missing}",
    "Hi {First.Name}", "Hi {First Name} \u00a0{\u00a0Co\u00a0}", "{Jose} and {Co}", "", "{ }", "{}",
]


def visible_text_units(html: str) -> list:
    """merge.visible_text with offsets in UTF-16 units, as VBA counts them."""
    text, index = merge.visible_text(html)
    starts, unit = [], 0
    for ch in html:
        starts.append(unit)
        unit += 2 if ord(ch) > 0xFFFF else 1
    offsets: list[str] = []
    for ch, i in zip(text, index):
        offsets.append(str(starts[i]))
        if ord(ch) > 0xFFFF:
            offsets.append(str(starts[i] + 1))
    return [text, offsets]


def merge_field_cases(c: Cases) -> None:
    for html in FIELD_HTML:
        c.add("visible_text", {"html": html}, lambda html=html: visible_text_units(html))
        c.add("find_fields", {"text": html, "is_html": "1"},
              lambda html=html: sorted(merge.find_fields(html, is_html=True)))
        c.add("fill_fields", {"text": html, "values": FIELD_VALUES, "is_html": "1"},
              lambda html=html: merge.fill_fields(html, FIELD_VALUES, is_html=True))
        c.add("field_spellings", {"text": html, "is_html": "1"},
              lambda html=html: merge.field_spellings(html, is_html=True))
        c.add("suspicious_markers", {"text": html, "is_html": "1"},
              lambda html=html: merge.suspicious_markers(html, is_html=True))
        c.add("link_address_fields", {"html": html}, lambda html=html: merge.link_address_fields(html))
    for text in FIELD_TEXTS:
        c.add("find_fields", {"text": text, "is_html": "0"},
              lambda text=text: sorted(merge.find_fields(text, is_html=False)))
        c.add("fill_fields", {"text": text, "values": FIELD_VALUES, "is_html": "0"},
              lambda text=text: merge.fill_fields(text, FIELD_VALUES, is_html=False))
        c.add("field_spellings", {"text": text, "is_html": "0"},
              lambda text=text: merge.field_spellings(text, is_html=False))
        c.add("suspicious_markers", {"text": text, "is_html": "0"},
              lambda text=text: merge.suspicious_markers(text, is_html=False))


P_SECTION = (
    "<p class=MsoNormal>Hi,</p>"
    "<p class=MsoNormal>[Intro]<o:p></o:p></p>"
    '<p class=MsoNormal style="margin:0">Standard intro.</p>'
    "<p class=MsoNormal>[/Intro]</p>"
    "<p class=MsoNormal>Bye</p>"
)
SECTION_HTML = [
    P_SECTION, "<p class=A>[X]</p><p class=B>[/X]</p>",
    "<div class=WordSection1><p class=MsoNormal>&nbsp;[<span class=SpellE>Intro</span>]&nbsp;</p>\n"
    "<p class=MsoNormal>Std.</p>\n<p class=MsoNormal>[/Intro]</p></div>",
    "<p>Thanks [Why]for your interest[/Why].</p>", "<p>A [Why]<b>bold</b>[/Why] B</p>", "<p>[Why]x[/WHY]</p>",
    "<p>[A]x[/A] and [A]y[/A]</p>", "<p>[A]x[/A]</p><p>[B]</p><p>y</p><p>[/B]</p>",
    "<p>See note [1] and [sic].</p>", "<p>text</p><p>[/Intro]</p>", "<p>[A] x [B] y [/B] z [/A]</p>",
    "<p>Hello [Intro] there</p><p>[/Intro]</p>",
    "<p class=MsoNormal><span style='font-family:Arial'>[Intro]</span></p>"
    "<p class=MsoNormal><span style='font-size:10.0pt;font-family:\"Arial\"'><b>Std.</b></span></p>"
    "<p class=MsoNormal><span style='font-family:Arial'>[/Intro]</span></p>",
    "<p class=A><span style='color:red'>[X]</span></p><p class=B>[/X]</p>",
    "<P class=A>[X]</P><DIV><p>in</p></DIV><p class=B>[/X]</p>", "[A]bare[/A] text",
    "<div><p>[A]</p><table><tr><td>[/A]</td></tr></table></div>", "<p>[A]&#160;</p><p>x</p><p>\t[/A]&nbsp;</p>",
    "<li>[A]</li><li>item</li><li>[/A]</li>", "<h1>[A]</h1><h2>[/A]</h2>", "<pre>[A]</pre><p>[/A]</p>",
    "<p>[A]<p>nested open</p>[/A]</p>", "<div><div>[A] x</div>[/A]</div>",
    "<blockquote>[Q]</blockquote><p>q</p><blockquote>[/Q]</blockquote>",
    "<p>[Jos\u00e9]x[/Jos\u00e9] [Zo_1]\U0001F600[/Zo_1]</p>", "<p>[A][/A]</p>",
    "<p>[A]</p>\n<p>  <span>  <b class=x>std</b></span></p>\n<p>[/A]</p>", SAMPLE_HTML,
]
SECTION_CELLS = [
    {}, {"intro": "(none)", "x": "(none)", "why": "(none)", "a": "(none)", "b": "(none)", "q": "(none)",
         "zo_1": "(none)"},
    {"intro": "Great to see you at A&B.\n\nSecond **para**.", "x": "new", "why": "for meeting with us",
     "a": "see [A] and [1] {FirstName}", "b": "[B]", "q": "One\n\nTwo", "zo_1": "Z\u00f6 \U0001F600"},
    {"intro": "One\n\nTwo", "a": "Hi {FirstName}", "why": "  ", "x": "line1\nline2"},
]


def merge_section_cases(c: Cases) -> None:
    for html in SECTION_HTML:
        c.add("find_sections", {"html": html}, lambda html=html: sorted(merge.find_sections(html)),
              errors=(merge.TemplateSyntaxError,))
        c.add("find_unclosed", {"html": html}, lambda html=html: sorted(merge.find_unclosed(html)),
              errors=(merge.TemplateSyntaxError,))
        for cells in SECTION_CELLS:
            c.add("apply_sections", {"html": html, "cells": cells},
                  lambda html=html, cells=cells: merge.apply_sections(html, cells),
                  errors=(merge.TemplateSyntaxError,))
        c.add("section_markers_left", {"html": html, "names": ["intro", "a", "why"]},
              lambda html=html: merge.section_markers_left(html, {"intro", "a", "why"}))


FONT_NAMES = ["", "   ", "same as template", "  Same As   Template ", "  Times   New Roman ", "Segoe UI",
              "Source Sans 3", 'Arial"; color:red', "Arial;", "<b>", "Arial, sans-serif", "a" * 64, "a" * 65,
              "-x", "Ar{ial}", "x'y", "_x", "x_y", "\u201cArial\u201d", "Mincho \u660e\u671d", "Zo\u00eb Sans",
              "\U0001F600", "Arial\u00d7", "  " + "b" * 90 + "\"  ", "a.b-c d"]

FONT_HTML = [
    "<p style='font-family:\"Calibri\",sans-serif;color:red'>Hi</p>",
    '<span style="font-size:11pt;font-family:&quot;Aptos&quot;,sans-serif">x</span>',
    "<p style='mso-ascii-font-family:Calibri;mso-hansi-font-family:Calibri;mso-ascii-theme-font:minor-latin;"
    "mso-hansi-theme-font:minor-latin;mso-fareast-font-family:\"MS Mincho\"'>x</p>",
    '<font face="Comic Sans MS" size=2>x</font>',
    "<p style='font:bold 12pt Calibri'>x</p>",
    "<p style='font-family:Calibri !important'>x</p>",
    "<p style='font-family:Calibri ! IMPORTANT  '>x</p>",
    "<html><head></head><body><p>Use font-family: Calibri; in CSS</p></body></html>",
    "<html><head><title>t</title></head><body><p>x</p></body></html>",
    "<p>x</p>", "", "plain text only",
    "<html><HEAD></HEAD ><BODY class=x><p>a</p></BODY></html>",
    "<body><p>no head</p></body>", "<bodyx><p>q</p>",
    "<style>p{font-family: ;color:red} @FONT-FACE {font-family:X;src:url(a)} h1{FONT-FAMILY : Y}</style >x",
    "<style>p{font-family:A}",
    "<styles>p{font-family:A}</styles>",
    "<style type=text/css>@font-face{font-family:Z;</style><p>font-family:A</p>",
    "<p style=\"x-font-family:A;myfont:B;font : 9pt A ;Font-Family:'C'\">y</p>",
    "<font FACE='Old'><fontx face=a><font\tface = bare size=1>q</font></fontx></font>",
    "<font><font face=\"unterminated>w</font>",
    "<p style='font-family:&quot;A;B&quot;, &#39;C&#39;;color:x'>v</p>",
    "<p style='font-family:\"A=B\";color:x'>v</p>",
    "<td style=\"mso-ascii-theme-font:minor-latin\">c</td>",
    "<p style='font-family:\u00c9l\u00e9gante'>Jos\u00e9 \U0001F600</p>",
    "<p style=\"font-family:Calibri\" title='font-family:X'>a < b > c</p><1p>",
    "<div style='font-family:A'\n data-x=\"font:9px B\">z",
]


def font_cases(c: Cases) -> None:
    def parse(text: str) -> list:
        got = fonts.parse_font(text)
        return ["1", ""] if got is None else ["0", got]

    for text in FONT_NAMES:
        c.add("parse_font", {"text": text}, lambda text=text: parse(text), errors=(fonts.FontError,))
    for html in FONT_HTML + [SAMPLE_HTML]:
        for font in ["Arial", "Times New Roman", ""]:
            c.add("apply_font", {"html": html, "font": font}, lambda html=html, font=font: fonts.apply_font(html, font))


# ---- row planning: records in the shape TM_Tests builds objects from ----------------

RP_HTML = "<p>Hi {FirstName},</p><p>[Intro]</p><p>Std.</p><p>[/Intro]</p>"
RP_HEADERS = ["to", "cc", "bcc", "subject", "attachments", "template", "font", "firstname", "company", "intro"]
RP_FOLDER = "/wb"
RP_FILES = ["/wb/shared.pdf", "/wb/extra.pdf", "/wb/Jos\u00e9 \U0001F600.pdf"]


def rp_info(html=RP_HTML, subject="Proposal for {Company}", is_html=True, to=(), cc=("team@us.com",), bcc=()):
    return {"path": "t.oft", "subject": subject, "html": html, "is_html": flag(is_html),
            "to": list(to), "cc": list(cc), "bcc": list(bcc)}


def rp_settings(**kw):
    base = {"file_name": "{To}", "blank_fields": "skip row", "font": ""}
    base.update(kw)
    return base


def rp_batch(headers=RP_HEADERS, attachments=("/wb/shared.pdf",), **settings):
    return {"workbook": RP_FOLDER + "/Merge.xlsx", "settings": rp_settings(**settings),
            "attachments": list(attachments), "headers": list(headers)}


def rp_row(number=2, cell_errors=None, **values):
    base = {h: "" for h in RP_HEADERS}
    base.update({"to": "j@x.com", "firstname": "Jane", "company": "ACME"})
    base.update(values)
    return {"number": str(number), "values": base, "cell_errors": dict(cell_errors or {})}


def to_info(r):
    return TemplateInfo(Path(r["path"]), r["subject"], r["html"], r["is_html"] == "1", list(r["to"]), list(r["cc"]),
                        list(r["bcc"]))


def to_batch(r):
    st = r["settings"]
    settings = Settings(Path("/wb/t.oft"), Path("/wb/Out"), "oft", file_name=st["file_name"],
                        blank_fields=st["blank_fields"], font=st["font"])
    return Batch(Path(r["workbook"]), datetime(2026, 11, 30), settings, [Path(a) for a in r["attachments"]],
                 list(r["headers"]), [])


def to_row(r):
    return Row(int(r["number"]), dict(r["values"]), dict(r["cell_errors"]))


def problem_record(p):
    return {"level": p.level, "message": p.message, "row": "" if p.row is None else str(p.row)}


def plan_record(p):
    return {"row": str(p.row), "template": str(p.template), "to": p.to, "cc": p.cc, "bcc": p.bcc,
            "subject": p.subject, "html": p.html, "attachments": [str(a) for a in p.attachments],
            "file_name": p.file_name, "drop_template_attachments": flag(p.drop_template_attachments),
            "recipient_edits": {k: {"mode": e.mode, "addresses": e.addresses} for k, e in p.recipient_edits.items()}}


def run_plan_row(batch, row, info, taken, batch_sections):
    taken_set = set(taken)
    with mock.patch.object(Path, "is_file", lambda self: str(self) in RP_FILES):
        got, problems = rowplan.plan_row(to_batch(batch), to_row(row), to_info(info), taken=taken_set,
                                         batch_sections=set(batch_sections))
    return {"plan": [] if got is None else [plan_record(got)], "problems": [problem_record(x) for x in problems],
            "taken": sorted(taken_set)}


TP_INFOS = [
    rp_info(), rp_info(subject="For {Region}"), rp_info(is_html=False), rp_info(html="<p>[/Intro]</p>"),
    rp_info(html="<p>{Intro} [Intro]x[/Intro]</p>"), rp_info(html="<p>[Intro] Std.</p>"),
    rp_info(html="<p>Note [1] {FirstName}</p>"), rp_info(html="<p>[CC]x[/CC]</p>"),
    rp_info(html="<p>Hi {First-Name}</p><p>[Intro]x[\\Intro]</p>"), rp_info(html="<p>Hi {FirstName} [sic]</p>"),
    rp_info(html="<p>[Font]a[/Font][Subject]b[/Subject][zeta]c[/zeta][Alpha]d[/Alpha]</p>",
            subject="{Zeta} {Alpha} {Company}"),
    rp_info(html="<p>{Q}{FIRST name}[Intro][b][/b]</p>", subject="{q} {Company}"),
    rp_info(html="<p>{{lit}} {Company}</p>", subject="Hi {Company}} [x"),
]


def rowplan_cases(c: Cases) -> None:
    for info in TP_INFOS:
        for headers in (RP_HEADERS, RP_HEADERS + ["region", "zeta", "q", "b"]):
            c.add("template_problems", {"info": info, "headers": headers},
                  lambda info=info, headers=headers: [problem_record(p) for p in
                                                       rowplan.template_problems(to_info(info), headers)])
    for headers, infos, file_name in [
        (RP_HEADERS + ["notes"], [rp_info(), rp_info()], ""),
        (RP_HEADERS + ["notes", "region", "zeta", "x"], [rp_info(), rp_info(html="<p>[/Intro]</p>"),
                                                         rp_info(subject="{Region}", html="[Zeta]q[/Zeta]")], "{To}"),
        (["firstname", "company", "intro"], [rp_info(html="")], "{X} {X"),
        (RP_HEADERS + ["notes", "lastname", "amicusid", "personid"], [rp_info()], "{Last name} {To}"),
    ]:
        c.add("unused_columns", {"headers": headers, "infos": infos, "file_name": file_name},
              lambda headers=headers, infos=infos, file_name=file_name: [problem_record(p) for p in
                                                    rowplan.unused_columns(headers, [to_info(i) for i in infos], file_name)])

    def names(calls):
        taken: set[str] = set()
        out = []
        for pattern, values in calls:
            name, warn = rowplan.make_file_name(pattern, values, taken)
            out.append({"name": name, "warning": [] if warn is None else [problem_record(warn)]})
        return {"results": out, "taken": sorted(taken)}

    for calls in [
        [["{Name}", {"name": 'a/b: "x"'}], ["{Name}", {"name": 'A/B: "X"'}], ["{Name}", {"name": "a/b: 'x'"}],
         ["{Name}", {"name": 'a/b: "x"'}], ["{Name} (2)", {"name": "a_b_ _x_"}]],
        [["{N}", {"n": "CON"}], ["{N}", {"n": "con.txt"}], ["{N}", {"n": "LPT9"}], ["{N}", {"n": "com10"}],
         ["{N}", {"n": "  a.  "}], ["{N}", {"n": "x" * 300}], ["{N}", {"n": ""}], ["{N}", {"n": " . "}],
         ["{N}", {"n": "\U0001F600" * 130}], ["{N}", {"n": "x" * 119 + "\U0001F600z"}],
         ["{N}", {"n": "tab\there\x01\x1fend"}], ["{N} {M}", {"n": "Jos\u00e9", "m": "Zo\u00eb"}],
         ["{N}", {"n": "JOS\u00c9 ZO\u00cb"}], ["Row 7", {}], ["{Missing}", {}], ["{N}", {"n": "a?*|<>b"}]],
    ]:
        c.add("make_file_names", {"calls": calls}, lambda calls=calls: names(calls))

    c.add("leftover_markers", {"subject": "Subject", "html": "<p>{X} and [Intro]</p>", "sections": ["intro"]},
          lambda: rowplan.leftover_markers("Subject", "<p>{X} and [Intro]</p>", {"intro"}))
    c.add("leftover_markers", {"subject": "S {A}", "html": "<p>&#123;X&#125; {a} [Intro]x</p>", "sections": ["intro"]},
          lambda: rowplan.leftover_markers("S {A}", "<p>&#123;X&#125; {a} [Intro]x</p>", {"intro"}))

    scenarios = [
        (rp_batch(), rp_row(), rp_info()),
        (rp_batch(), rp_row(intro="Hi again {FirstName}"), rp_info()),
        (rp_batch(), rp_row(intro="Re: [Intro] meeting"), rp_info()),
        (rp_batch(), rp_row(intro="(none)"), rp_info()),
        (rp_batch(), rp_row(cc="+ boss@us.com"), rp_info()),
        (rp_batch(), rp_row(cc="(none)"), rp_info()),
        (rp_batch(), rp_row(cc="x@us.com"), rp_info()),
        (rp_batch(), rp_row(bcc="+ audit@us.com"), rp_info()),
        (rp_batch(), rp_row(cc="+ boss@us.com", bcc="(none)"), rp_info()),
        (rp_batch(), rp_row(to="(none)"), rp_info()),
        (rp_batch(), rp_row(to=""), rp_info()),
        (rp_batch(), rp_row(to=""), rp_info(to=["default@x.com"])),
        (rp_batch(), rp_row(to="+ more@x.com"), rp_info(to=["default@x.com"])),
        (rp_batch(), rp_row(attachments="+ extra.pdf"), rp_info()),
        (rp_batch(), rp_row(attachments="extra.pdf"), rp_info()),
        (rp_batch(), rp_row(attachments="(none)"), rp_info()),
        (rp_batch(), rp_row(attachments="+ shared.pdf"), rp_info()),
        (rp_batch(), rp_row(attachments="+ missing.pdf; Jos\u00e9 \U0001F600.pdf"), rp_info()),
        (rp_batch(), rp_row(attachments="+ Jos\u00e9 \U0001F600.pdf"), rp_info()),
        (rp_batch(attachments=["/wb/gone.pdf"]), rp_row(), rp_info()),
        (rp_batch(), rp_row(subject="Hello {FirstName}\nagain"), rp_info()),
        (rp_batch(), rp_row(firstname=""), rp_info()),
        (rp_batch(blank_fields="allow"), rp_row(firstname=""), rp_info()),
        (rp_batch(), rp_row(intro="About {Company}", company=""), rp_info()),
        (rp_batch(), rp_row(intro="Hi {Nickname}"), rp_info()),
        (rp_batch(file_name="{CC}"), rp_row(number=7), rp_info()),
        (rp_batch(file_name="{CC}", blank_fields="allow"), rp_row(number=7, cc="(none)"), rp_info()),
        (rp_batch(file_name="{Company} - {FirstName}"), rp_row(company="A/B"), rp_info()),
        (rp_batch(), rp_row(firstname="#N/A", cell_errors={"firstname": "#N/A", "company": "#REF!"}), rp_info()),
        (rp_batch(), rp_row(intro="just a note"), rp_info(html="<p>Hi {FirstName}</p>", subject="S {Company}")),
        (rp_batch(), rp_row(intro="Hi {Nick-Name}"), rp_info()),
        (rp_batch(font="Arial"), rp_row(), rp_info()),
        (rp_batch(font="Arial"), rp_row(font="Georgia"), rp_info()),
        (rp_batch(font="Arial"), rp_row(font="same as template"), rp_info()),
        (rp_batch(), rp_row(font="Arial;color:red"), rp_info()),
        (rp_batch(font="Arial"), rp_row(firstname="<span style='font-family:X'>"), rp_info()),
        (rp_batch(), rp_row(cc="a@x.com; ; b@x.com", to="+"), rp_info()),
        (rp_batch(), rp_row(subject="  "), rp_info(subject="Literal {{x}} for {Company}")),
        (rp_batch(), rp_row(firstname="Jos\u00e9 \U0001F600", company="AT&T <b>"), rp_info()),
        (rp_batch(), rp_row(), rp_info(html="<p>{To} {CC} {BCC}</p>", cc=())),
        (rp_batch(), rp_row(intro="[b]x"), rp_info(html="<p>[Intro]a[/Intro] [b]</p>")),
        (rp_batch(file_name=""), rp_row(number=9), rp_info()),
        (rp_batch(), rp_row(site="https://example.org/a?b=1&c=2"), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(), rp_row(site="MailTo:jo@x.org"), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(), rp_row(site=" www.example.org "), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(), rp_row(site="javascript:alert(1)", firstname=""), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(blank_fields="allow"), rp_row(site=""), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(), rp_row(), rp_info(html='<p>{FirstName}: <a href="{Site}">s</a></p>', subject="S")),
        (rp_batch(), rp_row(intro="See [x](https://x.org) {Site}", site="ftp://x.org"),
         rp_info(html='<p>[Intro]a[/Intro] <a href="{Site}">s</a></p>', subject="S")),
    ]
    for batch, row, info in scenarios:
        c.add("plan_row", {"batch": batch, "row": row, "info": info, "taken": [], "batch_sections": [], "files": RP_FILES},
              lambda b=batch, r=row, i=info: run_plan_row(b, r, i, [], []))
    for taken, sections in [(["j@x.com"], []), (["J@X.COM", "j@x.com (2)"], []), ([], ["intro"])]:
        batch, row, info = rp_batch(), rp_row(intro="Tailored"), rp_info(html="<p>Hi {FirstName}</p>", subject="S {Company}")
        c.add("plan_row", {"batch": batch, "row": row, "info": info, "taken": taken, "batch_sections": sections,
                                  "files": RP_FILES},
              lambda b=batch, r=row, i=info, t=taken, s=sections: run_plan_row(b, r, i, t, s))


# ---- workbook reading, engine and report (Task 7) --------------------------------------

import os  # noqa: E402
import tempfile  # noqa: E402

from templatemerge import build as build_mod  # noqa: E402
from templatemerge.workbook import WorkbookError, cell_text, is_error, read_workbook  # noqa: E402
from templatemerge.testing.fakes import FakeOutlook  # noqa: E402
from templatemerge.testing.helpers import make_wb  # noqa: E402

WB = "/wb"
SAVED = datetime(2026, 11, 30, 9, 0)
FIXTURE = ROOT / "vba" / "tests" / "workbook-fixture.xlsx"


def _norm(value: Any, root: str) -> Any:
    """Replace the temporary folder with /wb in every string."""
    if isinstance(value, str):
        return value.replace(root, WB).replace("\\\\", "/") if root else value
    if isinstance(value, list):
        return [_norm(v, root) for v in value]
    if isinstance(value, dict):
        return {k: _norm(v, root) for k, v in value.items()}
    return value


def sheet_record(ws) -> dict:
    rows, errors = [], []
    for r, row in enumerate(ws.iter_rows(), start=1):
        rows.append([cell_text(c) for c in row])
        errors += [f"{r},{c}" for c, cell in enumerate(row, start=1) if is_error(cell)]
    return {"name": ws.title, "rows": rows, "errors": errors}


def batch_record(b) -> dict:
    s = b.settings
    return {"workbook": str(b.workbook), "saved_at": f"{b.saved_at:%Y-%m-%d %H:%M}" if b.saved_at else "",
            "settings": {"template": str(s.template), "output_folder": str(s.output_folder),
                         "output_format": s.output_format, "file_name": s.file_name,
                         "template_attachments": s.template_attachments, "blank_fields": s.blank_fields,
                         "font": s.font},
            "attachments": [str(a) for a in b.attachments], "headers": b.headers,
            "rows": [{"number": str(r.number), "values": r.values, "cell_errors": r.cell_errors} for r in b.rows]}


def report_record(r) -> dict:
    return {"text": r.to_text(), "problems": [problem_record(p) for p in r.problems],
            "built": [str(p) for p in r.built], "folder": "" if r.folder is None else str(r.folder),
            "rows_total": str(r.rows_total), "ready": str(r.ready), "stopped": flag(r.stopped)}


def workbook_case(c: Cases, **kw) -> None:
    """A workbook built with make_wb: its sheets as grids, and Python's reading of it."""
    import openpyxl

    with tempfile.TemporaryDirectory() as d:
        path = make_wb(Path(d), **kw)
        wb = openpyxl.load_workbook(path, data_only=True)
        sheets = [sheet_record(ws) for ws in wb.worksheets]
        try:
            expect: Any = batch_record(read_workbook(path))
            expect["saved_at"] = ""
            error = None
        except WorkbookError as exc:
            expect, error = None, str(exc)
        case_args = {"path": WB + "/Merge.xlsx", "sheets": _norm(sheets, d)}
    n = c.counts.get("batch_from_sheets", 0) + 1
    c.counts["batch_from_sheets"] = n
    case: dict[str, Any] = {"name": f"batch_from_sheets#{n}", "fn": "batch_from_sheets", "args": case_args}
    if error is None:
        case["expect"] = _norm(expect, d)
    else:
        case["error"] = _norm(error, d)
    c.items.append(case)


def workbook_cases(c: Cases) -> None:
    base = {"Template": "t.oft", "Output folder": "Out", "Output format": "oft"}
    workbook_case(c, settings={"Template": "t.oft", "Output folder": "Out", "Output format": "MSG"},
                  files=["a.pdf"], headers=[" First Name ", "TO"], rows=[["Jane", "j@x.com"], [None, None]])
    workbook_case(c, rows=[["a@x.com"], [None], ["b@x.com"], [" "]])
    workbook_case(c, settings=base | {"template ATTACHMENTS": "Drop", "Blank Fields": "Allow",
                                      "File name": "{LastName}"})
    workbook_case(c, settings=base | {"Template": "C:\\elsewhere\\t.oft"})
    workbook_case(c, settings=base | {"Template": "Templates\\a.oft", "Output folder": "/abs/out"},
                  files=["C:\\docs\\a.pdf", "sub/b.pdf", None, "  c.pdf  "])
    workbook_case(c, settings=base | {"Output format": "pdf"})
    workbook_case(c, settings=base | {"Output format": "  Same   AS template "})
    workbook_case(c, settings=base | {"Output format": None})
    workbook_case(c, settings=base | {"Blank fields": "maybe"})
    workbook_case(c, settings=base | {"Template attachments": "x"})
    workbook_case(c, settings={"Template": "t.oft"})
    workbook_case(c, settings={"Output folder": "Out", "Template": " "})
    workbook_case(c, settings=base | {"Colour": "red"})
    workbook_case(c, settings=base | {"Font": "Arial"})
    workbook_case(c, settings=base | {"Font": "same as template"})
    workbook_case(c, settings=base | {"Font": "x;y"})
    workbook_case(c, settings=base | {"Template": "#N/A"})
    workbook_case(c, skip_tabs=("Attachments",))
    workbook_case(c, skip_tabs=("Settings",))
    workbook_case(c, skip_tabs=("Recipients",))
    workbook_case(c, headers=("To", "Name", "name "), rows=[["a@x.com", "A", "B"]])
    workbook_case(c, headers=("To", None, "Name"), rows=[["a@x.com", "x", "B"]])
    workbook_case(c, headers=("To", None, "Name"), rows=[["a@x.com", None, "B"]])
    workbook_case(c, headers=("To", "FirstName", "Score"),
                  rows=[["a@x.com", "#N/A", 5], ["b@x.com", "Bob", "#REF!"], [None, None, None]])
    workbook_case(c, files=["#DIV/0!"])
    workbook_case(c, headers=("To", "Jos\u00e9 \U0001F600"), rows=[["a@x.com", "Zo\u00eb \U0001F600"]])
    workbook_case(c, headers=(), rows=())
    workbook_case(c, headers=("To",) + tuple(f"C{i}" for i in range(1, 30)),
                  rows=[["a@x.com"] + [None] * 27 + ["late"]])
    workbook_case(c, headers=("To", "A"), rows=[["a@x.com", "x", None, None, "stray"]])


# Engine scenarios, run for real in a temporary folder with templatemerge.testing.fakes.FakeOutlook.

HTML_E = "<p>Hi {FirstName},</p>"


def engine_case(c: Cases, mode: str, *, rows=(["a@x.com", "Ann"], ["b@x.com", "Bob"]), files=("a.pdf",),
                settings=None, headers=("To", "FirstName"), templates=None, exist=("t.oft", "a.pdf"),
                folders=(), removed=None, fail_on=(), unreadable=()) -> None:
    s = {"Template": "t.oft", "Output folder": "Output", "Output format": "oft"} | (settings or {})
    templates = templates or [("t.oft", "Hello {FirstName}", HTML_E, True, [])]
    with tempfile.TemporaryDirectory() as d:
        root = Path(d)
        for rel in exist:
            (root / rel).parent.mkdir(parents=True, exist_ok=True)
            (root / rel).write_text("x")
        for rel in folders:
            (root / rel).mkdir(parents=True)
        wb = make_wb(root, settings=s, files=files, headers=headers, rows=rows)
        os.utime(wb, (SAVED.timestamp(), SAVED.timestamp()))
        before = {p for p in root.rglob("*")}
        batch = read_workbook(wb)
        infos = {root / rel: TemplateInfo(root / rel, subj, html, is_html, attachment_names=list(att))
                 for rel, subj, html, is_html, att in templates}
        fake = FakeOutlook(infos, removed=removed, fail_on=set(fail_on), unreadable={root / u for u in unreadable})
        progress: list = []
        if mode == "check":
            report = build_mod.run_check(wb, fake)
        else:
            report = build_mod.run_build(wb, fake, now=datetime(2026, 11, 30, 9, 51),
                                         progress=lambda done, total: progress.append([str(done), str(total)]))
        written = sorted([str(p), p.read_text(encoding="utf-8")] for p in root.rglob("*")
                         if p.is_file() and p not in before)
        args = {"mode": mode, "batch": batch_record(batch),
                "templates": [{"path": str(root / rel), "subject": subj, "html": html, "is_html": flag(is_html),
                               "to": [], "cc": [], "bcc": [], "attachment_names": list(att)}
                              for rel, subj, html, is_html, att in templates],
                "removed": list(removed or []), "fail_on": list(fail_on),
                "unreadable": [str(root / u) for u in unreadable],
                "files": sorted(str(p) for p in before if p.is_file()),
                "folders": sorted(str(p) for p in before if p.is_dir()) + [d]}
        expect = {"report": report_record(report),
                  "calls": [[p.file_name, str(o), f, flag(dr)] for p, o, f, dr in fake.calls],
                  "reads": [str(p) for p in fake.reads], "progress": progress, "written": written}
        args, expect = _norm(args, d), _norm(expect, d)
    n = c.counts.get("engine", 0) + 1
    c.counts["engine"] = n
    c.items.append({"name": f"engine#{n}", "fn": "engine", "args": args, "expect": expect})


def engine_cases(c: Cases) -> None:
    other = ("other.oft", "Other {FirstName}", "<p>Other</p>", True, [])
    engine_case(c, "build")
    engine_case(c, "build", settings={"Output format": "msg", "Template attachments": "drop"})
    engine_case(c, "build", folders=("Output/2026-11-30 0951", "Output/2026-11-30 0951 (2)"))
    engine_case(c, "build", files=("missing.pdf",))
    engine_case(c, "check", settings={"Template": "nope.oft"})
    engine_case(c, "check", headers=("To", "FirstName", "Template"),
                rows=[["a@x.com", "Ann", "other.oft"], ["b@x.com", "Bob", "other.oft"], ["c@x.com", "C", None]])
    engine_case(c, "build", headers=("To", "FirstName", "Template"),
                rows=[["a@x.com", "Ann", "other.oft"], ["b@x.com", "Bob", None]],
                templates=[("t.oft", "Hello {FirstName}", HTML_E, True, []), other], exist=("t.oft", "a.pdf", "other.oft"))
    engine_case(c, "check", unreadable=("t.oft",))
    engine_case(c, "build", templates=[("t.oft", "Hi {Region}", HTML_E, True, [])])
    engine_case(c, "build", templates=[("t.oft", "Hi", "<p>[Intro]x</p><p>[sic] {FirstName}</p>", True, [])],
                headers=("To", "FirstName", "Intro"), rows=[["a@x.com", "Ann", "y"]])
    engine_case(c, "build", templates=[("t.oft", "Hi", "<p>plain</p>", False, [])])
    engine_case(c, "build", rows=[["a@x.com", "Ann"], [None, "Bob"], ["c@x.com", None]])
    engine_case(c, "build", fail_on=("a@x.com",))
    engine_case(c, "check")
    engine_case(c, "build", settings={"Template attachments": "drop"}, removed=["old.pdf", "b.pdf"])
    engine_case(c, "check", headers=("To", "FirstName", "Notes"), rows=[["a@x.com", "Ann", None]])
    engine_case(c, "build", rows=())
    engine_case(c, "check", rows=())
    engine_case(c, "build", rows=[[None, "Ann"]])
    engine_case(c, "build", headers=("To", "FirstName", "Notes"), rows=[["a@x.com", "Ann", "met at expo"]])
    engine_case(c, "check", templates=[("t.oft", "Hello {FirstName}", HTML_E, True, ["Proposal v1.pdf", "x.docx"])])
    engine_case(c, "build", headers=("To", "FirstName", "Attachments"),
                rows=[["a@x.com", "Ann", "(none)"], ["b@x.com", "Bob", None]])
    engine_case(c, "build", rows=[("a@x.com", "Ann", ""), ("b@x.com", "Bob", "r.msg")],
                headers=("To", "FirstName", "Template"), files=(), exist=("t.oft", "r.msg"),
                templates=[("t.oft", "Hi", HTML_E, True, []), ("r.msg", "Hi", HTML_E, True, [])],
                settings={"Output format": "same as template"})
    engine_case(c, "build", settings={"Template": "U.MSG", "Output format": ""}, files=(), exist=("U.MSG",),
                templates=[("U.MSG", "Hi", HTML_E, True, [])])
    engine_case(c, "build", settings={"Output format": "msg"})
    engine_case(c, "build", settings={"Font": "Arial"})
    engine_case(c, "build", settings={"File name": "{FirstName}"}, rows=[["a@x.com", "Ann"], ["b@x.com", "ann"]])
    engine_case(c, "build", rows=[["a@x.com", "Jos\u00e9 \U0001F600"]], settings={"Output folder": "Out\\Sub dir"})


def report_cases(c: Cases) -> None:
    P = Problem
    reports = [
        build_mod.Report(Path("M.xlsx"), datetime(2026, 11, 30, 9, 5), "build",
                         [P("warning", "W"), P("error", "E", 4)], [Path("x.oft")], Path("Out/f"), rows_total=2),
        build_mod.Report(Path("/wb/Jos\u00e9.xlsx"), None, "check", [], rows_total=3, ready=3),
        build_mod.Report(Path("/wb/M.xlsx"), None, "check", [P("error", "Bad", None), P("warning", "w2", 3)],
                         stopped=True),
        build_mod.Report(Path("/wb/M.xlsx"), datetime(2027, 1, 2, 23, 59), "build", [], rows_total=0),
        build_mod.Report(Path("/wb/M.xlsx"), None, "build",
                         [P("error", "e5", 5), P("warning", "w-batch"), P("error", "e2", 2), P("error", "e5b", 5),
                          P("error", "eb"), P("warning", "w10", 10), P("warning", "w9", 9)],
                         [Path("/o/a.oft"), Path("/o/b.msg")], Path("/o"), rows_total=12, ready=4),
        build_mod.Report(Path("/wb/M.xlsx"), None, "build", [], rows_total=2),
    ]
    for r in reports:
        args = {"workbook": str(r.workbook), "saved_at": f"{r.saved_at:%Y-%m-%d %H:%M}" if r.saved_at else "",
                "mode": r.mode, "problems": [problem_record(p) for p in r.problems],
                "built": [str(p) for p in r.built], "folder": "" if r.folder is None else str(r.folder),
                "rows_total": str(r.rows_total), "ready": str(r.ready), "stopped": flag(r.stopped)}
        c.add("report_text", args, lambda r=r: r.to_text())


def starter_case(c: Cases) -> None:
    import openpyxl

    from templatemerge.workbook import write_starter

    with tempfile.TemporaryDirectory() as d:
        path = Path(d) / "Starter.xlsx"
        write_starter(path)
        sheets = [sheet_record(ws) for ws in openpyxl.load_workbook(path, data_only=True).worksheets]
    c.add("write_starter", {}, lambda: sheets)


def ensure_fixture() -> None:
    """The workbook TM_Excel reads in Office (written once; its bytes would change on every save)."""
    if FIXTURE.exists():
        return
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("Settings")
    for row in (["Setting", "Value"], ["Template", "  t.oft  "], ["Output folder", "Out"], ["Output format", "oft"],
                ["Font", "Arial"]):
        ws.append(row)
    ws = wb.create_sheet("Attachments")
    ws.append(["File"])
    ws.append(["a.pdf"])
    ws = wb.create_sheet("Recipients")
    ws.append(["To", "FirstName", "Date", "Zip", "Count", "Price", "Flag", "Err"])
    ws.append([" a@x.com ", "Jos\u00e9", datetime(2026, 1, 5), 501, 42, 3.5, True, None])
    ws["C2"].number_format = "yyyy-mm-dd"
    ws["D2"].number_format = "00000"
    ws.append(["b@x.com", "  Zo\u00eb  ", None, None, None, None, False, None])
    ws.append([None] * 7 + ["#N/A"])
    ws.append(["c@x.com", "\u201cQ\u201d", None, 7, 1234567, 0.25, None, None])
    ws["D5"].number_format = "00000"
    wb.save(FIXTURE)


def fixture_case(c: Cases) -> None:
    import openpyxl

    wb = openpyxl.load_workbook(FIXTURE, data_only=True)
    sheets = [sheet_record(ws) for ws in wb.worksheets]
    c.add("excel_sheets", {"file": FIXTURE.name}, lambda: sheets)


def build_cases() -> list[dict]:
    c = Cases()
    model_cases(c)
    override_cases(c)
    celltext_cases(c)
    merge_field_cases(c)
    merge_section_cases(c)
    font_cases(c)
    rowplan_cases(c)
    report_cases(c)
    workbook_cases(c)
    engine_cases(c)
    fixture_case(c)
    starter_case(c)
    return c.items


def main() -> None:
    ensure_fixture()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    cases = build_cases()
    vba_cases.write_file(cases, OUT)
    print(f"Wrote {len(cases)} cases to {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
