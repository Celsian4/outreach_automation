"""Counts the arguments of every call between the VBA modules. LibreOffice lets a call with too many
or too few pass; Outlook refuses to compile it.

Usage: python3 scripts/check_calls.py FILE...   (exit 1 and one line per wrong call)
Calls to standard modules and to a file's own procedures are checked, not calls on objects.
It also refuses calls to a name nothing declares, and names that are words of the language (Put, Get, Input...), which LibreOffice allows.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

DEF = re.compile(r"^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property (?:Get|Let|Set))\s+(\w+)\s*(?:\((.*)\))?", re.I)

# Words VBA keeps for itself: no procedure, parameter or variable can have one as its name.
RESERVED = set("""abs addressof and any array as attribute boolean byref byte byval call case cbool cbyte ccur cdate
cdbl cdec cint circle clng clnglng clngptr close const csng cstr currency cvar cverr date debug declare dim do
doevents double each else elseif empty end endif enum eqv erase event exit false fix for friend function get
global gosub goto if imp implements in input inputb int integer is lbound len lenb let like lock long longlong
longptr loop lset me mod new next not nothing null on open option optional or paramarray preserve print private
pset public put raiseevent redim rem resume return rset scale seek select set sgn shared single spc static stop
string sub tab then to true type typeof ubound unlock until variant wend while with withevents write xor""".split())


# What VBA itself offers to call without a module's name in front.
BUILT_IN = set("""abs array asc ascw atn cbool cbyte ccur cdate cdbl cdec choose chr chrw cint clng clnglng cos createobject
csng cstr curdir cvar cverr dateadd datediff datepart dateserial datevalue day dir environ eof exp fileattr filecopy
filedatetime filelen filter fix format formatnumber freefile getattr getobject getsetting hex hour iif inputbox instr
instrrev int isarray isdate isempty iserror ismissing isnull isnumeric isobject join lbound lcase left len lenb loc lof
log ltrim mid minute month monthname msgbox now oct partition replace rgb right rnd round rtrim second sgn shell sin
space spc split sqr str strcomp strconv string strptr strreverse switch tab tan timer timeserial timevalue trim typename
ubound ucase val varptr vartype weekday weekdayname year callbyname savesetting deletesetting doevents beep kill mkdir
rmdir chdir chdrive name randomize load unload sendkeys setattr appactivate objptr line""".split())


def names_made(code: str) -> list[str]:
    """The names a line declares."""
    d = DEF.match(code)
    if d:
        params = [re.sub(r"^\s*(?:(?:Optional|ByVal|ByRef|ParamArray)\s+)*", "", p, flags=re.I) for p in split_top(d.group(4) or "")]
        return [d.group(3)] + [re.match(r"\w*", p).group(0) for p in params]
    m = re.match(r"\s*(?:Dim|Static|ReDim(?:\s+Preserve)?|(?:Public|Private)(?:\s+Const|\s+WithEvents)?|Const)\s+(.*)", code, re.I)
    if not m or re.match(r"(Declare|Enum|Type|Event)\b", m.group(1), re.I):
        return []
    return [re.match(r"\s*(\w*)", p).group(1) for p in split_top(m.group(1))]


def logical_lines(text: str):
    """(line number, code) with strings emptied, comments cut and continued lines joined."""
    start, held = 0, ""
    for n, raw in enumerate(text.replace("\r\n", "\n").split("\n"), 1):
        code = re.sub(r'"(?:[^"]|"")*"', '""', raw)
        code = code.split("'", 1)[0].rstrip()
        if not held:
            start = n
        if code.endswith(" _"):
            held += code[:-1]
            continue
        yield start, held + code
        held = ""


def split_top(args: str) -> list[str]:
    out, depth, cur = [], 0, ""
    for ch in args:
        depth += (ch == "(") - (ch == ")")
        if ch == "," and depth == 0:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    return out + [cur] if (cur.strip() or out) else []


def closing(code: str, at: int) -> int:
    depth = 0
    for i in range(at, len(code)):
        depth += (code[i] == "(") - (code[i] == ")")
        if depth == 0:
            return i
    return len(code)


def main() -> int:
    modules: dict[str, dict[str, tuple[int, int]]] = {}
    lines: dict[str, list[tuple[int, str]]] = {}
    paths: dict[str, Path] = {}
    classes = set()
    private: set[tuple[str, str]] = set()
    for name in sys.argv[1:]:
        path = Path(name)
        module = path.stem
        paths[module] = path
        if path.suffix != ".bas":
            classes.add(module)
        lines[module] = list(logical_lines(path.read_text(encoding="latin-1")))
        defs = modules.setdefault(module, {})
        for _, code in lines[module]:
            m = DEF.match(code)
            if not m or m.group(2).lower() in ("property let", "property set"):
                continue
            params = split_top(m.group(4) or "")
            least = sum(1 for p in params if not re.match(r"\s*(Optional|ParamArray)\b", p, re.I))
            most = 999 if any(re.match(r"\s*ParamArray\b", p, re.I) for p in params) else len(params)
            defs[m.group(3)] = (least, most)
            if (m.group(1) or "").lower() == "private":
                private.add((module, m.group(3).lower()))
    bad = checked = 0
    for module, code_lines in lines.items():
        for n, code in code_lines:
            for made in names_made(code):
                if made.lower() in RESERVED:
                    print(f"{paths[module]}:{n}: {made} is a word of the language, so nothing can be named that")
                    bad += 1
    # A name in a call that nothing declares: LibreOffice finds out only when that line runs.
    offered = {name.lower() for m in modules if m not in classes for name in modules[m] if (m, name.lower()) not in private}
    for module, code_lines in lines.items():
        known = BUILT_IN | RESERVED | offered | {name.lower() for name in modules[module]}
        for _, code in code_lines:
            known.update(made.lower() for made in names_made(code))
            known.update(n.lower() for n in re.findall(r"\bDeclare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+(\w+)", code))
            for more in re.findall(r"\bDim\s+(.*)", code):                  # after a colon or Then
                known.update(n.lower() for n in re.findall(r"(\w+)\s*(?:\([^)]*\))?\s*(?:As\b|,|$)", more))
        for n, code in code_lines:
            if re.match(r"\s*(Attribute|Option|(?:Public |Private )?Declare|#|VERSION|BEGIN|END$)", code):
                continue
            called = re.findall(r"(?<![\w.!])([A-Za-z]\w*)\$?\(", code)
            called += re.findall(r"(?:^|\bThen|\bElse|:)\s*([A-Za-z]\w*)(?=\s+[\w\"-]|\s*$)(?!\s+As\b)(?!:)", code)
            for name in called:
                if name.lower() not in known:
                    print(f"{paths[module]}:{n}: there is no {name}")
                    bad += 1
    call = re.compile(r"(?:\b(\w+)\s*\.\s*)?\b(\w+)\b")
    for module, code_lines in lines.items():
        own = modules[module]
        inside = None
        for n, code in code_lines:
            d = DEF.match(code)
            if d:
                inside = d.group(3)
                continue
            if re.match(r"\s*(Dim|Public|Private|Const|Attribute|End|Exit|On Error|ReDim)\b", code):
                continue
            for m in call.finditer(code):
                who, proc = m.group(1), m.group(2)
                before = code[: m.start()].rstrip()
                if who:
                    if before.endswith("."):
                        continue
                    if who in modules and who not in classes:
                        want = modules[who].get(proc)
                        if want is not None and who != module and (who, proc.lower()) in private:
                            print(f"{paths[module]}:{n}: {who}.{proc} is private")
                            bad += 1
                        if want is None:
                            if not re.search(rf"^\s*Public\s+(?:Const\s+|WithEvents\s+)?{proc}\b", "\n".join(c for _, c in lines[who]), re.M):
                                print(f"{paths[module]}:{n}: {who} has no {proc}")
                                bad += 1
                            continue
                    else:
                        continue                      # the object's class isn't known here
                else:
                    if before.endswith(".") or proc not in own or proc == inside and not code[m.end():].startswith("("):
                        continue
                    want = own[proc]
                rest = code[m.end():]
                if rest.startswith("("):
                    end = closing(code, m.end())
                    got = len(split_top(code[m.end() + 1:end]))
                    statement = re.search(r"(?:^|\bThen|\bElse|:)\s*$", before) and code[end + 1:].strip()
                    if statement and not code[end + 1:].lstrip().startswith(("=", ".")):
                        got = len(split_top(rest))
                elif re.search(r"(?:^|\bThen|\bElse|:)\s*$", before) and not rest.lstrip().startswith("="):
                    got = len(split_top(re.split(r"\s+Else\b", rest)[0]))
                else:
                    got = 0
                    if re.match(r"\s*=", rest) and re.search(r"(?:^|\bSet)\s*$", before):
                        continue
                checked += 1
                if not want[0] <= got <= want[1]:
                    print(f"{paths[module]}:{n}: {proc} takes {want[0]} to {want[1]} arguments, not {got}")
                    bad += 1
    print(f"Arguments: {checked} calls checked, {bad} wrong")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
