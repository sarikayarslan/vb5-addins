"""Finds mistakes that would stop the VB5 build, without needing VB5.

Checks undeclared names, duplicate declarations, wrong argument counts for the
project's own procedures, and unbalanced blocks. It is not a compiler: types and
the members of outside objects are not checked.
"""
import re

KEYWORDS = set("""access and any append as binary boolean byref byte byval call case class close collection const
currency date declare dim do double each else elseif empty end enum erase error event exit explicit false for
friend function get global goto if implements in input integer is let lib like line long loop me mod new next not
nothing null object on open option optional or output paramarray preserve print private property public put
random read redim rem resume select set shared single static step stop string sub then to true type until variant
wend while with withevents write xor alias attribute base compare text""".split())

# VB5 runtime functions and objects used by the project; extend when needed
RUNTIME = set("""app array asc ascw cbool ccur cdate cdbl chr cint clng cstr cvar dir doevents environ err fileattr
format freefile hex iif inputbox instr int isarray isempty ismissing isnull isnumeric isobject kill lbound lcase
left len lof ltrim mid msgbox now right rtrim screen shell space str strcomp string trim typename
ubound ucase unload val vbide""".split())

OPEN = [("if", r"if\b.*\bthen$"), ("for", r"for\b"), ("do", r"do\b"), ("while", r"while\b"),
        ("select", r"select case\b"), ("with", r"with\b")]
CLOSE = {"end if": "if", "next": "for", "loop": "do", "wend": "while", "end select": "select", "end with": "with"}


def logical_lines(text):
    """(line number, code) with strings blanked, comments dropped, continuations joined."""
    out, buf, start = [], "", 0
    for no, raw in enumerate(text.split("\n"), 1):
        code = re.sub(r'"[^"]*"', '""', raw)
        code = code.split("'")[0].strip()
        start = start or no
        if code.endswith(" _"):
            buf += code[:-1]
            continue
        if (buf + code).strip():
            out.append((start, (buf + code).strip()))
        buf, start = "", 0
    return out


def split_top(s):
    parts, depth, cur = [], 0, ""
    for ch in s:
        depth += (ch == "(") - (ch == ")")
        if ch == "," and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    return parts + [cur] if (cur.strip() or parts) else []


def names_in(decl):
    out = []
    for part in split_top(decl):
        part = re.sub(r"^\s*((optional|byval|byref|paramarray|withevents)\s+)*", "", part, flags=re.I)
        m = re.match(r"[A-Za-z]\w*", part)
        if m:
            out.append(m.group(0).lower())
    return out


def matching(s, i):
    depth = 0
    for k in range(i, len(s)):
        depth += (s[k] == "(") - (s[k] == ")")
        if depth == 0:
            return k
    return len(s)


PROC = re.compile(r"^(?:(public|private|friend)\s+)?(?:static\s+)?(sub|function|property (?:get|let|set))\s+(\w+)\s*\(", re.I)
MODULE_DECL = re.compile(r"^(public|private|global|dim|const)\s+(?:const\s+)?(.*)$", re.I)


def parse(text):
    """Module-level names and procedures of one file."""
    level, procs, cur = {}, [], None
    for no, code in logical_lines(text):
        if re.match(r"(attribute|option|version|begin|multiuse|implements)\b", code, re.I) or code.upper() == "END":
            if cur is None:
                continue
        m = PROC.match(code)
        if m:
            a = m.end() - 1
            cur = {"name": m.group(3).lower(), "kind": m.group(2).lower(), "line": no, "body": [],
                   "private": (m.group(1) or "").lower() == "private",
                   "params": names_in(code[a + 1:matching(code, a)])}
            procs.append(cur)
        elif re.match(r"end (sub|function|property)\b", code, re.I):
            cur["closed"] = True
            cur = None
        elif cur is not None:
            cur["body"].append((no, code))
        else:
            d = re.match(r"^(?:(public|private)\s+)?declare\s+(?:sub|function)\s+(\w+).*?(\(.*)$", code, re.I)
            if d:
                args = d.group(3)
                level[d.group(2).lower()] = ((d.group(1) or "public").lower(), len(names_in(args[1:matching(args, 0)])))
                continue
            d = MODULE_DECL.match(code)
            if d:
                for n in names_in(d.group(2)):
                    level[n] = (d.group(1).lower(), None)
    return level, procs


def call_args(stmt, start, is_statement):
    """Argument count of a call whose name ends at start, or None if it is not a call."""
    rest = stmt[start:]
    if rest.startswith("("):
        return len(split_top(rest[1:matching(rest, 0)]))
    if is_statement and not re.match(r"\s*=", rest):
        return len(split_top(rest))
    return None


def lint(files):
    errors, parsed = [], {n: parse(t) for n, t in files.items()}
    shared, arity = set(), {}
    for name, (level, procs) in parsed.items():
        if name.endswith(".cls"):
            continue
        for n, (scope, count) in level.items():
            if scope in ("public", "global"):
                shared.add(n)
        for p in procs:
            if not p["private"]:
                shared.add(p["name"])
                arity[p["name"]] = len(p["params"])

    for name, (level, procs) in parsed.items():
        local_arity = dict(arity)
        local_arity.update({n: c for n, (_, c) in level.items() if c is not None})
        local_arity.update({p["name"]: len(p["params"]) for p in procs})
        module = shared | set(level) | {p["name"] for p in procs}
        seen = set()
        for p in procs:
            if (p["name"], p["kind"]) in seen or p["name"] in level:
                errors.append(f"{name}:{p['line']}: duplicate name {p['name']}")
            seen.add((p["name"], p["kind"]))
            if not p.get("closed"):
                errors.append(f"{name}:{p['line']}: {p['name']} has no End")
            declared = list(p["params"])
            labels, jumps, stack = set(), [], []
            for no, code in p["body"]:
                m = re.match(r"(dim|static|const)\s+(.*)$", code, re.I)
                if m:
                    declared += names_in(m.group(2))
                m = re.match(r"(\w+):$", code)
                if m:
                    labels.add(m.group(1).lower())
            for d in {d for d in declared if declared.count(d) > 1 or d == p["name"]}:
                errors.append(f"{name}:{p['line']}: {p['name']}: duplicate declaration of {d}")
            known = module | set(declared) | labels | KEYWORDS | RUNTIME

            for no, code in p["body"]:
                m = re.search(r"\bgoto\s+([A-Za-z]\w*)", code, re.I)
                if m and m.group(1).lower() not in labels:
                    errors.append(f"{name}:{no}: no label {m.group(1)}")
                for stmt in [s.strip() for s in re.split(r":(?!=)", code)]:
                    low = stmt.lower()
                    closer = next((k for k in CLOSE if re.match(k + r"\b", low)), None)
                    if closer:
                        if not stack or stack[-1] != CLOSE[closer]:
                            errors.append(f"{name}:{no}: unexpected {closer}")
                        else:
                            stack.pop()
                    else:
                        stack += [k for k, rx in OPEN if re.match(rx, low)][:1]
                bare = re.sub(r"\bas\s+(new\s+)?[\w.]+", "", code, flags=re.I)
                bare = re.sub(r"\bnew\s+\w+", "", bare, flags=re.I)
                bare = re.sub(r"\b\w+\s*:=", "", bare)
                bare = re.sub(r"&H[0-9A-Fa-f]+&?", "0", bare)
                for m in re.finditer(r"(?<![\w.#])[A-Za-z]\w*", bare):
                    w = m.group(0).lower()
                    if w not in known and not w.startswith("vb"):
                        errors.append(f"{name}:{no}: undeclared name {m.group(0)}")
                    if w in local_arity and w not in declared:
                        before = bare[:m.start()].rstrip().lower()
                        at_start = before == "" or before.endswith((":", " then", " else", "then"))
                        count = call_args(re.split(r":(?!=)", bare[m.end():])[0] if at_start else bare[m.end():], 0, at_start)
                        if at_start and count is not None and not bare[m.end():].startswith("("):
                            count = len(split_top(re.split(r"\belse\b", re.split(r":(?!=)", bare[m.end():])[0], flags=re.I)[0]))
                        if count is not None and count != local_arity[w]:
                            errors.append(f"{name}:{no}: {m.group(0)} takes {local_arity[w]} argument(s), got {count}")
            if stack:
                errors.append(f"{name}:{p['line']}: {p['name']}: unclosed {stack[-1]}")
    return errors


BROKEN = '''Option Explicit
Private Function Two(ByVal a As Long, ByVal b As Long) As Long
    Dim x As Long, X As Long
    typo = 1
    Two = Two(1)
    If a Then
End Function
'''


def self_test():
    """The linter must notice each planted mistake."""
    found = "\n".join(lint({"broken.bas": BROKEN}))
    return [w for w in ("duplicate declaration of x", "undeclared name typo", "takes 2 argument(s), got 1", "unclosed if")
            if w not in found]
