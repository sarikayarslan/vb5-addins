"""Tests for the parts of VB5Tools that do not need the VB5 IDE (Windows only).

The pure text functions are extracted from src/, their type declarations are
stripped, and the result runs under VBScript. This does NOT prove that the
project compiles in VB5.

Usage: python tests/run_tests.py
"""
import pathlib
import re
import subprocess
import sys
import tempfile

import vb_lint

SRC = pathlib.Path(__file__).resolve().parent.parent / "src"


def read(name):
    return (SRC / name).read_bytes().decode("ascii").replace("\r\n", "\n")


def procs(name, wanted):
    text, found = read(name), []
    for proc in wanted:
        m = re.search(r"^(?:Public|Private) (Sub|Function) %s\(.*?^End \1$" % proc, text, re.S | re.M)
        assert m, f"{proc} not found in {name}"
        found.append(m.group(0))
    return "\n\n".join(found)


def port():
    code = "\n\n".join([
        procs("modUtil.bas", ["IMax", "LTrimWS", "TrimWS", "FirstIdent", "StartsWithWord", "EndsWithWord",
                              "StripModifiers", "CodePart", "HasContinuation", "LogicalCode", "CommentContinues",
                              "WordPos", "DeclaredProc", "TypeOfName",
                              "SplitStr", "ReplaceAll"]),
        procs("modIndent.bas", ["IndentRange", "Classify", "StatementEnd", "ClassifyStatement",
                                "IsLabel", "Push", "TopKind", "PopTo"]),
        procs("modFindForm.bas", ["FormCaption"]),
        procs("modAudit.bas", ["DeclNames", "AddDeclName"]),
    ])
    code = code.replace('Mid$(s, i, 1) = " "', 's = Left(s, i - 1) & " " & Mid(s, i + 1)')
    code = re.sub(r"Dim (\w+) As New Collection, ", r"Dim \1: Set \1 = New Coll\nDim ", code)
    code = re.sub(r"(\w)\(\) As String", r"\1", code)
    code = re.sub(r" As (?:New )?[A-Za-z_.]+", "", code)
    return re.sub(r"\b(Left|Right|Mid|UCase|LCase|Space|String)\$", r"\1", code)


SHIM = '''
Dim mStack, mSP
Class Coll
  Public Text
  Public Sub Add(x): Text = Text & "<" & x & ">": End Sub
End Class
Function IsWordChar(ch)
  IsWordChar = False
  If Len(ch) = 0 Then Exit Function
  IsWordChar = (InStr(1, "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_", ch, 0) > 0) Or (AscW(ch) > 127)
End Function
Function IniReadLong(a, b, d): IniReadLong = d: End Function
Function ToLines(src)
  Dim v, i, L
  v = Split(src, "|")
  ReDim L(UBound(v) + 1)
  For i = 0 To UBound(v): L(i + 1) = v(i): Next
  ToLines = L
End Function
Sub TestIndent(src)
  Dim L, i, r
  L = ToLines(src)
  IndentRange L, 1, UBound(L)
  For i = 1 To UBound(L): r = r & "|" & L(i): Next
  WScript.Echo Mid(r, 2)
End Sub
Sub TestDecl(src)
  Dim L, j, s
  L = ToLines(src)
  s = LogicalCode(L, 1, UBound(L), j)
  WScript.Echo DeclNames(Mid(s, Len(FirstIdent(s)) + 1)).Text
End Sub
Sub TestCaption(src): WScript.Echo "[" & FormCaption(Replace(src, "|", vbCrLf)) & "]": End Sub
SetLocale 1055
'''

# upper-case declaration, name -> type
TYPES = {
    ('DIM F AS FRMFATURA', 'F'): 'FRMFATURA',
    ('DIM FF AS LONG, F AS NEW CLSX', 'F'): 'CLSX',
    ('DIM F(1 TO 3) AS CLSX', 'F'): 'CLSX',
    ('PRIVATE SUB A(BYVAL N AS LONG, F AS FRMX)', 'F'): 'FRMX',
    ('PUBLIC FUNCTION F(BYVAL N AS LONG) AS CLSX', 'F'): 'CLSX',
    ('DIM RS AS ADODB.RECORDSET', 'RS'): 'ADODB.RECORDSET',
    ('DIM F, G AS CLSX', 'F'): '',
}

PROCS = {
    'PRIVATE SUB CMBSEHIR_CLICK()': 'CMBSEHIR_CLICK',
    'PUBLIC STATIC FUNCTION F(X AS LONG) AS LONG': 'F',
    'PROPERTY GET AD() AS STRING': 'AD',
    'END SUB': '',
    'EXIT FUNCTION': '',
    'PRIVATE DECLARE FUNCTION G LIB': '',
}

# Expected layout; the input is the same text with leading blanks removed.
INDENT = {
    "blocks": """Public Sub A()
    If x Then
        Select Case y
            Case 1
                b = 1
            Case Else
                b = 2
        End Select
    ElseIf z Then
        With q
            .c = 1
        End With
    Else
        d
    End If
ErrHandler:
    Resume Next
End Sub""",
    "Next j, i closes two loops": """Sub A()
    For i = 1 To 3
        For j = 1 To 3
            c
    Next j, i
    d
End Sub""",
    "one-line loops": """Sub A()
    For i = 1 To 3: x = i: Next
    Do While Not rs.EOF: rs.MoveNext: Loop
    y = 1
End Sub""",
    "loop opened after a colon": """Sub A()
    x = 0: For i = 1 To 3
        y = 1
    Next
End Sub""",
    "single-line If": """Sub A()
    If a Then b: c
    If a Then For i = 1 To 3: x = i: Next
    If a Then ' comment
        d
    End If
End Sub""",
    "named arguments and strings": """Sub A()
    Foo a:=1, b:=2
    s = "x: For i"
    y = 1
End Sub""",
    "keyword-named Type members": """Private Type T
    Type As Long
    If As Long
End Type
Dim q As Long""",
    "Declare opens nothing": """Private Declare Function F Lib "x" () As Long
Dim q As Long""",
    "line numbers": """Sub A()
10  If a Then
20      b
30  End If
End Sub""",
}

# Continuations keep their own indentation, so input and output are given in full.
INDENT_FULL = {
    "comment continuation is not code": (
        "Sub A()|' note _|If this is text Then|y = 1|End Sub",
        "Sub A()|    ' note _|    If this is text Then|    y = 1|End Sub"),
    "statement continuation keeps alignment": (
        "Sub A()|If a And _|   b Then|c|End If|End Sub",
        "Sub A()|    If a And _|       b Then|        c|    End If|End Sub"),
}

HEAD = "VERSION 5.00|Begin VB.Form frmX |"
CAPTIONS = {
    HEAD + '   Caption         =   "Customer card"|   Begin VB.Label a |      Caption         =   "No"|   End|End|':
        "[Customer card]",
    HEAD + '   Begin VB.Label a |      Caption = "No"|   End|   Caption = "R&&D ""x"""|End|': '[R&D "x"]',
    HEAD + '   Begin VB.Label a |      Caption = "No"|   End|End|Attribute VB_Name = "frmX"|': "[]",
    HEAD + '   Caption = $"frmX.frx":0000|End|': "[]",
    HEAD + '   Caption = ""|End|': "[]",
}

DECL = {
    "Dim a As Long, b(1 To 3, 2) As String, c$": "<a><b><c>",
    "Dim a As Long, _|    b As String": "<a><b>",
    "Dim a: a = 1": "<a>",
}

# Added in VB6; using them would break the VB5 build
VB6_ONLY = r"(?<![\w.])(Split|Join|Replace|InStrRev|StrReverse|Round|Filter|CallByName|MonthName|WeekdayName)\$?\("


def static_checks():
    errors = []
    for f in sorted(SRC.iterdir()):
        if f.suffix not in (".bas", ".cls", ".vbp"):
            continue
        raw = f.read_bytes()
        if re.search(rb"[^\x00-\x7f]", raw):
            errors.append(f"{f.name}: non-ASCII character")
        if re.search(rb"(?<!\r)\n", raw):
            errors.append(f"{f.name}: line without CRLF")
        for no, line in enumerate(raw.decode("ascii", "replace").splitlines(), 1):
            code = re.sub(r'"[^"]*"', '""', line).split("'")[0]
            if f.suffix != ".vbp" and re.search(VB6_ONLY, code):
                errors.append(f"{f.name}:{no}: VB6-only function")
    vbp = read("VB5Tools.vbp")
    if "{EF404E00-EDA6-101A-8DAF-00DD010F7EBB}#5.0#" not in vbp:
        errors.append("VB5Tools.vbp: wrong Extensibility library GUID")
    listed = set(re.findall(r"^(?:Module|Class)=\w+; (\S+)$", vbp, re.M))
    actual = {f.name for f in SRC.iterdir() if f.suffix in (".bas", ".cls")}
    if listed != actual:
        errors.append(f"VB5Tools.vbp: file list differs: {sorted(listed ^ actual)}")
    return errors


def main():
    cases = []
    for name, want in INDENT.items():
        lines = want.split("\n")
        flat = [re.sub(r"^(\d+) +", r"\1 ", s.strip()) for s in lines]
        cases.append((name, "TestIndent", "|".join(flat), "|".join(lines)))
    cases += [(n, "TestIndent", src, want) for n, (src, want) in INDENT_FULL.items()]
    cases += [(f"caption {want}", "TestCaption", src, want) for src, want in CAPTIONS.items()]
    cases += [(src, "TestDecl", src, want) for src, want in DECL.items()]

    cases += [(f"type of {n} in {d}", "WScript.Echo TypeOfName", d + '", "' + n, w) for (d, n), w in TYPES.items()]
    cases += [("procedure in " + d, "WScript.Echo DeclaredProc", d, w) for d, w in PROCS.items()]

    calls = "\n".join('%s("%s")' % (fn, src if fn.startswith("WScript") else src.replace('"', '""')) for _, fn, src, _ in cases)
    with tempfile.TemporaryDirectory() as tmp:
        vbs = pathlib.Path(tmp) / "test.vbs"
        vbs.write_text(SHIM + calls + "\n\n" + port() + "\n", encoding="ascii")
        run = subprocess.run(["cscript", "//nologo", str(vbs)], capture_output=True, text=True, timeout=60)
    got = run.stdout.splitlines()

    failed = 0
    for i, (name, _, _, want) in enumerate(cases):
        have = got[i] if i < len(got) else "(no output) " + run.stderr.strip()
        ok = have == want
        failed += not ok
        print(("ok    " if ok else "FAIL  ") + name)
        if not ok:
            print("  want: " + want + "\n  have: " + have)
    sources = {f.name: read(f.name) for f in SRC.iterdir() if f.suffix in (".bas", ".cls")}
    missed = ["linter missed: " + w for w in vb_lint.self_test()]
    for e in static_checks() + vb_lint.lint(sources) + missed:
        failed += 1
        print("FAIL  " + e)
    print(f"{len(cases)} cases + static checks, {failed} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
