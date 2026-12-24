# VB5Tools

A small, free add-in for the **Visual Basic 5.0 IDE (SP3)**. It adds a **VB5 Tools** submenu to the *Add-Ins* menu with these tools:

| Tool | What it does |
|---|---|
| **Insert Error Handler** | Inserts an `On Error GoTo` block into the procedure under the cursor. The block comes from a template file you can edit. |
| **Go to Definition** | Jumps to where the name under the cursor is declared: a local variable, a parameter, a module-level variable, a constant, a `Type`/`Enum`, an API declaration, a procedure, or a control. It follows VB's scope rules: current procedure → current module → public names of standard modules. `frmX.Foo` looks only in `frmX`, and `f.Foo` looks in the type `f` is declared as. If the type is unknown (`As Object`), you pick from a numbered list. |
| **Find References** | Lists every line in the project that uses the name under the cursor (or the selected name), with its module, procedure and line number. Event procedures of a control (`cmdOK_Click`) are listed too. Comments and string contents are ignored. |
| **Indent Procedure / Module / Project** | Re-indents code: `If`, `For`, `Do`, `While`, `With`, `Select Case`, `Type`, `Enum`, and line continuations. Labels and line numbers stay in column 1. |
| **Find Form by Caption** | Type part of a form's title ("Customer card") or name to open its designer. Captions are read from the saved files. |
| **Show Differences / Show History (SourceSafe)** | On the right-click menu of the Project window. Runs the same command from *Tools → SourceSafe* for the selected file. Needs the Visual SourceSafe add-in. |
| **Audit Project** | Writes a text report: missing `Option Explicit`, unused variables, constants, API declarations and procedures, and form/control names that don't use the expected prefixes. |

*Go to Definition*, *Find References*, *Insert Error Handler* and *Indent Procedure* are also on the right-click menu of the code window.

It is written in plain VB5. It has no external dependencies, and you don't need a Microsoft Office install.

## Build and install

1. Download this repository (green **Code** button → *Download ZIP*) and extract it.
2. Open `src\VB5Tools.vbp` in VB5.
   - If *Project → References* shows **MISSING: Microsoft Visual Basic 5.0 Extensibility**, untick it and tick the one on your machine (`VB5EXT.OLB`).
3. Run **File → Make VB5Tools.dll**. VB registers the DLL automatically.
4. With the project still open, type this in the **Immediate window** (Ctrl+G) and press Enter:
   ```
   AddToINI
   ```
   This adds `VB5Tools.Connect` to `VBADDIN.INI`.
5. Restart VB. Open **Add-Ins → Add-In Manager**, tick **VB5Tools**, and optionally tick *Load on Startup*.

To use the DLL on another PC, copy `VB5Tools.dll` there and run `regsvr32 VB5Tools.dll`. Then add this line under `[Add-Ins32]` in `C:\Windows\VBADDIN.INI`:
```
VB5Tools.Connect=0
```

## Settings

The first time it runs, the add-in creates two files next to the DLL, so keep the DLL in a folder you can write to:

- **`VB5Tools.ini`** (*VB5 Tools → Settings...*)
  - `[Indent]`: `Width` (default 4) and `FixedContinuation` (1 = continuation lines get one extra level, 0 = keep their relative alignment).
  - `[Audit]`: turns each check on or off (`1`/`0`). `CheckErrorHandlers` lists procedures with no `On Error`. It is off by default.
  - `[RightClick]`: set `CodeWindow=0` or `SourceSafe=0` to leave that right-click menu alone.
  - `[ComponentPrefixes]` and `[ControlPrefixes]`: allowed name prefixes, comma separated. The key is the component type, or the control's class name (`TextBox=txt`, `MSFlexGrid=flx,grd` ...). Add or change entries to match your own naming convention. A key with no entry is not checked.
- **`ErrorTemplate.txt`** (*VB5 Tools → Edit Error Template...*)
  - Text under `[TOP]` goes right after the procedure declaration. Text under `[BOTTOM]` goes right before `End Sub` / `End Function` / `End Property`.
  - Placeholders: `{PROC}`, `{KIND}` (`Sub`/`Function`/`Property`), `{MODULE}`, `{PROJECT}`.

Default template:
```vb
    On Error GoTo ErrHandler
    ...
ExitHere:
    Exit {KIND}
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "{MODULE}.{PROC}"
    Resume ExitHere
```

## Notes and limitations

- **Back up or commit your code before you run *Indent Project* for the first time.** The indenter only rewrites lines whose indentation changed, but it is a heuristic, not a full VB parser. Don't count on the editor's Undo to revert a whole module or project.
- "Unused" findings in the audit are also heuristic. Before you delete anything, check for code that is called late-bound (through `Object`), called from another project, or listed as `Public` members of public classes in ActiveX projects. Public members of class modules and user controls are not checked, for this reason.
- If your files are under source control and not checked out, they are read-only. VB lets you change the code in memory, but it can't save it.
- Reports go to `%TEMP%\VB5Tools_Audit.txt` and `%TEMP%\VB5Tools_References.txt` and open in Notepad.
- Find References matches by name. Members of other objects that have the same name (for example `.Caption`) are listed too.
- It should also work in VB6 after you switch the Extensibility reference to `VB6EXT.OLB`. This hasn't been tested.

## Tests

`python tests/run_tests.py` (Windows, Python 3) runs the text-handling code under VBScript, and checks the source for VB6-only functions, undeclared names, wrong argument counts and unbalanced blocks. It doesn't replace a build in VB5.

## Status

Early version (1.0). It has not been compiled in VB5 yet, so the first build may need small fixes. Issues and pull requests are welcome.

## License

MIT. See [LICENSE](LICENSE).
