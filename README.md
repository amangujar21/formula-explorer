# Formula Explorer (VBA)

A pure-VBA Excel add-in that adds **Explore Formula** and **Back** buttons: break a
cell's formula into a tree of components, see each one's value and range, and drill
through references into other cells' formulas. It's an `.xlam` with one standard module,
three classes and one UserForm, with no .NET and no COM add-in.

![Explore Formula](docs/screenshot.png)

## What it does

**Explore Formula** (ribbon: *Formula Explorer > Navigation > Explore Formula*,
**Ctrl+Shift+F**, or macro `ExploreFormula`) opens the *Explore Formula* window for the active cell:

- the formula on top; below it a tree with the columns **Component**, **Value** and
  **Range Address**
- the root is *Initial selection: <cell>*. Below it the formula is broken down:
  - first at its lowest-precedence operator: comparison, then `&`, then `+ -`,
    then `* /`, then `^`
  - a function call is shown by its name, with one child per argument
  - the breakdown continues until only single values and references are left
- every component shows its own evaluated value (3 decimals, `<array>`, or the error
  name). A component with exactly one reference also shows that reference's address:
  `B4` on the same sheet, `'Sheet'!B4` on another sheet, `'[Book.xlsx]Sheet'!B4` in
  another workbook. Names, tables and spill ranges resolve too.
- selecting a component highlights it in the formula and selects its range in the sheet.
  This unhides the sheet and the range's rows/columns if needed
  (except for whole-column or whole-row references).
- **Right** or **Enter** on a reference drills into that cell's formula, which appears
  in place as a sub-tree. For a multi-cell range it drills into the first cell. If that cell holds a constant, you get "No formula to drill down
  further."
- selecting **Initial selection** (the top row) selects the cell you started from again.

| Key | Action |
|---|---|
| Up / Down | move |
| Right / Enter | expand; on a reference, drill into its formula |
| Left | collapse, or go to the parent |
| Double-click | expand/collapse |
| Shift+H / Shift+G / Shift+X | help page / go to the worksheet (window stays open) / show the ESC tip on Cancel for 15 s |
| Esc | close |

It's a sizable window that opens in the top-right quarter of the screen, where Win+Right then
Win+Up would put it. It uses the monitor Excel is on, and you can move or resize it. The formula
box sits on a draggable splitter. The columns start at 50 / 24 / 24 %; drag a header
edge to resize one, and the others shrink in proportion. The buttons carry
?, page and lightning icons.

Only one Explore Formula window can be open at a time. Clicking the button again brings
it to the front.

**Back** (macro `GoBack`) re-selects the cell you started Explore Formula from. Repeated
clicks step through earlier starting cells, then wrap around. It keeps up to about
10 cells.

### Implementation notes

- VBA has no tree control. The *Microsoft TreeView* in `mscomctl.ocx` is an ActiveX
  control that doesn't load in 64-bit Office. So the tree is drawn in a 3-column ListBox.
  The tree lines and ▾/▸ markers are characters in Segoe UI. Their
  widths are measured when the window opens, and each row is padded with spaces so the
  lines sit under their parent's marker. The vertical lines have small gaps between rows,
  and rows with a ▾/▸ sit 2-3 px lower than their value.
- UserForms can't be resized, so the add-in adds a resizable border with a Win32
  call (`MakeFormResizable`). It keeps a normal caption rather than a thin
  tool-window caption, because Windows doesn't snap tool windows with Win+arrow keys.
- Ctrl+Shift+F opens Explore Formula. While the add-in is
  loaded, this replaces Excel's own Ctrl+Shift+F (Format Cells, Font tab).
- Components longer than 255 characters show no value, because of Excel's `Evaluate`
  limit. The whole formula still shows the cell's value.
- Formulas containing `INDIRECT` are not rewritten before evaluation.

## Install

1. Download `FormulaExplorer.xlam` from this repository.
2. Excel: *File > Options > Add-ins > Manage: Excel Add-ins > Go... > Browse*, pick the file, tick it.
3. A **Formula Explorer** tab appears on the ribbon.

If you would rather paste the code into an existing workbook or add-in, import the
files in `dist\import\` with *File > Import File* in the VBA editor (`.frm` needs its `.frx` next to it).
Ctrl+Shift+F is set in `Auto_Open`, so it works without the ribbon XML too (after pasting,
save and reopen the file, or run `Auto_Open` once). If your file already has an `Auto_Open`,
move its one line into yours.
You can also type `ExploreFormula` / `GoBack` in Alt+F8 and click *Run*. They aren't listed there,
because the module is `Option Private Module` (that keeps its functions out of Excel's formula autocomplete).

To paste the form code instead of importing the `.frm`: insert a UserForm, name it
`frmFormulaExplorer`, and paste `src\frmFormulaExplorer.vba` into its code window. Don't paste
from `dist\import\frmFormulaExplorer.frm`: its header lines only work through *Import File*.
The four other files must be in the project too.

## Build from source

The sources in `src\` are plain text and are what should be reviewed and
version-controlled. The build writes `FormulaExplorer.xlam` to this folder and the
manual-import files to `dist\import\`.

```powershell
.\build.ps1          # -> FormulaExplorer.xlam (+ dist\import\*)
.\tests\test.ps1     # builds a sample model in a hidden Excel and checks everything
```

Both need Excel for Windows with *Trust Center > Macro Settings > Trust access to the
VBA project object model* switched on. They start their own hidden Excel instance and
do not touch any Excel you already have open.

| File | Role |
|---|---|
| `src\modFormulaExplorer.bas` | all standard-module code, in sections: button icons; formula tokenizer and reference resolver (names, tables, other sheets/books, plus a dependents scan ready for porting *Trace Range Dependents*); the component tree (values, addresses, drill-down); `ExploreFormula`, `GoBack`, range selection, ribbon callbacks |
| `src\frmFormulaExplorer.vba` | the UserForm's code (controls are created in code, so there is no binary `.frx` to maintain) |
| `src\clsFENode.cls` | one row of the tree |
| `src\clsFERef.cls` | one resolved reference |
| `src\clsFEButton.cls` | one button of the window (box + caption labels) |
| `src\customUI14.xml` | ribbon tab |

## Notes and limits

- **Break on All Errors safe.** The code does not use errors for control flow, so it
  runs quietly even with the VBE's *Break on All Errors* setting. The one exception is a
  single probe for `Formula2`, which only fails on Excel 2019 and older.
- References into closed workbooks show no address, and their values come from Excel's
  cached link values.
