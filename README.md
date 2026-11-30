# Vim Excel Viewer

Edit Microsoft Excel `.xlsx` workbooks directly inside Vim or Neovim.

Vim Excel Viewer renders Excel worksheets as editable ASCII tables while preserving workbook structure, formatting, and formulas. Changes are written back to the original workbook using a fast Rust backend with a built-in Excel formula engine.

No Microsoft Excel, LibreOffice, WPS Office, Python, or OpenPyXL is required.

---

## Features

### Workbook

* Open `.xlsx` files directly in Vim or Neovim
* Save changes back to the original workbook
* Multiple worksheet support
* Add worksheets
* Rename worksheets
* Delete worksheets
* Switch between worksheets
* Save updates the buffer in place (cursor and scroll position stay)
* Automatic first-time Rust build
* Pure Rust backend

### Cell Editing

* Edit cells using normal Vim commands
* Jump directly to any cell (`A1`, `B25`, ...)
* Statusline displays the current worksheet, active cell, and formula
* Supports Normal mode and Visual mode operations

### Formula Engine

* Display calculated formula results
* View the original formula of the current cell from the statusline
* Toggle between calculated values and formulas
* Automatically recalculate formulas after editing
* Formula dependency evaluation
* Circular reference detection
* Built-in formula parser and evaluator
* Built-in date and time functions
* Excel date serial values and relative formula references
* No external calculation engine required

### Formatting

* Preserve existing formatting
* Preserve merged cells
* Merge cells
* Unmerge cells
* Toggle **Bold**
* Toggle *Italic*
* Change font color
* Change background color
* Supports named colors and custom `#RRGGBB` colors

### Rendering

* Automatic column sizing
* Built-in syntax highlighting
* URLs
* Numbers
* Dates
* Table borders
* Real Excel formatting (bold, italic, foreground color, background color)

---

## Requirements

### Vim / Neovim

* Vim 8.2+
* Neovim 0.7+

### Rust

Rust and Cargo are required only for the initial build.

Verify installation:

```bash
cargo --version
```

Install Rust:

```bash
curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh
```

---

## Installation

### vim-plug

```vim
Plug 'polopalay/excel.vim'
```

Then:

```vim
:PlugInstall
```

### lazy.nvim

```lua
{
    "polopalay/excel.vim",
}
```

---

## First Build

The Rust backend is built automatically the first time an Excel file is opened.

To build manually:

```vim
:ExcelBuild
```

Generated binary:

Linux / macOS

```text
rs/target/release/excel
```

Windows

```text
rs/target/release/excel.exe
```

---

## Opening Workbooks

```bash
vim report.xlsx
```

or

```bash
nvim report.xlsx
```

Example:

```text
+----------+--------+
| Name     | Amount |
+----------+--------+
| Alice    | 100    |
+----------+--------+
| Bob      | 250    |
+----------+--------+
```

Save normally:

```vim
:w
```

or

```vim
:ExcelSave
```

---

# Worksheet Commands

| Command                    | Description      |
| -------------------------- | ---------------- |
| `:ExcelSheets`             | List worksheets  |
| `:ExcelSheetOpen Sheet1`   | Open worksheet   |
| `:ExcelSheetAdd NewSheet`  | Create worksheet |
| `:ExcelSheetRename`        | Rename worksheet |
| `:ExcelSheetDelete Sheet1` | Delete worksheet |

---

# Cell Navigation

Jump directly to a cell.

```vim
:ExcelGoto C15
```

Tab completion is supported.

The current worksheet, active cell, and formula (if present) are displayed automatically in the Vim statusline.

Example:

```text
Sheet1 / C15  =SUM(A1:A10)
```

---

# Supported Formula Features

## Operators

Arithmetic

```text
+
-
*
/
^
%
```

Comparison

```text
=
<>
<
<=
>
>=
```

Concatenation

```text
&
```

## References

```text
A1
B25
$A$1
A1:A10
B2:D8
```

## Functions

```text
SUM
AVERAGE
MIN
MAX
COUNT
ABS
ROUND
IF
AND
OR
NOT
CONCAT
CONCATENATE
ROW
COLUMN
DATE
YEAR
MONTH
DAY
WEEKDAY
TODAY
NOW
IFERROR
```

Additional features

* Automatic dependency evaluation
* Circular reference detection (`#CIRCULAR!`)
* Formula result caching
* Excel date serial support
* Relative and absolute cell references (`A1`, `$A1`, `A$1`, `$A$1`)
* Automatic reference adjustment when applying formulas

---

# Supported Features

| Feature                      | Status |
| ---------------------------- | ------ |
| Read XLSX                    | ✓      |
| Write XLSX                   | ✓      |
| Formula Evaluation           | ✓      |
| Formula Viewer               | ✓      |
| Automatic Recalculation      | ✓      |
| Dependency Evaluation        | ✓      |
| Date & Time Functions        | ✓      |
| ROW / COLUMN                 | ✓      |
| Formula Reference Shifting   | ✓      |
| Circular Reference Detection | ✓      |
| Multiple Worksheets          | ✓      |
| Add Worksheet                | ✓      |
| Rename Worksheet             | ✓      |
| Delete Worksheet             | ✓      |
| Merge Cells                  | ✓      |
| Unmerge Cells                | ✓      |
| Preserve Merged Cells        | ✓      |
| Bold                         | ✓      |
| Italic                       | ✓      |
| Font Color                   | ✓      |
| Background Color             | ✓      |
| Cell Navigation              | ✓      |
| Statusline Formula Preview   | ✓      |
| XLS Format                   | ✗      |
| Charts Editing               | ✗      |
| Embedded Images              | ✗      |
| Pivot Tables                 | ✗      |
| VBA Macros                   | ✗      |

---

# Limitations

### Editing

* Inserting/removing columns is not supported: a save that changes the number of cells in an existing row is refused (appending/removing at the end of a row is allowed)
* Typing `\n` inside a cell becomes a line break (so `C:\new` is not kept literally)
* A `|` inside a cell is shown and typed as `\|`
* `.5`, `+5` and `true` are stored as number / boolean; prefix with `'` to keep text (`'007`, `'+84...`). `1,000`, `50%` and dates such as `2024-01-01` are stored as text
* Copying a row (`yy` / `p`) in value mode copies values only, not formulas or styles
* Typing into a hidden cell of a merged range is refused
* If the file changed on disk since it was loaded, saving is refused (`:e!` reloads, `:w!` overwrites)
* Undo (`u`) does not go back past `:w`, a style/merge command or a sheet switch
* A sheet whose table would exceed 3,000,000 cells is not opened

### Formulas

* Cross-worksheet references, named ranges, whole columns/rows (`A:A`, `1:1`) and functions not listed above (`VLOOKUP`, `SUMIF`, ...) are not evaluated: an unchanged formula (including one whose references only moved with inserted/deleted rows) keeps the value Excel cached until Excel recalculates, a new or edited one shows `#NAME?` until Excel recalculates
* Array formulas are not evaluated; a save that would move one is refused
* Deleting a row turns single references to it into `#REF!`; a range deleted entirely moves to the next row instead
* `TODAY()` and `NOW()` use UTC

### Rows and sheets

* Inserting/deleting rows does not shift conditional formatting, data validation, hyperlinks, auto filter, tables, comments, drawings, defined names or references from other sheets
* Renaming a sheet updates cell and chart formulas and defined names, but not conditional formatting, data validation or hyperlinks
* A sheet referenced by formulas on another sheet cannot be deleted

### Not supported

* Only `.xlsx` files
* Number formats (currency, percentage, date) are not applied; dates show as serial numbers
* Charts and pivot tables are not editable, embedded images are ignored, VBA macros are preserved but cannot be edited
* Extremely complex Excel layouts may not render identically to Microsoft Excel
* Run `cargo test --release` in `rs/` for the round-trip checks

---

# Formatting Commands

## Font Color

```vim
:ExcelSetFg red
```

Visual mode:

```vim
:'<,'>ExcelSetFg blue
```

## Background Color

```vim
:ExcelSetBg yellow
```

Visual mode:

```vim
:'<,'>ExcelSetBg "#FFE599"
```

## Bold

```vim
:ExcelBold
```

Visual selection:

```vim
:'<,'>ExcelBold
```

## Italic

```vim
:ExcelItalic
```

Visual selection:

```vim
:'<,'>ExcelItalic
```

---

# Merge Cells

Merge selected cells:

```vim
:'<,'>ExcelMerge
```

Unmerge:

```vim
:ExcelUnmerge
```

or

```vim
:'<,'>ExcelUnmerge
```

---

# Supported Colors

Named colors:

```text
red
green
blue
yellow
orange
purple
gray
white
black
none
```

Custom colors:

```text
#RRGGBB
```

Example:

```vim
:ExcelSetBg "#D9EAD3"
```

---

# Commands

| Command             | Description             |
| ------------------- | ----------------------- |
| `:ExcelBuild`       | Build Rust backend      |
| `:ExcelSave`        | Save workbook           |
| `:ExcelSheets`      | List worksheets         |
| `:ExcelSheetOpen`   | Open worksheet          |
| `:ExcelSheetAdd`    | Add worksheet           |
| `:ExcelSheetRename` | Rename worksheet        |
| `:ExcelSheetDelete` | Delete worksheet        |
| `:ExcelGoto`        | Jump to a cell          |
| `:ExcelShowFormula` | Toggle formula display  |
| `:ExcelSetFg`       | Change font color       |
| `:ExcelSetBg`       | Change background color |
| `:ExcelBold`        | Toggle bold             |
| `:ExcelItalic`      | Toggle italic           |
| `:ExcelMerge`       | Merge cells             |
| `:ExcelUnmerge`     | Unmerge cells           |
| `:ExcelApplyFormula` | Fill the first cell's formula over the selection |

---

# Syntax Highlighting

Built-in highlighting includes:

* Numbers
* Dates
* URLs
* Table borders
* Existing Excel bold text
* Existing Excel italic text
* Existing Excel font colors
* Existing Excel background colors

---

# ZIP Plugin Compatibility

Excel workbooks are ZIP containers internally.

The plugin automatically overrides Vim's built-in `zip.vim` handlers for `.xlsx` files, so no additional configuration is required.

---

# License

MIT

---

# Credits

Built with

* Rust
* Vim
* Neovim
* ZIP
* quick-xml
