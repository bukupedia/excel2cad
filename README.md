# excel2cad - ExcelText for AutoCAD 2022

An AutoCAD 2022 add-in that imports text from a specific cell range of an Excel
file into the drawing, with interactive point picking on the screen. No Visual
Studio, no build step, no `.NETLOAD`.

```
ExcelText/
├── ExcelText.lsp          AutoLISP command (load this with APPLOAD)
├── ExcelText-Read.ps1     helper that reads the spreadsheet (started automatically)
├── ExcelText-Demo.xlsx    demo workbook with values in D133:D143
└── QUICKSTART.md          step by step guide
```

## Quick start

1. `APPLOAD` -> load `ExcelText/ExcelText.lsp`.
2. Type `EXCELTEXT`.
3. Pick the file, sheet and range (for example `D133:D143` or `D133-D143`).
4. Set text height, decimals, comma decimals, justification and layer.
5. Choose a placement mode, pick the points, done.

Full instructions, prompt reference and troubleshooting:
[ExcelText/QUICKSTART.md](ExcelText/QUICKSTART.md).

## Features

- Reads `.xlsx`, `.xlsm`, `.csv` and `.txt` without Excel or Office installed,
  straight from the Open XML package, so a workbook that is open in Excel can
  still be read.
- Ranges: `D133:D143`, `D133-D143`, `D133`, `A1:B10`, `D:D`; spaces and `$` are
  ignored.
- Number formatting: decimal places and `.` -> `,` replacement, applied to
  numeric cells only.
- Text height, left / center / middle-center justification, active layer or any
  layer (created when missing).
- Placement: evenly between two picked points, or a fixed offset along a picked
  direction.
- Rotation: automatic from the picked direction, manual angle, or a two point
  pick, with an auto-flip option that keeps text readable.
- One undo step per import, `Esc` safe, and a text style with a fixed height does
  not block the import.
- Settings are remembered between sessions.

## Design notes

- The tool is deliberately two plain files: an AutoLISP command and a
  PowerShell helper. There is no DCL dialog, because a dialog file has to be
  found on the AutoCAD support path and adds a second failure point. The command
  line prompts remember their last answers instead, so a repeat run is mostly
  pressing Enter.
- `.xlsx` is read from the ZIP package, not through Excel COM. This keeps the
  tool independent of Office and lets it read a workbook that is open in Excel.
- Text objects are written with `entmake`, which sets the height explicitly and
  therefore ignores a fixed height in the current text style.

## Requirements

AutoCAD 2022 on Windows, and Windows PowerShell 5.1 (part of Windows 10 and 11).
