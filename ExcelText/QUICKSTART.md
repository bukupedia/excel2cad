# ExcelText for AutoCAD 2022 - quick start

ExcelText reads a cell range from an Excel file and places the values as text
objects in your drawing. You pick the points on screen.

There is nothing to compile and nothing to install. Two files do all the work:

| File | What it is |
| --- | --- |
| `ExcelText.lsp` | The AutoCAD command. Load this one. |
| `ExcelText-Read.ps1` | A helper that reads the spreadsheet. `ExcelText.lsp` starts it automatically. |
| `ExcelText-Demo.xlsx` | Optional demo workbook. Values sit in `A3:A13`. |

Keep both files in the same folder. The folder can be anywhere.

## 1. Load the tool (once per drawing session)

1. Start AutoCAD 2022.
2. Type `APPLOAD` and press Enter.
3. Select `ExcelText.lsp`, then click **Load**.
4. Close the dialog. The command line shows:
   `ExcelText loaded. Type EXCELTEXT to import text`.

You can also drag `ExcelText.lsp` into the drawing window.

## 2. Run it

Type `EXCELTEXT` and press Enter. Answer the prompts. Press Enter to accept the
value shown in `< >`.

| Prompt | What to do |
| --- | --- |
| Select the Excel or CSV file | Pick your `.xlsx`, `.xlsm` or `.csv` file. |
| Worksheet name or number | Type the number from the list, or the sheet name. Skipped for CSV files. |
| Cell range | Type `A3:A13`, `A3-A13`, `A3`, `A1:B10` or `D:D`. Spaces are ignored. |
| Text height | Drawing units, for example `1.5`. |
| Decimal places | `2` turns `1` into `1.00`. Use `0` for whole numbers. |
| Replace decimal point with comma | Yes turns `1.00` into `1,00`. Only numbers are touched; text cells stay as they are. |
| Justification | `Left`, `Center` or `MiddleCenter`. |
| Layer | A layer name, or Enter for the current layer. A missing layer is created. |
| Placement | `Even` or `Fixed`, see below. |
| Offset distance | Only for `Fixed`, for example `6`. |
| Rotation | `Auto`, `Manual` or `Pick`, see below. |
| Rotation angle in degrees | Only for `Manual`, for example `0` or `90`. |
| Auto-flip text so it stays readable | Yes keeps text right side up when the direction points left. |
| Pick the START point | Click in the drawing. |
| Pick the END point / DIRECTION point | Click again. A rubber band follows the cursor. |

Option prompts accept the first letter: `E` or `F` for placement, `A`, `M` or
`P` for rotation, `L`, `C` or `M` for justification, `Y` or `N` for yes/no. The
full word works too. Press Enter to keep the value in `< >`.

Every text object lands in the current space on the chosen layer, all in one
undo step. On the Model tab that is model space. Type `U` once to remove the
whole import.

## 3. The two placement modes

**Even** - you click a start point and an end point. The texts spread evenly
along that line, first text on the start point, last text on the end point.
The spacing is automatic.

**Fixed** - you click a start point and a direction point. The angle comes from
those two points, and every text sits `Offset distance` further along the row.

## 4. The three rotation modes

**Auto** follows the line you picked between the start and end point.

**Manual** uses the angle you typed, measured in degrees from the X axis.

**Pick** asks for two more clicks and uses the angle between them.

## 5. Try it in one minute

1. Load `ExcelText.lsp`.
2. Run `EXCELTEXT`.
3. Choose `ExcelText-Demo.xlsx`.
4. Press Enter for every prompt. The range already defaults to `A3:A13`.
5. Click a start point, then an end point.

You get 11 texts: `DN100`, `1,00`, `2,50`, `12,35`, `Steel pipe`, `100,00`,
`0,50`, `-3,75`, `Ø 108 x 4`, `42,00`, `7,25`.

## 6. If something goes wrong

**"ExcelText-Read.ps1 was not found"** - AutoCAD could not see the helper file.
The tool asks you for it once; point it at `ExcelText-Read.ps1` in the same
folder. The path is remembered.

**"The file could not be read. It may be locked by another program"** - save the
workbook in Excel and run the command again. A workbook that is open in Excel
can normally be read, but a file being written at that moment cannot.

**Nothing happens after EXCELTEXT** - check the command line for a message
starting with `ExcelText:`. Every error is reported there.

**The prompts still show old values** - every answer is remembered in
`%APPDATA%\ExcelText\ExcelText.cfg`. Type the new value once and it is stored,
or delete that file to start from the built in defaults.

**Text is placed but the numbers look wrong** - check the decimal places and the
comma setting. Only numeric cells are formatted; text cells are copied exactly.

**PowerShell is blocked by company policy** - ask IT, or run
`powershell -ExecutionPolicy Bypass -File ExcelText-Read.ps1 -Path <file> -Range <range> -Out <file>`
by hand to confirm the helper works.

## 7. Good to know

- No Excel installation is needed. The helper reads the `.xlsx` file directly.
- Text height is written into every text object, so a text style with a fixed
  height does not block the import.
- Empty cells keep their slot in the row, but no text is created for them. This
  keeps the remaining values lined up with the spreadsheet rows.
- Pressing Esc during picking leaves the drawing untouched.
- Excel date cells arrive as `yyyy-mm-dd` text.
- Text is written in the Windows ANSI code page. Characters outside that code
  page are passed through as Unicode escapes and rebuilt by AutoCAD, so most
  languages work; very old AutoCAD text styles may show them differently.
- Settings are remembered in `%APPDATA%\ExcelText\ExcelText.cfg`.
- Type `EXCELTEXTHELP` for a one screen reminder.
