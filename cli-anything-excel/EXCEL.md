# EXCEL.md: analysis and SOP for the Excel harness

## Backend

Excel is closed source, so there is no codebase to analyse. Its supported
automation surface is the COM object model (`Excel.Application`), the same one
VBA uses. The harness wraps it with pywin32 (`win32com.client.DispatchEx`), which
starts a separate `EXCEL.EXE` process that the user's own Excel never sees.

| GUI action | Object model call used |
|------------|------------------------|
| New workbook / Save As | `Workbooks.Add`, `Workbook.SaveAs(FileFormat=51/52/50/56)` |
| Open | `Workbooks.Open(UpdateLinks=0, ReadOnly=...)` with `AutomationSecurity=3` |
| Type a value / formula | `Range.Value`, `Range.Formula`, `Range.FormulaLocal` |
| Paste a block | `Range(Cells(r1,c1), Cells(r2,c2)).Value = 2D tuple` |
| Insert / rename / delete sheet | `Worksheets.Add(Before)`, `.Name`, `.Delete()` |
| Format cells | `Font`, `Interior`, `NumberFormat` (LCID 1033), `HorizontalAlignment`, `Borders` |
| Format as Table | `ListObjects.Add(xlSrcRange)` |
| Insert chart | `ChartObjects().Add`, `Chart.SetSourceData`, `ChartType` |
| Calculate Now | `Application.CalculateFull` / `CalculateFullRebuild` |
| Export PDF | `Workbook/Worksheet.ExportAsFixedFormat(xlTypePDF)` |
| Save as CSV / old formats | `SaveAs(xlCSVUTF8)`, `SaveCopyAs` + `SaveAs` |

## Data model

The native `.xlsx/.xlsm/.xlsb/.xls` file is the project. No side JSON project file
is needed: the session is "which file, open read-only or read-write, modified or not".

## COM pitfalls found while building

- Excel exits only after every Python COM proxy is released; `quit()` runs `gc`, waits
  for the PID and terminates only that PID after a timeout.
- Parameterized properties (`Resize`, `Offset`) are not callable through dynamic
  dispatch: ranges are built with `Range(Cells(), Cells())`.
- `Worksheets.Add` ignores `After`; insertion uses `Before` plus `Move`.
- Property puts/gets use LCID 0, which makes `NumberFormat` locale-dependent;
  `put_property/get_property` force LCID 1033. `Formula` stays English.

## Not covered

VBA/macros (blocked on purpose), pivot tables, Power Query, conditional formatting,
data validation, charts on separate chart sheets, password-protected files, previews.
