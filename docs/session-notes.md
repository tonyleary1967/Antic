# Tacheter session notes

A summary of the help sessions up to 28 November 2026. The reusable code is in `../vba/`.

## VBA topics covered
| Topic | Where it ended up |
|---|---|
| Fill a listbox or combobox from an array or a table column | `vba/ListBoxHelpers.bas`, `vba/ListBoxFormCode.txt` |
| Show table header names in a listbox | `HeaderNames` in `vba/TableHelpers.bas` |
| Find a table row and change a value | `SetTableValue` in `vba/TableHelpers.bas` |
| Fill a combobox with unique, sorted, filtered values (Mac-safe) | `FillComboFiltered` in `vba/ListBoxHelpers.bas` |
| Add rows to a table, including in bulk | `AddRowByName` / notes in `vba/TableHelpers.bas` |
| Add a row without overwriting a formula column | `AddRowByName` (writes only named columns) |
| Reset variables, clear arrays (`Erase`) | Notes below |
| Find several records and return them as an array of a user type | `GetOrders` in `vba/TableHelpers.bas` |
| Check whether an array is allocated, and its size | `IsAllocated`, `ArrayLen` in `vba/CollectionHelpers.bas` |
| Search for a substring | Notes below |
| UK dates in text boxes | `ParseUKDate` in `vba/DateHelpers.bas` |
| Set a combobox's current value safely | `SelectComboItem` in `vba/ListBoxHelpers.bas` |
| `On Error GoTo 0` | Notes below |
| `Select Case` | Notes below |
| Listbox column widths, header labels and filtering | `SetupListBox`, `FilterListBox` in `vba/ListBoxFormCode.txt` (paste into the form) |
| Optional parameters | Notes below |
| `Scripting.Dictionary` crashes on Mac | Replaced with Collections: `vba/CollectionHelpers.bas` |

## Quick reminders
- **Reset:** numbers `= 0`, strings `= vbNullString`, Variant `= Empty`, objects `Set x = Nothing`, arrays `Erase arr`, Dictionary `.RemoveAll`, Collection `Set col = New Collection`.
- **`Erase`:** on a fixed-size array it resets the values; on a dynamic array it deallocates it (`ReDim` before reuse).
- **`On Error GoTo 0`:** turns error handling off again after `On Error Resume Next`, and clears `Err`. Read `Err.Number` before it.
- **Substring search:** `InStr(1, s, find, vbTextCompare) > 0` (case-insensitive); `InStrRev` finds the last match; `Like "*x*"` matches wildcards.
- **`Select Case`:** use `Case Is >= 90`, `Case 80 To 89`, `Case "A", "B"`, `Case Else`; `Select Case True` tests conditions. There's no fall-through and no `break`.
- **Optional parameters:** `Optional x As Long = -1`. `IsMissing` works only for a `Variant` with no default. Named arguments: `MySub a, filterVal:="Smith"`. `ParamArray` must come last.

## Architecture discussion (2026-11-25)
- The data model is normalised, with Scenario and Version fields on orders, so that budget-vs-forecast-vs-actual reporting is a PivotTable with Scenario across the columns.
- Excel is the right home for the modelling and what-if engine. A database (cloud) is only needed later, for multi-user data entry. Access is ruled out because it's Windows only.
- Keep parameters in one table that formulas reference. Keep inputs, calculations and outputs on separate sheets.

## Web interface (2026-11-28)
- Recommended: an **Office Add-in** (Office.js), where the web UI runs inside Excel and writes to the same tables. It works on Windows, Mac and Excel on the web.
- Add a row: `context.workbook.tables.getItem("Orders").rows.add(null, [[...]])`, passing `null` for formula columns.
- Read a lookup: `tables.getItem("Customers").getDataBodyRange().load("values")`.
- Limits: it can't call VBA directly; it needs an HTTPS host for everyday use; it's installed by sideloading a manifest file or deployed by a Microsoft 365 admin.
- Next step: an Order entry add-in prototype, once the table names and columns are available.
