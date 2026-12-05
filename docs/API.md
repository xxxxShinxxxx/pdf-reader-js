# PDF Reader JS API

Call these functions from a VBA macro in Windows desktop Excel. The public signatures, the 18 common dictionary keys and the ownership of the output ranges follow PDF Reader PQ 1.00. [日本語](API.ja.md)

```vb
Public Function PDF_ReadText(Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, Optional ByVal showLayout As Variant) As Boolean
Public Function PDF_ReadTextFromPath(ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object
Public Function PDF_GetLastError() As Object
```

| Function | Behavior |
|---|---|
| `PDF_ReadText` | Omit the path to open the PDF picker. Supply an absolute path as a string or a single cell containing one. Each visibility option accepts a Boolean or a single cell holding a Boolean and defaults to True. Both sheets are updated even when hidden. Returns True on completion with severity 0 or 1. |
| `PDF_ReadTextFromPath` | Reads a required path and returns a dictionary without changing the user's workbook. Passing False leaves both status-bar properties untouched. |
| `PDF_GetLastError` | Returns a new dictionary with the last accepted call's diagnostic. Severity is 0 for success, 1 for success with warnings, 2 for failure and 3 when recovery is required. Either Object-returning function can return Nothing if dictionary creation fails. |

```vb
Sub ReadFirstTable(ByVal pdfPath As String)
    Dim result As Object, tables As Collection, info As Object, grid As Variant
    Set result = PDF_ReadTextFromPath(pdfPath, False)
    If result Is Nothing Then Exit Sub
    If Not result("Success") Then
        Debug.Print result("ErrorCode"), result("ErrorMessage"), result("OutputState")
        Exit Sub
    End If
    Debug.Print result("PageCount"), result("Text")
    Set tables = result("Tables")
    If tables.Count = 0 Then Exit Sub
    grid = tables(1)
    Set info = result("TableInfo")(1)
    Debug.Print info("RowCount"), info("ColumnCount"), grid(1, 1)
End Sub
```

Read dictionary entries by name. `RawRows` is Empty or a 1-based two-dimensional array. This edition returns the page number in column 1 and the extracted string in column 2. `Tables` holds 1-based two-dimensional Variant arrays of strings. Each corresponding dictionary in `TableInfo` supplies Id, Name, RowCount and ColumnCount. Failure returns empty text, zero pages and empty table collections. The JS-specific `Regions` collection holds layout, cell spans and borders. `LicenseText` contains the embedded third-party notices. Macros using the region dictionaries from an earlier JS development build should read `Regions`.

Sheet output targets `ThisWorkbook`. The English edition writes **PDF Text** and **PDF Layout**. The Japanese edition writes **PDF文字** and **PDFレイアウト**. Existing values or formulas in a newly claimed range, conflicting sheet names and merges that cross the ownership boundary stop the write. Cells outside both old and new ranges retain their contents, formatting and merges. Excel applies row heights and column widths to whole rows and columns. Leave the JS working sheets in the workbook when switching to PQ.

Text order, detected tables and page counts can vary by engine. JS reads existing PDF text. Image-only pages require OCR outside this reader. Password-protected PDFs are unsupported. On failure, inspect `ErrorStage`, `Warnings`, `RecoveryRequired`, `RecoveryScope` and `OutputState`. `ROLLED_BACK` means the previous output was restored. `ROLLBACK_FAILED` means restoration could not be confirmed.

The result also includes `PdfPath`, `ErrorCode`, `ErrorMessage`, `Severity`, `ErrorStage`, `NativeErrorNumber`, `NativeErrorSource`, `NativeErrorDescription`, `Warnings`, `RecoveryRequired`, `RecoveryScope` and `OutputState`. Native error fields retain the engine or operating system detail when available.
