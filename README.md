# PDF Reader JS

Extract text and tables from PDFs in Windows desktop Excel using VBA. A single BAS file bundles PDF.js and the resources it needs. Microsoft Edge runs the parser, and the VBA module retrieves the results through Windows UI Automation.

[日本語](README.ja.md) · [API reference](docs/API.md) · [Tested environments](docs/COMPATIBILITY.md)

**Version 1.00 release candidate.**

## Install

1. Use a macro-enabled Excel workbook (`.xlsm`). Start with a copy if the workbook already contains business data.
2. On GitHub, open the [English BAS](import_ascii/modPdfReaderJS_en.bas) or the [Japanese BAS](import_cp932/modPdfReaderJS_ja.bas) and use **Download raw file**. In the ZIP, the same files are in the matching import folders.
3. Press **Alt + F11** in Excel and choose **File > Import File**. Import one edition, then save the workbook.

The English BAS uses ASCII. The Japanese BAS uses CP932 for Japanese Windows and VBE. The module is named `modPdfReaderJS`. Running the imported module requires Windows desktop Excel and Microsoft Edge, with the standard VBA references.

## Select a PDF and write the results

Add this example to a separate standard module in the same workbook.

```vb
Sub ReadPDF()
    Dim diagnostic As Object

    If PDF_ReadText() Then Exit Sub

    Set diagnostic = PDF_GetLastError()
    If diagnostic Is Nothing Then Exit Sub

    Debug.Print diagnostic("ErrorStage"), diagnostic("ErrorCode")
    Debug.Print diagnostic("ErrorMessage")
End Sub
```

The file picker lets you choose one PDF. You can also pass an absolute file path to `PDF_ReadText`. Output goes to the workbook containing the imported BAS. The English edition uses **PDF Text** and **PDF Layout**. The Japanese edition uses **PDF文字** and **PDFレイアウト**. Keep custom reports on separate sheets since the reader refreshes its managed areas.

## Read the text and tables in VBA

Save the [sample invoice](https://github.com/xxxxShinxxxx/pdf-reader-pq/blob/main/examples/fixtures/invoice_valid.pdf) in the same local folder as your saved workbook.

```vb
Sub ExtractPDF()
    Dim result As Object
    Dim tables As Collection
    Dim firstTable As Variant

    Set result = PDF_ReadTextFromPath( _
        ThisWorkbook.Path & "\invoice_valid.pdf", showProgress:=False)

    If result Is Nothing Then Exit Sub

    If Not result("Success") Then
        Debug.Print result("ErrorCode"), result("ErrorMessage")
        Exit Sub
    End If

    Debug.Print result("Text")
    Set tables = result("Tables")

    If tables.Count > 0 Then
        firstTable = tables(1)
        Debug.Print firstTable(1, 1)
    End If
End Sub
```

Press **Ctrl + G** in VBE for the Immediate window. This call returns a dictionary and leaves the workbook and status bar alone. `TableInfo` describes the tables in collection order. `Regions` provides JS-specific layout information such as cell spans and borders. [Complete result contract](docs/API.md)

## Switch between JS and Power Query

The three functions and the common dictionary keys follow PDF Reader PQ 1.00. Remove the installed BAS before importing the other engine's BAS in the same language. Calls such as `PDF_ReadText(path)` and calls that use the common keys carry over. Update module-qualified calls and any `Application.Run` strings that contain the old module name. Extraction order and detected tables can vary with the engine and PDF. [PDF Reader PQ](https://github.com/xxxxShinxxxx/pdf-reader-pq)

## License and file verification

The VBA code is distributed under the [MIT License](LICENSE). PDF.js 6.5.438 and its assets carry the licenses in the [third-party notices](THIRD_PARTY_NOTICES.md). The [build manifest](build_manifest.json) identifies the common source revision and both BAS files. [SHA-256 checksums](SHA256SUMS.txt) identify the files in this package.
