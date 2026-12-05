# PDF Reader JS

Windows版ExcelのVBAからPDFの本文と表を読み取るライブラリです。PDF.jsと必要な資産をBAS1本に内蔵します。Microsoft EdgeでPDFを解析し、WindowsのUI Automationを通じて結果をVBAへ渡します。

[English](README.md) · [APIリファレンス](docs/API.ja.md) · [対応環境と検証結果](docs/COMPATIBILITY.md)

**バージョン1.00の配布候補です。**

## 導入方法

1. マクロ有効ブック（`.xlsm`）を開きます。業務データを含むブックで試す場合はコピーを使います。
2. GitHub上で[日本語版BAS](import_cp932/modPdfReaderJS_ja.bas)または[英語版BAS](import_ascii/modPdfReaderJS_en.bas)を開き、**Download raw file**で取得します。ZIPにも同じファイルが入っています。
3. **Alt + F11**でVBEを開き、［ファイル］→［ファイルのインポート］でどちらか1本を取り込んで保存します。

日本語版はCP932、英語版はASCIIです。VBE上のモジュール名はいずれも `modPdfReaderJS` です。実行にはWindows版ExcelとMicrosoft Edgeを使い、VBAの標準の参照設定で利用できます。

## PDFを選んでシートに出力する

BASを取り込んだブックの別の標準モジュールに、次のコードを入れて実行します。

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

PDFを1件選びます。ファイルが決まっている場合は `PDF_ReadText` に絶対パスを渡せます。日本語版は「PDF文字」「PDFレイアウト」、英語版は「PDF Text」「PDF Layout」に出力します。生成シートの管理範囲は読取りのたびに更新されるため、手入力や独自の帳票は別のシートに置きます。

## 本文と表をVBAで受け取る

[サンプル請求書](https://github.com/xxxxShinxxxx/pdf-reader-pq/blob/main/examples/fixtures/invoice_valid.pdf)を、保存済みのExcelブックと同じローカルフォルダーに置きます。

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

結果はVBEのイミディエイトウィンドウ（**Ctrl + G**）で確認できます。この呼び出しはデータをDictionaryで返し、ブックやステータスバーを変更しません。表の情報は `TableInfo`、結合セルや罫線などのJS固有の領域情報は `Regions` を参照します。[戻り値の詳細](docs/API.ja.md)

## PQ版と切り替える

公開3関数と共通のDictionaryキーはPDF Reader PQ 1.00と共通です。使用中のBASを取り外し、同じ言語の交換先BASを1本だけ取り込みます。`PDF_ReadText(pdfPath)` のように関数名だけで呼び、共通キーを使う業務マクロはそのまま利用できます。モジュール名を付けた呼び出しや、`Application.Run` の文字列に含まれるモジュール名は交換先に合わせます。抽出順や表の判定は解析エンジンとPDFによって変わります。[PDF Reader PQ](https://github.com/xxxxShinxxxx/pdf-reader-pq)

## ライセンスとバイト照合

VBAコードは[MITライセンス](LICENSE)です。内蔵PDF.js 6.5.438と関連資産には、それぞれ[第三者ライセンス](THIRD_PARTY_NOTICES.md)が適用されます。使用した共通ソースの版とBASの対応は[生成記録](build_manifest.json)、配布ファイルのバイト照合は[SHA-256一覧](SHA256SUMS.txt)で確認できます。
