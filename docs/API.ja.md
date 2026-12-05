# PDF Reader JS API

Windows版ExcelのVBAマクロから利用します。関数の引数、共通18キー、出力シートの所有範囲はPQ 1.00に準拠します。[English](API.md) · [公開PQ版のAPIリファレンス](https://github.com/xxxxShinxxxx/pdf-reader-pq/blob/main/docs/API.ja.md)

```vb
Public Function PDF_ReadText(Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, Optional ByVal showLayout As Variant) As Boolean
Public Function PDF_ReadTextFromPath(ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object
Public Function PDF_GetLastError() As Object
```

| 関数 | 動作 |
|---|---|
| `PDF_ReadText` | パスを省くとPDFを1件選択します。パスは絶対パスの文字列またはその値を持つ単一セルです。表示指定はBooleanまたはBooleanを持つ単一セルで、省略時はそれぞれTrue。非表示にする側も更新します。完了かつSeverity 0または1でTrueになります。 |
| `PDF_ReadTextFromPath` | 必須のパスからデータを返します。利用者のブックは変更しません。`showProgress:=False` ではステータスバーの表示と値に触れません。 |
| `PDF_GetLastError` | 直近の呼出しで確定した診断をDictionaryで返します。Severityは0が正常、1が警告付き成功、2が失敗、3が復旧要求です。Objectを返す関数はDictionaryの生成に失敗するとNothingを返し得ます。 |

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

Dictionaryはキー名で参照します。`RawRows` はEmptyまたは1始まりの2次元配列で、この版は1列目がページ番号、2列目が抽出した文字列です。`Tables` は1始まりの2次元文字列値のVariant配列を格納するCollection。`TableInfo` は同数・同順で、各辞書がId、Name、RowCount、ColumnCountを持ちます。失敗時の本文は空、ページ数は0、両Collectionは空です。JS固有の領域や結合・罫線は `Regions`、内蔵資産のライセンスは `LicenseText` で利用できます。旧JS開発版で `Tables` の要素を領域辞書として扱っていたコードは `Regions` を参照してください。

シート出力は `ThisWorkbook` に限定します。出力先は日本語版の「PDF文字」「PDFレイアウト」、英語版の「PDF Text」「PDF Layout」です。管理範囲内は毎回更新されます。範囲を広げる先に値・数式がある場合や、同名の利用者シートがある場合は書込みを中止し、診断を返します。縦長・横長を往復しても両範囲の外にある値・式・セル書式・結合は保持されます。行高・列幅はExcelの行・列単位の属性です。JSの内部シートはブックに残したままPQ版へ交換できます。

読取り結果の文字順・表数・ページ数はエンジンによって異なることがあります。JS版は文字情報を含むPDFを対象とし、画像のOCR、パスワード保護PDFの解除には対応していません。エラー時は `ErrorStage`、`Warnings`、`RecoveryRequired`、`RecoveryScope`、`OutputState` を確認してください。`ROLLED_BACK` は旧出力を復元済み、`ROLLBACK_FAILED` は復元を確認できなかった状態です。

`PdfPath` は検証できた範囲のパスを返し、`NativeErrorNumber`、`NativeErrorSource`、`NativeErrorDescription` は取得できた元のエラーを保持します。キー数や列挙順に依存せず、必要なキーを名前で参照してください。
