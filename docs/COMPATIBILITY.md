# 対応環境 / Compatibility

## 日本語

Windows版ExcelとMicrosoft Edgeを使用します。テキスト層があり、パスワード保護のないPDFを対象にしています。帳票の表構造や文字順はPDFの作りと解析エンジンに依存します。

| 検証対象 | 確認範囲 |
|---|---|
| Excel 2024 16.0.20625.20174、32ビット・64ビット | 日本語版・英語版で、同じブックと業務マクロを使うPQ→JS→PQ→JSの往復交換、実コンパイル、シート出力、保存と再読込み |
| 同上、JS版単独 | 新規ブックの初回保存、別のExcelでの編集・上書き、さらに別のExcelでの再読込みを日英で確認 |
| Edge 134.0.3124.93、32ビットExcel | Edgeの選択だけを固定版に向けた試験用BASで日英各24/24。結合セルを含む出力、画像のみ・破損PDFの拒否、保存操作を含む |

以前の不具合発生環境であるExcel 16.0.17932.20360（32ビット）での実機確認は残っています。

## English

The module uses Microsoft Edge and Windows desktop Excel. Use a PDF with a text layer that can be opened without a password. Reading order and detected tables depend on the PDF and the selected engine.

| Tested environment | Verified behavior |
|---|---|
| Excel 2024 16.0.20625.20174, 32-bit and 64-bit | Same-workbook PQ → JS → PQ → JS swaps, VBA compilation, worksheet output, save and reopen in Japanese and English |
| Same builds, JS module alone | First save in a fresh workbook, edit and overwrite in a second Excel process, and readback in a third process in both languages |
| Edge 134.0.3124.93 with 32-bit Excel | 24/24 cases per language using test-only BAS files with pinned Edge selection. The checks included merged output, rejection of image-only and damaged PDFs, and workbook saving |

Excel 16.0.17932.20360 (32-bit) remains outside the verified matrix.
