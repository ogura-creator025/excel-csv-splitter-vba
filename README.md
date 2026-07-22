# excel-csv-splitter-vba
# Excel & CSV ファイル分割マクロ (VBA)

デスクトップ上のフォルダにあるExcel(.xlsx/.xls)やCSV(.csv)を、1行目のヘッダーを残したまま**データ50行（全体51行）ごと**に分割して保存するVBAマクロです。

## 特徴
- 元ファイルがExcelの場合は `.xlsx`、CSVの場合は `.csv` で分割出力します。
- 分割されたファイルは、対象ファイルと同じフォルダ内の「分割」フォルダに自動保存されます。
- 元ファイルは書き換えません。

## 使い方
1. Excelを開き、`Alt + F11` でVBE（Visual Basic Editor）を開きます。
2. `SplitFile.bas` をインポートするか、標準モジュールにコードを貼り付けます。
3. マクロ `SplitFileInDesktopFolder` を実行します。
