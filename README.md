# excel-csv-splitter-vba
# Excel & CSV ファイル分割マクロ (VBA)

### `SplitFile.bas`（Excel/CSV ファイル分割マクロ）
デスクトップ上のフォルダ内にあるファイルを選択し、ヘッダー（1行目）を保持したまま50行ごと（全51行/ファイル）に分割保存するマクロです。

### ✨ 特徴
- 形式自動判別: 元ファイルがExcel（`.xlsx`）ならExcel、CSV（`.csv`）ならCSVで出力
- 自動フォルダ作成: 対象ファイルと同じ場所に「分割」フォルダを自動作成して格納

## 使い方
1. Excelを開き、`Alt + F11` でVBE（Visual Basic Editor）を開きます。
2. `SplitFile.bas` をインポートするか、標準モジュールにコードを貼り付けます。
3. マクロ `SplitFileInDesktopFolder` を実行します。

## 💻 動作環境
- Microsoft Excel (VBA)
- Office 2016 以降（それ以前のバージョンでも動作可能）
