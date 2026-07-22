Sub SplitFileInDesktopFolder()
    Dim desktopPath As String
    Dim fd As FileDialog
    Dim selectedFilePath As String
    Dim targetWB As Workbook
    Dim srcSheet As Worksheet
    Dim parentFolder As String
    Dim splitFolder As String
    Dim headerRange As Range
    Dim lastRow As Long, lastCol As Long
    Dim rowsPerFile As Long
    Dim currentDataRow As Long, fileCount As Long, endRow As Long
    Dim newWB As Workbook
    Dim newFileName As String
    Dim baseFileName As String
    Dim ext As String
    Dim saveFormat As XlFileFormat
    Dim saveExt As String
    Dim fso As Object

    ' ==========================================
    ' 設定項目
    ' ==========================================
    rowsPerFile = 50  ' 1ファイルに含める「データ行数」（ヘッダー1行 + データ50行 = 51行）
    ' ==========================================

    ' デスクトップのパスを取得
    desktopPath = CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\"

    ' 1. ファイル選択ダイアログを表示（デスクトップを初期表示）
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "分割したいExcelまたはCSVファイルを選択してください"
        .InitialFileName = desktopPath
        .Filters.Clear
        .Filters.Add "Excel / CSV ファイル", "*.xlsx; *.xls; *.csv"
        If .Show = -1 Then
            selectedFilePath = .SelectedItems(1)
        Else
            Exit Sub ' キャンセル時は中断
        End If
    End With

    ' 画面更新・警告メッセージの停止（処理の高速化）
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 2. ファイルパスと「分割」フォルダの準備
    Set fso = CreateObject("Scripting.FileSystemObject")
    parentFolder = fso.GetParentFolderName(selectedFilePath) & "\"
    splitFolder = parentFolder & "分割\"
    baseFileName = fso.GetBaseName(selectedFilePath)
    ext = LCase(fso.GetExtensionName(selectedFilePath))

    ' 元ファイルの拡張子に応じて保存形式を自動判定
    If ext = "csv" Then
        saveFormat = xlCSV
        saveExt = ".csv"
    Else
        saveFormat = xlOpenXMLWorkbook
        saveExt = ".xlsx"
    End If

    ' 「分割」フォルダが存在しない場合は自動作成
    If Dir(splitFolder, vbDirectory) = "" Then
        MkDir splitFolder
    End If

    ' 3. 対象ファイルを開く
    Set targetWB = Workbooks.Open(selectedFilePath)
    Set srcSheet = targetWB.Sheets(1)

    ' 最終行・最終列を取得
    lastRow = srcSheet.Cells(srcSheet.Rows.Count, 1).End(xlUp).Row
    lastCol = srcSheet.Cells(1, srcSheet.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        MsgBox "2行目以降にデータが見つかりませんでした。", vbExclamation
        targetWB.Close SaveChanges:=False
        GoTo CleanUp
    End If

    ' ヘッダー（1行目）を取得
    Set headerRange = srcSheet.Range(srcSheet.Cells(1, 1), srcSheet.Cells(1, lastCol))

    currentDataRow = 2
    fileCount = 1

    ' 4. データ分割処理
    Do While currentDataRow <= lastRow
        Set newWB = Workbooks.Add(xlWBATWorksheet)

        ' ヘッダーを新規ブックにコピー
        headerRange.Copy newWB.Sheets(1).Cells(1, 1)

        ' データ（指定行数分）をコピー
        endRow = currentDataRow + rowsPerFile - 1
        If endRow > lastRow Then endRow = lastRow

        srcSheet.Range(srcSheet.Cells(currentDataRow, 1), srcSheet.Cells(endRow, lastCol)).Copy _
            newWB.Sheets(1).Cells(2, 1)

        ' 分割フォルダへ保存（元ファイルと同じ形式: .xlsx または .csv）
        newFileName = splitFolder & baseFileName & "_" & fileCount & saveExt
        newWB.SaveAs fileName:=newFileName, FileFormat:=saveFormat
        newWB.Close SaveChanges:=False

        currentDataRow = endRow + 1
        fileCount = fileCount + 1
    Loop

    ' 元ファイルを閉じる
    targetWB.Close SaveChanges:=False

    MsgBox "分割処理が完了しました！" & vbCrLf & _
           "保存先: " & splitFolder & vbCrLf & _
           "保存形式: " & UCase(ext) & vbCrLf & _
           "作成ファイル数: " & (fileCount - 1) & " 件", vbInformation

CleanUp:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub
