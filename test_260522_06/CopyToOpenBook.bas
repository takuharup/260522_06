Attribute VB_Name = "CopyToOpenBook"

Option Explicit

Public Sub CopyRangeToMatrix_Block2()

    Dim destSheet As Worksheet
'    Set destSheet = ThisWorkbook.Worksheets("Paste_result")
'    ' ← 固定シート名
'
'    ' 毎回上書きするなら一度クリア
'    destSheet.Cells.Clear

    On Error Resume Next
    Set destSheet = ThisWorkbook.Worksheets("Paste_result")
    On Error GoTo 0
    
    If destSheet Is Nothing Then
        Set destSheet = ThisWorkbook.Worksheets.Add
        destSheet.Name = "Paste_result"
    End If

    ' === ファイル選択 ===
    Dim srcPath As Variant
    srcPath = Application.GetOpenFilename( _
        FileFilter:="Excel (*.xlsx;*.xlsm;*.xls), *.xlsx;*.xlsm;*.xls")
    If srcPath = False Then Exit Sub

    Dim srcWB As Workbook
    Set srcWB = Workbooks.Open(CStr(srcPath))

    ' === 範囲選択 ===
    Dim rngRow As Range  ' 上（複数行）
    Dim rngCol As Range  ' 左（複数列）
    Dim rngVal As Range  ' 中身

    On Error GoTo CancelDrag

    Set rngRow = Application.InputBox("行タイトル（上側ブロック）", Type:=8)
    Set rngCol = Application.InputBox("列タイトル（左側ブロック）", Type:=8)
    Set rngVal = Application.InputBox("中身", Type:=8)

    On Error GoTo 0

    Dim startCell As Range
    Set startCell = destSheet.Range("A1")

    Dim rowH As Long  ' 行タイトルの高さ
    Dim colW As Long  ' 列タイトルの幅

    rowH = rngRow.Rows.Count
    colW = rngCol.Columns.Count

    Dim r As Long, c As Long

    ' =========================
    ' ? 行タイトル（右に配置）
    ' → 列タイトルの幅分シフト
    ' =========================
    startCell.Offset(0, colW).Resize(rowH, rngRow.Columns.Count).Value = rngRow.Value

    ' =========================
    ' ? 列タイトル（下に配置）
    ' → 行タイトルの高さ分シフト
    ' =========================
    startCell.Offset(rowH, 0).Resize(rngCol.Rows.Count, colW).Value = rngCol.Value

    ' =========================
    ' ? 中身（交差位置）
    ' =========================
    For r = 1 To rngVal.Rows.Count
        For c = 1 To rngVal.Columns.Count
            startCell.Offset(rowH + r, colW + c).Value = rngVal.Cells(r, c).Value
        Next c
    Next r

    srcWB.Close False

    MsgBox "配置完了", vbInformation
    Exit Sub

CancelDrag:
    On Error GoTo 0
    srcWB.Close False

End Sub


'Option Explicit

Public Sub SplitTable_AutoRange_OnePopup()

    Dim ws As Worksheet
    Set ws = ActiveSheet

    ' --- STEP0: 1回だけ N を聞く（上見出し行数=左ID列数=分割数） ---
    Dim n As Long
    n = AskLong("N を入力（上見出し行数＝左ID列数＝分割シート数）", 3)
    If n <= 0 Then Exit Sub

    Dim topRows As Long, leftCols As Long, levelCount As Long
    topRows = n
    leftCols = n
    levelCount = n

    ' --- STEP1: 全体ブロックを自動決定（CurrentRegion優先→ダメなら外接矩形） ---
    Dim whole As Range
    Set whole = GetWholeBlock(ws)

    If whole Is Nothing Then
        MsgBox "データ範囲を自動検出できませんでした（値セルが見つからない等）。", vbExclamation
        Exit Sub
    End If

    If whole.Rows.Count <= topRows Or whole.Columns.Count <= leftCols Then
        MsgBox "自動検出した範囲が小さすぎます。" & vbCrLf & _
               "（上見出し=" & topRows & "行 / 左ID=" & leftCols & "列 を含む必要があります）", vbExclamation
        Exit Sub
    End If

    ' --- 領域分割 ---
    Dim headerTop As Range, headerLeft As Range, values As Range
    Set headerTop = whole.Offset(0, leftCols).Resize(topRows, whole.Columns.Count - leftCols)
    Set headerLeft = whole.Offset(topRows, 0).Resize(whole.Rows.Count - topRows, leftCols)
    Set values = whole.Offset(topRows, leftCols).Resize(whole.Rows.Count - topRows, whole.Columns.Count - leftCols)

    ' --- 出力 ---
    Dim lv As Long
    For lv = 1 To levelCount

        Dim hdrRow As Range, hdrCol As Range
        ' レベル1＝上見出しの最下段、左IDの最右列（中身に最も近い）
        Set hdrRow = headerTop.Rows(topRows - lv + 1)
        Set hdrCol = headerLeft.Columns(leftCols - lv + 1)

        ' 採用する列（ヘッダ行が空でない列だけ）
        Dim colIdx() As Long, colN As Long
        colN = GetNonEmptyIndicesRow(hdrRow, colIdx)
        If colN = 0 Then GoTo NextLevel

        ' 採用する行（左ID列が空でない行だけ）
        Dim rowIdx() As Long, rowN As Long
        rowN = GetNonEmptyIndicesCol(hdrCol, rowIdx)
        If rowN = 0 Then GoTo NextLevel

        Dim wsOut As Worksheet
        Set wsOut = AddNewSheetWithUniqueName(ThisWorkbook, "Split_Lv" & lv)

        ' ヘッダ
        wsOut.Cells(1, 1).Value = ""
        Dim i As Long, j As Long
        For j = 1 To colN
            wsOut.Cells(1, 1 + j).Value = hdrRow.Cells(1, colIdx(j)).Value
        Next j

        ' 左ID
        For i = 1 To rowN
            wsOut.Cells(1 + i, 1).Value = hdrCol.Cells(rowIdx(i), 1).Value
        Next i

        ' 中身
        For i = 1 To rowN
            For j = 1 To colN
                wsOut.Cells(1 + i, 1 + j).Value = values.Cells(rowIdx(i), colIdx(j)).Value
            Next j
        Next i

        wsOut.Columns.AutoFit

NextLevel:
    Next lv

    MsgBox "分解が完了しました。（N=" & n & " / 範囲は自動検出）", vbInformation

End Sub


'========================
' 自動範囲検出
'========================
Private Function GetWholeBlock(ByVal ws As Worksheet) As Range

    ' ① 可能なら CurrentRegion を優先（表内セルを選択して実行すると強い）
    On Error Resume Next
    If Not IsEmpty(ActiveCell.Value) Then
        Dim cr As Range
        Set cr = ActiveCell.CurrentRegion
        If Not cr Is Nothing Then
            Set GetWholeBlock = cr
            Exit Function
        End If
    End If
    On Error GoTo 0

    ' ② フォールバック：シート内の「値がある最初～最後」を Find で拾って外接矩形
    Dim firstCell As Range, lastCell As Range
    Set firstCell = ws.Cells.Find(What:="*", LookIn:=xlValues, LookAt:=xlPart, _
                                  SearchOrder:=xlByRows, SearchDirection:=xlNext)
    If firstCell Is Nothing Then Exit Function

    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlValues, LookAt:=xlPart, _
                                 SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then Exit Function

    Dim firstColCell As Range, lastColCell As Range
    Set firstColCell = ws.Cells.Find(What:="*", LookIn:=xlValues, LookAt:=xlPart, _
                                     SearchOrder:=xlByColumns, SearchDirection:=xlNext)
    Set lastColCell = ws.Cells.Find(What:="*", LookIn:=xlValues, LookAt:=xlPart, _
                                    SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)

    Dim minRow As Long, maxRow As Long, minCol As Long, maxCol As Long
    minRow = firstCell.Row
    maxRow = lastCell.Row
    minCol = firstColCell.Column
    maxCol = lastColCell.Column

    Set GetWholeBlock = ws.Range(ws.Cells(minRow, minCol), ws.Cells(maxRow, maxCol))

End Function


'========================
' 入力・補助
'========================
Private Function AskLong(ByVal prompt As String, ByVal defaultValue As Long) As Long
    Dim v As Variant
    v = Application.InputBox(prompt, "入力", defaultValue, Type:=1)
    If v = False Then
        AskLong = 0
    Else
        AskLong = CLng(v)
    End If
End Function

' 行（1×N）のうち「空じゃない列番号」を配列で返す
Private Function GetNonEmptyIndicesRow(ByVal r As Range, ByRef idx() As Long) As Long
    Dim c As Long, n As Long
    n = 0
    ReDim idx(1 To r.Columns.Count)
    For c = 1 To r.Columns.Count
        If Len(Trim(CStr(r.Cells(1, c).Value))) > 0 Then
            n = n + 1
            idx(n) = c
        End If
    Next c
    If n = 0 Then
        GetNonEmptyIndicesRow = 0
    Else
        ReDim Preserve idx(1 To n)
        GetNonEmptyIndicesRow = n
    End If
End Function

' 列（N×1）のうち「空じゃない行番号」を配列で返す
Private Function GetNonEmptyIndicesCol(ByVal cRange As Range, ByRef idx() As Long) As Long
    Dim r As Long, n As Long
    n = 0
    ReDim idx(1 To cRange.Rows.Count)
    For r = 1 To cRange.Rows.Count
        If Len(Trim(CStr(cRange.Cells(r, 1).Value))) > 0 Then
            n = n + 1
            idx(n) = r
        End If
    Next r
    If n = 0 Then
        GetNonEmptyIndicesCol = 0
    Else
        ReDim Preserve idx(1 To n)
        GetNonEmptyIndicesCol = n
    End If
End Function

' シート名が被ったら _2, _3… を付ける
Private Function AddNewSheetWithUniqueName(ByVal wb As Workbook, ByVal baseName As String) As Worksheet
    Dim nameTry As String: nameTry = baseName
    Dim i As Long: i = 1
    Do While SheetExists(wb, nameTry)
        i = i + 1
        nameTry = baseName & "_" & i
    Loop
    Set AddNewSheetWithUniqueName = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    AddNewSheetWithUniqueName.Name = nameTry
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim t As Worksheet
    On Error Resume Next
    Set t = wb.Worksheets(sheetName)
    SheetExists = Not t Is Nothing
    On Error GoTo 0
End Function




