VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "UserForm1"
   ClientHeight    =   6825
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9225
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


'========================
' 初期化
'========================
Private Sub UserForm_Initialize()

    Me.Width = 500
    Me.Height = 370

    '------------------------
    ' テンプレ選択
    '------------------------
    With cmbTemplate
        .Clear
        .AddItem "STRUDL dat"
        .AddItem "STRUDL dat (Transposed)"
        .ListIndex = 0
    End With

    '------------------------
    ' シート選択（追加部分）
    '------------------------
    Dim ws As Worksheet

    With ComboBox1   ' ← ComboBox名は適宜変更
        .Clear

        For Each ws In ThisWorkbook.Worksheets
            .AddItem ws.Name
        Next ws

        ' 初期値：現在のアクティブシート
        .Value = ActiveSheet.Name
    End With

    '------------------------
    Call RefreshPreview

End Sub


'========================
' 選択に応じた出力取得
'========================
'Private Function GetSelectedContent() As String
'    Select Case cmbTemplate.ListIndex
'        Case 0
'            GetSelectedContent = GenerateCombText
'        Case 1
'            GetSelectedContent = GenerateCombText_Transposed
'        Case Else
'            GetSelectedContent = ""
'    End Select
'End Function

Private Function GetSelectedContent() As String

    Dim ws As Worksheet

    If ComboBox1.Value = "" Then
        GetSelectedContent = ""
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets(ComboBox1.Value)

    Select Case cmbTemplate.ListIndex
        Case 0
            GetSelectedContent = GenerateCombText(ws)
        Case 1
            GetSelectedContent = GenerateCombText_Transposed(ws)
        Case Else
            GetSelectedContent = ""
    End Select

End Function


'========================
' プレビュー更新
'========================
Private Sub RefreshPreview()
    Dim content As String
    content = GetSelectedContent()

    If content = "" Then
        txtPreview.Value = "(データが見つかりません)"
    Else
        txtPreview.Value = content
    End If
End Sub

'========================
' ComboBox変更時
'========================
Private Sub cmbTemplate_Change()
    Call RefreshPreview
End Sub

'========================
' プレビューボタン
'========================
Private Sub btnPreview_Click()
    Call RefreshPreview
End Sub

'========================
' ファイル作成
'========================
Private Sub btnCreate_Click()
    Dim content As String
    content = GetSelectedContent()

    If content = "" Then
        MsgBox "データが見つかりません。Sheet1のデータを確認してください。", vbExclamation
        Exit Sub
    End If

    Call SaveDatFile(content)
End Sub

'========================
' アクティブシートの選択
'========================
Private Sub ComboBox1_Change()
    
    If ComboBox1.Value = "" Then Exit Sub
    ThisWorkbook.Worksheets(ComboBox1.Value).Activate
    Call RefreshPreview

End Sub

'========================
' キャンセル
'========================
Private Sub btnCancel_Click()
    Unload Me
End Sub
