Option Explicit

'====================================================
' 設定値(セル位置・シート名・色)をここでまとめて管理
'====================================================
Private Const CHECK_SHEET_NAME As String = "転記チェック"

Private Const FORMAT_LABEL_CELL As String = "E3"   ' 「フォーマットシート」ラベル
Private Const FORMAT_CELL As String = "F3"          ' 転記先(フォーマット)シート名 プルダウン
Private Const DATA_LABEL_CELL As String = "E4"      ' 「データシート」ラベル
Private Const DATA_CELL As String = "F4"            ' 転記元(データ)シート名 プルダウン

Private Const BTN_CHECK_NAME As String = "btnRunCheck"
Private Const BTN_CHECK_CAPTION As String = "転記チェック実行"
Private Const BTN_CHECK_ANCHOR As String = "B2"

' ===== 複合キーとなる列(3つ)。ソース側/転記先側それぞれ指定 =====
Private Const HEADER_ROW As Long = 1
Private Const KEY_DELIM As String = "|"

' ===== 着色に使う色 =====
Private Const COLOR_MATCHED As Long = 12648384   ' 薄緑 RGB(198,239,206)
Private Const COLOR_NOTFOUND As Long = 13551615  ' 薄赤 RGB(255,199,206)


'====================================================
' 管理シート(転記チェック)を新規作成する
' ・フォーマットシート/データシートのプルダウンを設置
' ・「転記チェック実行」ボタンを設置
'====================================================
Sub CreateCheckSheet()

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CHECK_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = CHECK_SHEET_NAME
    End If

    With ws
        .Range(FORMAT_LABEL_CELL).Value = "フォーマットシート"
        .Range(DATA_LABEL_CELL).Value = "データシート"
        .Range(FORMAT_LABEL_CELL & ":" & DATA_LABEL_CELL).Font.Bold = True
        .Columns("E:F").AutoFit
    End With

    RefreshSheetDropdowns ws

    AddButton ws, BTN_CHECK_NAME, BTN_CHECK_CAPTION, BTN_CHECK_ANCHOR, "RunTranscribeCheck"

    MsgBox "「" & CHECK_SHEET_NAME & "」シートを作成しました。", vbInformation

End Sub

'----------------------------------------------------
' FORMAT_CELL / DATA_CELL のプルダウン選択肢を、
' 現在ブック内のシート名一覧(自シートを除く)で更新する
'----------------------------------------------------
Sub RefreshSheetDropdowns(ws As Worksheet)

    Dim s As Worksheet
    Dim sheetNames As String

    For Each s In ThisWorkbook.Worksheets
        If s.Name <> ws.Name Then
            If sheetNames = "" Then
                sheetNames = s.Name
            Else
                sheetNames = sheetNames & "," & s.Name
            End If
        End If
    Next s

    Dim c As Range
    For Each c In Array(ws.Range(FORMAT_CELL), ws.Range(DATA_CELL))
        With c.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=sheetNames
            .IgnoreBlank = True
            .InCellDropdown = True
        End With
    Next c

End Sub

'----------------------------------------------------
' フォーム用ボタンを配置する共通処理(同名ボタンは削除してから再設置)
'----------------------------------------------------
Private Sub AddButton(ws As Worksheet, btnName As String, caption As String, anchorCell As String, macroName As String)

    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Type = msoFormControl Then
            If shp.Name = btnName Then shp.Delete
        End If
    Next shp

    Dim btn As Button
    Set btn = ws.Buttons.Add(ws.Range(anchorCell).Left, ws.Range(anchorCell).Top, 140, 30)
    With btn
        .Name = btnName
        .Caption = caption
        .OnAction = macroName
    End With

End Sub


'====================================================
' 「転記チェック実行」ボタンの処理
' ・FORMAT_CELL / DATA_CELL で選択されたシートを取得
' ・複合キーで一致した行を転記し、転記先セルを着色
' ・キーが見つからなかった行は別の色で着色
'====================================================
Sub RunTranscribeCheck()

    Dim wsCtrl As Worksheet
    Set wsCtrl = ThisWorkbook.Sheets(CHECK_SHEET_NAME)

    Dim formatName As String, dataName As String
    formatName = Trim(wsCtrl.Range(FORMAT_CELL).Value)
    dataName = Trim(wsCtrl.Range(DATA_CELL).Value)

    If formatName = "" Or dataName = "" Then
        MsgBox "「フォーマットシート」と「データシート」を両方選択してください。", vbExclamation
        Exit Sub
    End If
    If formatName = dataName Then
        MsgBox "フォーマットシートとデータシートに同じシートは選択できません。", vbExclamation
        Exit Sub
    End If

    Dim wsDst As Worksheet, wsSrc As Worksheet
    Set wsDst = ThisWorkbook.Sheets(formatName)  ' 転記先
    Set wsSrc = ThisWorkbook.Sheets(dataName)    ' 転記元

    ' ===== ここを実データのレイアウトに合わせて調整 =====
    Dim srcKeyCols As Variant: srcKeyCols = Array("A", "B", "C")
    Dim dstKeyCols As Variant: dstKeyCols = Array("A", "B", "C")
    Dim srcCopyCols As Variant: srcCopyCols = Array("D", "E", "F")
    Dim dstCopyCols As Variant: dstCopyCols = Array("D", "E", "F")
    ' ===================================================

    Dim lastRowSrc As Long, lastRowDst As Long
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, srcKeyCols(0)).End(xlUp).Row
    lastRowDst = wsDst.Cells(wsDst.Rows.Count, dstKeyCols(0)).End(xlUp).Row

    ' 前回の着色をリセット(転記先のキー列+転記列のみ)
    ResetColors wsDst, HEADER_ROW + 1, lastRowDst, dstKeyCols, dstCopyCols

    ' ソース側を「複合キー→行番号」の辞書に読み込む
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim r As Long, k As Long, keyValue As String
    For r = HEADER_ROW + 1 To lastRowSrc
        keyValue = BuildKey(wsSrc, r, srcKeyCols, KEY_DELIM)
        If Not dict.Exists(keyValue) Then dict.Add keyValue, r
    Next r

    Dim matchedCount As Long, notFoundCount As Long
    Dim srcRow As Long

    For r = HEADER_ROW + 1 To lastRowDst
        keyValue = BuildKey(wsDst, r, dstKeyCols, KEY_DELIM)

        If dict.Exists(keyValue) Then
            srcRow = dict(keyValue)

            For k = LBound(srcCopyCols) To UBound(srcCopyCols)
                wsDst.Range(dstCopyCols(k) & r).Value = wsSrc.Range(srcCopyCols(k) & srcRow).Value
                wsDst.Range(dstCopyCols(k) & r).Interior.Color = COLOR_MATCHED
            Next k

            matchedCount = matchedCount + 1
        Else
            ' 見つからなかった行は、キー列を赤で着色して目視確認できるようにする
            For k = LBound(dstKeyCols) To UBound(dstKeyCols)
                wsDst.Range(dstKeyCols(k) & r).Interior.Color = COLOR_NOTFOUND
            Next k
            notFoundCount = notFoundCount + 1
        End If
    Next r

    MsgBox "転記チェック完了" & vbCrLf & _
           "一致(緑): " & matchedCount & "件" & vbCrLf & _
           "不一致(赤): " & notFoundCount & "件", vbInformation

End Sub

'----------------------------------------------------
' 指定範囲のキー列・転記列の塗りつぶしをリセットする
'----------------------------------------------------
Private Sub ResetColors(ws As Worksheet, firstRow As Long, lastRow As Long, keyCols As Variant, copyCols As Variant)

    Dim r As Long, k As Long

    For r = firstRow To lastRow
        For k = LBound(keyCols) To UBound(keyCols)
            ws.Range(keyCols(k) & r).Interior.ColorIndex = xlColorIndexNone
        Next k
        For k = LBound(copyCols) To UBound(copyCols)
            ws.Range(copyCols(k) & r).Interior.ColorIndex = xlColorIndexNone
        Next k
    Next r

End Sub

'----------------------------------------------------
' 指定した複数列の値を区切り文字でつなげて「複合キー」文字列を作る
'----------------------------------------------------
Private Function BuildKey(ws As Worksheet, r As Long, keyCols As Variant, delim As String) As String

    Dim i As Long
    Dim parts() As String
    ReDim parts(LBound(keyCols) To UBound(keyCols))

    For i = LBound(keyCols) To UBound(keyCols)
        parts(i) = Trim(CStr(ws.Range(keyCols(i) & r).Value))
    Next i

    BuildKey = Join(parts, delim)

End Function
