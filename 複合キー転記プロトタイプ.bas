Option Explicit

'====================================================
' 複合キー(3列)が一致する行同士で、指定列を転記する汎用プロトタイプ
'
' 用語:
'   複数列を組み合わせて一致条件にするものは「複合キー」(composite key)と呼ぶ。
'
' ロジック概要(SQLのJOIN ON 複数条件と同じ考え方):
'   1. ソース側の複合キー(3列を連結)を Dictionary に「キー→行番号」で登録
'   2. 転記先側も同じ規則で複合キーを作り、Dictionaryを引く
'   3. ヒットしたソース行から、指定した列だけ値をコピーする
'====================================================
Sub TranscribeByKey()

    Dim wsSrc As Worksheet, wsDst As Worksheet
    Set wsSrc = ThisWorkbook.Sheets("元データ")     ' ← 実際のシート名に変更
    Set wsDst = ThisWorkbook.Sheets("フォーマット") ' ← 実際のシート名に変更

    ' ===== 設定: 複合キーとなる列(3つ)を、ソース側/転記先側それぞれ指定 =====
    ' 例: ソースのA,B,C列 と 転記先のA,B,C列 が同じ意味の項目(社員番号・日付・部門コード等)
    Dim srcKeyCols As Variant: srcKeyCols = Array("A", "B", "C")
    Dim dstKeyCols As Variant: dstKeyCols = Array("A", "B", "C")

    ' ===== 設定: 転記する列の対応(ソース列 -> 転記先列)。列数・順序は自由に増減可 =====
    Dim srcCopyCols As Variant: srcCopyCols = Array("D", "E", "F")
    Dim dstCopyCols As Variant: dstCopyCols = Array("D", "E", "F")

    Const KEY_DELIM As String = "|"   ' キー結合の区切り文字(値中に絶対出てこない文字を選ぶこと)
    Const HEADER_ROW As Long = 1      ' ヘッダー行番号(データはこの次の行から)

    Dim lastRowSrc As Long, lastRowDst As Long
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, srcKeyCols(0)).End(xlUp).Row
    lastRowDst = wsDst.Cells(wsDst.Rows.Count, dstKeyCols(0)).End(xlUp).Row

    ' ===== 1. ソース側を「複合キー→行番号」の辞書に読み込む =====
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim r As Long, k As Long
    Dim keyValue As String

    For r = HEADER_ROW + 1 To lastRowSrc
        keyValue = BuildKey(wsSrc, r, srcKeyCols, KEY_DELIM)
        If Not dict.Exists(keyValue) Then
            dict.Add keyValue, r
        End If
        ' 同じキーが複数行ある場合は最初の1行のみ採用(要件に応じて配列化してもよい)
    Next r

    ' ===== 2. 転記先側を1行ずつ見て、一致するソース行があれば転記 =====
    Dim matchedCount As Long, notFoundCount As Long
    Dim srcRow As Long

    For r = HEADER_ROW + 1 To lastRowDst
        keyValue = BuildKey(wsDst, r, dstKeyCols, KEY_DELIM)

        If dict.Exists(keyValue) Then
            srcRow = dict(keyValue)

            For k = LBound(srcCopyCols) To UBound(srcCopyCols)
                wsDst.Range(dstCopyCols(k) & r).Value = wsSrc.Range(srcCopyCols(k) & srcRow).Value
            Next k

            matchedCount = matchedCount + 1
        Else
            notFoundCount = notFoundCount + 1
        End If
    Next r

    MsgBox "転記完了" & vbCrLf & _
           "一致: " & matchedCount & "件 / 不一致: " & notFoundCount & "件", vbInformation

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
