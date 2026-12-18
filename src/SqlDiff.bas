'===============================================================================
'  SqlDiff : 2つのSQLファイル（.sql）を比較して差分シートを作成する
'
'  使い方（詳細は README.md）
'    1. 空のブック（.xlsm）の標準モジュールに、このファイルの内容をすべて貼り付ける
'    2. マクロ「SqlDiff_Setup」を実行 → 「設定」シートが作成される
'    3. 「設定」シートの C3 に修正前SQL、C4 に修正後SQL のフルパスを書く
'    4. マクロ「SqlDiff_Run」を実行 → 「差分結果」シートに結果が出る
'
'  結果シート：A列=修正前 / B列=判定 / C列=修正後 / D列=備考
'    T=一致  E=変更(緑)  D=削除(青)  A=追加(橙)  コメント行は文字を緑色
'===============================================================================
Option Explicit

Private Const SH_SETTING As String = "設定"
Private Const SH_RESULT  As String = "差分結果"
Private Const MAX_DP_CELLS As Double = 40000000#   'LCS表の上限（超えたら行位置どうしで比較）

'設定シートのセル位置
Private Const CELL_PATH_BEFORE As String = "C3"
Private Const CELL_PATH_AFTER  As String = "C4"
Private Const CELL_OPT_CASE    As String = "C7"     '大文字・小文字を区別する（TRUE/FALSE）
Private Const CELL_OPT_TRIM    As String = "C8"     '文頭・文末のスペースを無視する（TRUE/FALSE）
Private Const CELL_OPT_TAB     As String = "C9"     'タブを置き換える半角スペース数（0=置き換えない）
Private Const CELL_OPT_COMMENT As String = "C10"    'コメント行を緑色にする（TRUE/FALSE）
Private Const CELL_RESULT      As String = "C13"    '前回の実行結果

'===============================================================================
'  マクロ1：設定シートを作る（最初に1回だけ実行）
'===============================================================================
Public Sub SqlDiff_Setup()
    Dim ws As Worksheet

    If SheetExists(SH_SETTING) Then
        If MsgBox("「" & SH_SETTING & "」シートは既にあります。" & vbLf & _
                  "入力済みのパスと設定値を残したまま、見出しと書式だけ整えますか？", _
                  vbOKCancel + vbQuestion, "SqlDiff") <> vbOK Then Exit Sub
        Set ws = ThisWorkbook.Worksheets(SH_SETTING)
    Else
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = SH_SETTING
        ws.Range(CELL_OPT_CASE).Value = False
        ws.Range(CELL_OPT_TRIM).Value = False
        ws.Range(CELL_OPT_TAB).Value = 4
        ws.Range(CELL_OPT_COMMENT).Value = True
    End If

    With ws
        .Cells.Font.Name = "Meiryo UI"
        .Cells.Font.Size = 10
        .Columns("A").ColumnWidth = 2
        .Columns("B").ColumnWidth = 30
        .Columns("C").ColumnWidth = 100
        .Range("B1").Value = "SQL差分チェック"
        .Range("B1").Font.Size = 14
        .Range("B1").Font.Bold = True

        .Range("B2").Value = "比較するファイル（フルパスを入力。前後の "" は自動で除去）"
        .Range("B3").Value = "修正前SQLのパス"
        .Range("B4").Value = "修正後SQLのパス"
        .Range("C3:C4").NumberFormat = "@"

        .Range("B6").Value = "設定"
        .Range("B7").Value = "大文字・小文字を区別する"
        .Range("B8").Value = "文頭・文末のスペースを無視する"
        .Range("B9").Value = "タブ → 半角スペース数（0=置換なし）"
        .Range("B10").Value = "コメント行を緑色にする"

        .Range("B12").Value = "実行結果"
        .Range("B13").Value = "前回の実行"

        .Range("B2,B6,B12").Font.Bold = True
        .Range("C3:C4,C7:C10").Interior.Color = RGB(255, 242, 204)
        With .Range("B3:C4,B7:C10,B13:C13").Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(128, 128, 128)
        End With
        .Range("C7:C10").HorizontalAlignment = xlLeft
        .Range("C13").WrapText = True
    End With
    ws.Activate
    ws.Range(CELL_PATH_BEFORE).Select
    MsgBox "「" & SH_SETTING & "」シートを用意しました。" & vbLf & _
           "C3・C4 にSQLファイルのフルパスを入力してから、マクロ「SqlDiff_Run」を実行してください。", _
           vbInformation, "SqlDiff"
End Sub

'===============================================================================
'  マクロ2：比較を実行する
'===============================================================================
Public Sub SqlDiff_Run()
    Dim msg As String
    msg = SqlDiffCore(False)
End Sub

'  silent=True のときはメッセージを出さず、結果文字列を返す
Public Function SqlDiffCore(ByVal silent As Boolean) As String
    Dim ws As Worksheet, fso As Object, pB As String, pA As String, chk As String
    Dim caseSens As Boolean, trimSp As Boolean, tabSp As Long, cmtColor As Boolean
    Dim linesB() As String, linesA() As String, nB As Long, nA As Long
    Dim cmtB() As Boolean, cmtA() As Boolean
    Dim flg() As String, iB() As Long, iA() As Long, cnt As Long
    Dim r As Long, nDiffB As Long, nDiffA As Long, msg As String

    If Not SheetExists(SH_SETTING) Then
        msg = "「" & SH_SETTING & "」シートがありません。先にマクロ「SqlDiff_Setup」を実行してください。"
        If Not silent Then MsgBox msg, vbExclamation, "SqlDiff"
        SqlDiffCore = "NG:" & msg
        Exit Function
    End If
    Set ws = ThisWorkbook.Worksheets(SH_SETTING)
    Set fso = CreateObject("Scripting.FileSystemObject")

    pB = CleanPath(CStr(ws.Range(CELL_PATH_BEFORE).Value))
    pA = CleanPath(CStr(ws.Range(CELL_PATH_AFTER).Value))
    caseSens = CBoolSafe(ws.Range(CELL_OPT_CASE).Value, False)
    trimSp = CBoolSafe(ws.Range(CELL_OPT_TRIM).Value, False)
    cmtColor = CBoolSafe(ws.Range(CELL_OPT_COMMENT).Value, True)
    If IsNumeric(ws.Range(CELL_OPT_TAB).Value) And Len(CStr(ws.Range(CELL_OPT_TAB).Value)) > 0 Then
        tabSp = CLng(ws.Range(CELL_OPT_TAB).Value)
    End If
    If tabSp < 0 Then tabSp = 0

    '入力チェック
    If pB = "" Or pA = "" Then
        chk = "修正前（C3）と修正後（C4）のパスを入力してください。"
    ElseIf LCase$(fso.GetExtensionName(pB)) <> "sql" Or LCase$(fso.GetExtensionName(pA)) <> "sql" Then
        chk = "SQLファイル（.sql）を指定してください。"
    ElseIf Not fso.FileExists(pB) Then
        chk = "修正前ファイルが見つかりません。" & vbLf & pB
    ElseIf Not fso.FileExists(pA) Then
        chk = "修正後ファイルが見つかりません。" & vbLf & pA
    ElseIf LCase$(pB) = LCase$(pA) Then
        chk = "修正前と修正後に同じファイルが指定されています。"
    End If
    If chk <> "" Then
        If Not silent Then MsgBox chk, vbExclamation, "SqlDiff"
        SqlDiffCore = "NG:" & chk
        Exit Function
    End If

    Application.ScreenUpdating = False
    On Error GoTo EH

    '読込 → コメント判定 → 差分計算
    nB = LoadLines(pB, tabSp, linesB)
    nA = LoadLines(pA, tabSp, linesA)
    MarkComments linesB, nB, cmtB
    MarkComments linesA, nA, cmtA
    BuildDiff linesB, nB, linesA, nA, caseSens, trimSp, flg, iB, iA, cnt

    For r = 1 To cnt
        Select Case flg(r)
            Case "D": nDiffB = nDiffB + 1
            Case "A": nDiffA = nDiffA + 1
            Case "E": nDiffB = nDiffB + 1: nDiffA = nDiffA + 1
        End Select
    Next

    WriteResult fso.GetFileName(pB), fso.GetFileName(pA), linesB, linesA, cmtB, cmtA, _
                flg, iB, iA, cnt, (nDiffB + nDiffA > 0), cmtColor

    msg = "比較完了（" & Format$(Now, "yyyy/mm/dd hh:nn") & "）" & vbLf & _
          "修正前：" & fso.GetFileName(pB) & "（" & nB & " 行）" & vbLf & _
          "修正後：" & fso.GetFileName(pA) & "（" & nA & " 行）" & vbLf & _
          IIf(nDiffB + nDiffA = 0, "差分はありません。", _
              "差分行数：修正前 " & nDiffB & " 行／修正後 " & nDiffA & " 行")
    ws.Range(CELL_RESULT).Value = msg

    Application.ScreenUpdating = True
    If Not silent Then MsgBox msg, vbInformation, "SqlDiff"
    SqlDiffCore = "OK:" & msg
    Exit Function

EH:
    msg = "エラーが発生しました。" & vbLf & Err.Description
    Application.ScreenUpdating = True
    If Not silent Then MsgBox msg, vbCritical, "SqlDiff"
    SqlDiffCore = "NG:" & msg
End Function

'===============================================================================
'  結果シートの出力
'===============================================================================
Private Sub WriteResult(ByVal nameB As String, ByVal nameA As String, linesB() As String, linesA() As String, _
                        cmtB() As Boolean, cmtA() As Boolean, flg() As String, iB() As Long, iA() As Long, _
                        ByVal cnt As Long, ByVal hasDiff As Boolean, ByVal cmtColor As Boolean)
    Dim sh As Worksheet, arr() As Variant, r As Long, s As Long, f As String, clr As Long

    '前回の結果シートを削除して作り直す
    If SheetExists(SH_RESULT) Then
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(SH_RESULT).Delete
        Application.DisplayAlerts = True
    End If
    Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    sh.Name = SH_RESULT

    With sh.Cells
        .Font.Name = "ＭＳ ゴシック"
        .Font.Size = 9
        .VerticalAlignment = xlTop
    End With
    sh.Columns("A").ColumnWidth = 80
    sh.Columns("B").ColumnWidth = 3
    sh.Columns("C").ColumnWidth = 80
    sh.Columns("D").ColumnWidth = 24
    sh.Columns("A").WrapText = True
    sh.Columns("C").WrapText = True
    sh.Columns("A").NumberFormat = "@"
    sh.Columns("C").NumberFormat = "@"
    sh.Columns("B").HorizontalAlignment = xlCenter

    sh.Range("A1").Value = nameB & vbLf & "修正前データ"
    sh.Range("C1").Value = nameA & vbLf & "修正後データ"
    sh.Range("D1").Value = "備考"
    With sh.Range("A1:D1")
        .Interior.Color = RGB(169, 208, 142)
        .Font.Bold = True
        .Font.Size = 11
        .VerticalAlignment = xlBottom
        .WrapText = True
    End With
    sh.Rows(1).RowHeight = 30

    If cnt > 0 Then
        ReDim arr(1 To cnt, 1 To 3)
        For r = 1 To cnt
            If iB(r) > 0 Then arr(r, 1) = CellText(linesB(iB(r)))
            arr(r, 2) = flg(r)
            If iA(r) > 0 Then arr(r, 3) = CellText(linesA(iA(r)))
        Next
        sh.Range("A2").Resize(cnt, 3).Value = arr

        '差分の色付け（同じ判定が続く範囲ごとにまとめて塗る）
        r = 1
        Do While r <= cnt
            s = r: f = flg(r)
            Do While r < cnt
                If flg(r + 1) <> f Then Exit Do
                r = r + 1
            Loop
            clr = -1
            Select Case f
                Case "E": clr = RGB(198, 239, 206)
                Case "D": clr = RGB(180, 198, 231)
                Case "A": clr = RGB(252, 213, 180)
            End Select
            If clr <> -1 Then sh.Range(sh.Cells(s + 1, 1), sh.Cells(r + 1, 3)).Interior.Color = clr
            r = r + 1
        Loop

        If cmtColor Then
            ColorComments sh, 1, cmtB, iB, cnt
            ColorComments sh, 3, cmtA, iA, cnt
        End If
        sh.Rows("2:" & cnt + 1).AutoFit
    End If

    With sh.Range("A1:C" & cnt + 1)
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Color = RGB(128, 128, 128)
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Color = RGB(128, 128, 128)
    End With
    sh.Range("A1:D" & cnt + 1).AutoFilter
    If Not hasDiff Then sh.Range("D2").Value = "差分なし"
    If hasDiff Then sh.Tab.Color = RGB(255, 99, 99)

    sh.Activate
    ActiveWindow.FreezePanes = False
    sh.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.ScrollRow = 1
End Sub

Private Sub ColorComments(ByVal sh As Worksheet, ByVal col As Long, cm() As Boolean, idx() As Long, ByVal cnt As Long)
    Dim r As Long, s As Long
    r = 1
    Do While r <= cnt
        If IsCmtRow(cm, idx, r) Then
            s = r
            Do While r < cnt
                If Not IsCmtRow(cm, idx, r + 1) Then Exit Do
                r = r + 1
            Loop
            sh.Range(sh.Cells(s + 1, col), sh.Cells(r + 1, col)).Font.Color = RGB(0, 128, 0)
        End If
        r = r + 1
    Loop
End Sub

Private Function IsCmtRow(cm() As Boolean, idx() As Long, ByVal r As Long) As Boolean
    If idx(r) > 0 Then IsCmtRow = cm(idx(r))
End Function

Private Function CellText(ByVal s As String) As String
    '先頭の ' や = がそのまま表示されるよう、先頭に ' を付けて文字列として書き込む
    If Len(s) > 0 Then CellText = "'" & Left$(s, 32000)
End Function

'===============================================================================
'  ファイル読込（UTF-8 / Shift-JIS を自動判定）
'===============================================================================
Private Function LoadLines(ByVal fp As String, ByVal tabSp As Long, ByRef arr() As String) As Long
    Dim n As Long, i As Long
    n = SplitLines(ReadTextFile(fp), arr)
    If tabSp > 0 Then
        For i = 1 To n
            arr(i) = Replace(arr(i), vbTab, Space$(tabSp))
        Next
    End If
    LoadLines = n
End Function

Private Function ReadTextFile(ByVal fp As String) As String
    Dim st As Object, b() As Byte, cs As String, s As String

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1     'バイナリ
    st.Open
    st.LoadFromFile fp
    If st.Size = 0 Then
        st.Close
        Exit Function
    End If
    b = st.Read
    st.Close

    cs = DetectCharset(b)
    If cs = "unicode" Then Err.Raise vbObjectError + 601, , "UTF-16形式のファイルには対応していません。" & vbLf & fp

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2     'テキスト
    st.Charset = cs
    st.Open
    st.LoadFromFile fp
    s = st.ReadText(-1)
    st.Close
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)    'BOMを除去
    End If
    ReadTextFile = s
End Function

Private Function DetectCharset(b() As Byte) As String
    Dim n As Long, i As Long, j As Long, c As Long, need As Long, hasHigh As Boolean

    n = UBound(b) - LBound(b) + 1
    If n >= 2 Then
        If (b(0) = &HFF And b(1) = &HFE) Or (b(0) = &HFE And b(1) = &HFF) Then
            DetectCharset = "unicode"
            Exit Function
        End If
    End If
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then
            DetectCharset = "utf-8"
            Exit Function
        End If
    End If

    'UTF-8として正しいバイト列かを調べる（正しくなければShift-JISとみなす）
    i = 0
    Do While i < n
        c = b(i)
        If c < &H80 Then
            i = i + 1
        Else
            hasHigh = True
            If c >= &HC2 And c <= &HDF Then
                need = 1
            ElseIf c >= &HE0 And c <= &HEF Then
                need = 2
            ElseIf c >= &HF0 And c <= &HF4 Then
                need = 3
            Else
                DetectCharset = "shift_jis"
                Exit Function
            End If
            If i + need > n - 1 Then
                DetectCharset = "shift_jis"
                Exit Function
            End If
            For j = 1 To need
                If b(i + j) < &H80 Or b(i + j) > &HBF Then
                    DetectCharset = "shift_jis"
                    Exit Function
                End If
            Next
            i = i + need + 1
        End If
    Loop
    DetectCharset = IIf(hasHigh, "utf-8", "shift_jis")
End Function

'  改行で分割（arr(1..n)に格納、arr(0)は未使用）
Private Function SplitLines(ByVal s As String, ByRef arr() As String) As Long
    Dim tmp As Variant, n As Long, i As Long
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    If Len(s) > 0 Then
        If Right$(s, 1) = vbLf Then s = Left$(s, Len(s) - 1)
    End If
    If Len(s) = 0 Then
        ReDim arr(0 To 0)
        Exit Function
    End If
    tmp = Split(s, vbLf)
    n = UBound(tmp) + 1
    ReDim arr(0 To n)
    For i = 1 To n
        arr(i) = tmp(i - 1)
    Next
    SplitLines = n
End Function

'  コメント行の判定（-- 行コメント、/* */ ブロックコメント）
Private Sub MarkComments(arr() As String, ByVal n As Long, ByRef cm() As Boolean)
    Dim i As Long, t As String, inBlock As Boolean
    ReDim cm(0 To n)
    For i = 1 To n
        t = LTrimWs(arr(i))
        If inBlock Then
            cm(i) = True
            If InStr(t, "*/") > 0 Then inBlock = False
        ElseIf Left$(t, 2) = "--" Then
            cm(i) = True
        ElseIf Left$(t, 2) = "/*" Then
            cm(i) = True
            If InStr(3, t, "*/") = 0 Then inBlock = True
        End If
    Next
End Sub

'===============================================================================
'  差分計算（LCS：最長共通部分列）
'    flg(1..cnt) : T=一致 / A=追加 / E=変更 / D=削除
'    iB / iA     : 修正前／修正後の行番号（該当なしは0）
'===============================================================================
Private Sub BuildDiff(linesB() As String, ByVal nB As Long, linesA() As String, ByVal nA As Long, _
                      ByVal caseSens As Boolean, ByVal trimSp As Boolean, _
                      ByRef flg() As String, ByRef iB() As Long, ByRef iA() As Long, ByRef cnt As Long)
    Dim dic As Object, kB() As Long, kA() As Long, i As Long, j As Long
    Dim rOp() As Byte, rB() As Long, rA() As Long, rc As Long
    Dim pre As Long, suf As Long, n As Long, m As Long, mx As Long
    Dim dp() As Integer
    Dim p As Long, t As Long, dl() As Long, al() As Long, cntD As Long, cntA As Long

    '行を比較用のID（数値）に置き換える
    Set dic = CreateObject("Scripting.Dictionary")
    ReDim kB(0 To nB)
    ReDim kA(0 To nA)
    For i = 1 To nB
        kB(i) = KeyId(dic, linesB(i), caseSens, trimSp)
    Next
    For i = 1 To nA
        kA(i) = KeyId(dic, linesA(i), caseSens, trimSp)
    Next

    ReDim rOp(1 To nB + nA + 1)
    ReDim rB(1 To nB + nA + 1)
    ReDim rA(1 To nB + nA + 1)

    '先頭・末尾の一致部分は先に確定させる
    Do While pre < nB And pre < nA
        If kB(pre + 1) <> kA(pre + 1) Then Exit Do
        pre = pre + 1
    Loop
    Do While suf < nB - pre And suf < nA - pre
        If kB(nB - suf) <> kA(nA - suf) Then Exit Do
        suf = suf + 1
    Loop
    n = nB - pre - suf
    m = nA - pre - suf

    For i = 1 To pre
        AddRaw rOp, rB, rA, rc, 0, i, i
    Next

    If CDbl(n + 1) * CDbl(m + 1) > MAX_DP_CELLS Then
        '大きすぎる場合は行位置どうしで比較
        mx = IIf(n > m, n, m)
        For i = 1 To mx
            If i <= n And i <= m Then
                If kB(pre + i) = kA(pre + i) Then
                    AddRaw rOp, rB, rA, rc, 0, pre + i, pre + i
                Else
                    AddRaw rOp, rB, rA, rc, 1, pre + i, 0
                    AddRaw rOp, rB, rA, rc, 2, 0, pre + i
                End If
            ElseIf i <= n Then
                AddRaw rOp, rB, rA, rc, 1, pre + i, 0
            Else
                AddRaw rOp, rB, rA, rc, 2, 0, pre + i
            End If
        Next
    Else
        ReDim dp(0 To n, 0 To m)
        For i = n - 1 To 0 Step -1
            For j = m - 1 To 0 Step -1
                If kB(pre + i + 1) = kA(pre + j + 1) Then
                    dp(i, j) = dp(i + 1, j + 1) + 1
                ElseIf dp(i + 1, j) >= dp(i, j + 1) Then
                    dp(i, j) = dp(i + 1, j)
                Else
                    dp(i, j) = dp(i, j + 1)
                End If
            Next
        Next
        i = 0: j = 0
        Do While i < n And j < m
            If kB(pre + i + 1) = kA(pre + j + 1) Then
                AddRaw rOp, rB, rA, rc, 0, pre + i + 1, pre + j + 1
                i = i + 1: j = j + 1
            ElseIf dp(i + 1, j) >= dp(i, j + 1) Then
                AddRaw rOp, rB, rA, rc, 1, pre + i + 1, 0
                i = i + 1
            Else
                AddRaw rOp, rB, rA, rc, 2, 0, pre + j + 1
                j = j + 1
            End If
        Loop
        Do While i < n
            AddRaw rOp, rB, rA, rc, 1, pre + i + 1, 0
            i = i + 1
        Loop
        Do While j < m
            AddRaw rOp, rB, rA, rc, 2, 0, pre + j + 1
            j = j + 1
        Loop
        Erase dp
    End If

    For i = 1 To suf
        AddRaw rOp, rB, rA, rc, 0, nB - suf + i, nA - suf + i
    Next

    '削除と追加が続く箇所は、上から順に「変更(E)」として対にする
    ReDim flg(1 To rc + 1)
    ReDim iB(1 To rc + 1)
    ReDim iA(1 To rc + 1)
    ReDim dl(1 To rc + 1)
    ReDim al(1 To rc + 1)
    cnt = 0
    p = 1
    Do While p <= rc
        If rOp(p) = 0 Then
            cnt = cnt + 1
            flg(cnt) = "T": iB(cnt) = rB(p): iA(cnt) = rA(p)
            p = p + 1
        Else
            cntD = 0: cntA = 0
            Do While p <= rc
                If rOp(p) = 0 Then Exit Do
                If rOp(p) = 1 Then
                    cntD = cntD + 1: dl(cntD) = rB(p)
                Else
                    cntA = cntA + 1: al(cntA) = rA(p)
                End If
                p = p + 1
            Loop
            mx = IIf(cntD > cntA, cntD, cntA)
            For t = 1 To mx
                cnt = cnt + 1
                If t <= cntD And t <= cntA Then
                    flg(cnt) = "E": iB(cnt) = dl(t): iA(cnt) = al(t)
                ElseIf t <= cntD Then
                    flg(cnt) = "D": iB(cnt) = dl(t): iA(cnt) = 0
                Else
                    flg(cnt) = "A": iB(cnt) = 0: iA(cnt) = al(t)
                End If
            Next
        End If
    Loop
End Sub

Private Sub AddRaw(rOp() As Byte, rB() As Long, rA() As Long, ByRef rc As Long, _
                   ByVal op As Byte, ByVal b As Long, ByVal a As Long)
    rc = rc + 1
    rOp(rc) = op
    rB(rc) = b
    rA(rc) = a
End Sub

Private Function KeyId(ByVal dic As Object, ByVal s As String, ByVal caseSens As Boolean, ByVal trimSp As Boolean) As Long
    If trimSp Then s = TrimWs(s)
    If Not caseSens Then s = LCase$(s)
    If dic.Exists(s) Then
        KeyId = dic(s)
    Else
        KeyId = dic.Count + 1
        dic.Add s, KeyId
    End If
End Function

'===============================================================================
'  共通
'===============================================================================
Private Function SheetExists(ByVal nm As String) As Boolean
    Dim sh As Object
    On Error Resume Next
    Set sh = ThisWorkbook.Sheets(nm)
    SheetExists = Not sh Is Nothing
    On Error GoTo 0
End Function

'  エクスプローラーの「パスのコピー」で付く " や前後の空白・改行を除去
Private Function CleanPath(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Trim$(s)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    End If
    CleanPath = Trim$(s)
End Function

Private Function CBoolSafe(ByVal v As Variant, ByVal def As Boolean) As Boolean
    Select Case UCase$(Trim$(CStr(v)))
        Case "TRUE", "1", "ON", "YES", "Y", "はい"
            CBoolSafe = True
        Case "FALSE", "0", "OFF", "NO", "N", "いいえ"
            CBoolSafe = False
        Case Else
            CBoolSafe = def
    End Select
End Function

Private Function IsWs(ByVal ch As String) As Boolean
    IsWs = (ch = " " Or ch = vbTab Or ch = ChrW(&H3000))
End Function

Private Function LTrimWs(ByVal s As String) As String
    Dim i As Long
    i = 1
    Do While i <= Len(s)
        If Not IsWs(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    LTrimWs = Mid$(s, i)
End Function

Private Function TrimWs(ByVal s As String) As String
    Dim j As Long
    s = LTrimWs(s)
    j = Len(s)
    Do While j > 0
        If Not IsWs(Mid$(s, j, 1)) Then Exit Do
        j = j - 1
    Loop
    TrimWs = Left$(s, j)
End Function
