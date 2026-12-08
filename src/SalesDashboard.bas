Attribute VB_Name = "Module1"
Option Explicit

' ============================================================
'  月次売上ダッシュボード: データ取込
'  操作シートのC4にあるフォルダの CSV を、売上データシートに取り込む。
'  同じ「店舗・年月」のデータが既にあるときは、確認のうえ新しい内容で置き換える。
' ============================================================

Sub データ取込()
    Dim wsOp As Worksheet, wsData As Worksheet, wsList As Worksheet, wsDash As Worksheet
    Dim p As String, fn As String
    Dim fileNames As New Collection
    Dim blocks As New Collection
    Dim batchKeys As New Collection
    Dim stores As New Collection, cats As New Collection
    Dim kName() As String, kOld() As Long, kNew() As Long
    Dim kCount As Long
    Dim fileKeys As Collection
    Dim out As Variant, arr As Variant, exist As Variant, fin As Variant
    Dim reason As String, skipText As String, conflict As String, msg As String
    Dim key As String, idx As Long
    Dim i As Long, j As Long, c As Long, r As Long
    Dim okFiles As Long, addRows As Long, delRows As Long
    Dim lastRow As Long, nExist As Long, total As Long
    Dim t0 As Double
    Dim calcMode As Long, settingsChanged As Boolean

    On Error GoTo Fail
    t0 = Timer

    Set wsOp = ThisWorkbook.Worksheets("操作")
    Set wsData = ThisWorkbook.Worksheets("売上データ")
    Set wsList = ThisWorkbook.Worksheets("リスト")
    Set wsDash = ThisWorkbook.Worksheets("ダッシュボード")

    ' --- 1. フォルダの確認 ---
    p = Trim(CStr(wsOp.Range("C4").Value))
    If p = "" Then
        MsgBox "CSVフォルダのパスを、操作シートのC4に入力してください。", vbExclamation
        Exit Sub
    End If
    If Right(p, 1) <> Application.PathSeparator Then p = p & Application.PathSeparator

    On Error Resume Next
    fn = Dir(p & "*.csv")
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo Fail
        MsgBox "フォルダが見つかりません。" & vbCrLf & "C4のパスを確認してください。" & vbCrLf & p, vbExclamation
        Exit Sub
    End If
    On Error GoTo Fail

    Do While fn <> ""
        fileNames.Add fn
        fn = Dir()
    Loop
    If fileNames.Count = 0 Then
        MsgBox "フォルダにCSVファイルがありません。" & vbCrLf & p, vbExclamation
        Exit Sub
    End If

    ' --- 2. 店舗・カテゴリの一覧(リストシート)---
    For i = 3 To 12                       ' C3以降(C2は「全店舗」)
        If Trim(CStr(wsList.Cells(i, 3).Value)) <> "" Then stores.Add 1, Trim(CStr(wsList.Cells(i, 3).Value))
    Next i
    For i = 2 To 12
        If Trim(CStr(wsList.Cells(i, 5).Value)) <> "" Then cats.Add 1, Trim(CStr(wsList.Cells(i, 5).Value))
    Next i

    Application.ScreenUpdating = False

    ' --- 3. CSVを1つずつ読み込む(まだ売上データは変更しない)---
    For i = 1 To fileNames.Count
        If Not CSVを読む(p & fileNames(i), stores, cats, out, reason) Then
            skipText = skipText & vbCrLf & "・" & fileNames(i) & ": " & reason
        Else
            ' 今回の取込の中で、同じ「店舗|年月」が重複していないか
            Set fileKeys = New Collection
            conflict = ""
            For j = 1 To UBound(out, 1)
                key = out(j, 2) & "|" & out(j, 8)
                If Not キーあり(fileKeys, key) Then
                    fileKeys.Add key, key
                    If キーあり(batchKeys, key) Then conflict = out(j, 2) & " " & out(j, 8)
                End If
            Next j

            If conflict <> "" Then
                skipText = skipText & vbCrLf & "・" & fileNames(i) & ": 同じ店舗・月(" & conflict & ")が、別のCSVにもあります"
            Else
                For j = 1 To UBound(out, 1)
                    key = out(j, 2) & "|" & out(j, 8)
                    If Not キーあり(batchKeys, key) Then
                        kCount = kCount + 1
                        ReDim Preserve kName(1 To kCount)
                        ReDim Preserve kOld(1 To kCount)
                        ReDim Preserve kNew(1 To kCount)
                        kName(kCount) = key
                        batchKeys.Add kCount, key
                    End If
                    idx = batchKeys(key)
                    kNew(idx) = kNew(idx) + 1
                Next j
                blocks.Add out
                okFiles = okFiles + 1
                addRows = addRows + UBound(out, 1)
            End If
        End If
    Next i

    If okFiles = 0 Then
        Application.ScreenUpdating = True
        MsgBox "取り込めるCSVがありませんでした。" & vbCrLf & skipText, vbExclamation
        Exit Sub
    End If

    ' --- 4. 既存データのうち、置き換え対象の行を数える ---
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row
    If lastRow >= 2 Then
        nExist = lastRow - 1
        exist = wsData.Range("A2:H" & lastRow).Value
        For i = 1 To nExist                ' 年月が日付に変わっていたら、「2026年07月」の文字に戻す
            If VarType(exist(i, 8)) = vbDate Then
                exist(i, 8) = Year(exist(i, 8)) & "年" & Right("0" & Month(exist(i, 8)), 2) & "月"
            End If
        Next i
        For i = 1 To nExist
            key = exist(i, 2) & "|" & exist(i, 8)
            If キーあり(batchKeys, key) Then
                idx = batchKeys(key)
                kOld(idx) = kOld(idx) + 1
                delRows = delRows + 1
            End If
        Next i
    End If

    ' --- 5. 置き換えがあるときは、確認する ---
    If delRows > 0 Then
        msg = "次の店舗・月は、すでに売上データにあります。" & vbCrLf & _
              "新しいCSVの内容で置き換えます。" & vbCrLf & vbCrLf
        c = 0
        For i = 1 To kCount
            If kOld(i) > 0 Then
                c = c + 1
                If c <= 12 Then
                    msg = msg & "・" & Replace(kName(i), "|", " ") & ": " & kOld(i) & "行 → " & kNew(i) & "行" & vbCrLf
                End If
            End If
        Next i
        If c > 12 Then msg = msg & "・ほか " & (c - 12) & " 件" & vbCrLf
        msg = msg & vbCrLf & "置き換えてよいですか?"
        Application.ScreenUpdating = True
        If MsgBox(msg, vbYesNo + vbQuestion, "置き換えの確認") <> vbYes Then
            MsgBox "取り込みを中止しました。売上データは変更していません。", vbInformation
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    ' --- 6. 売上データを書き換える(残す行 + 新しい行)---
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    settingsChanged = True

    total = (nExist - delRows) + addRows
    ReDim fin(1 To total, 1 To 8)
    r = 0
    For i = 1 To nExist
        key = exist(i, 2) & "|" & exist(i, 8)
        If Not キーあり(batchKeys, key) Then
            r = r + 1
            For c = 1 To 8
                fin(r, c) = exist(i, c)
            Next c
        End If
    Next i
    For i = 1 To blocks.Count
        arr = blocks(i)
        For j = 1 To UBound(arr, 1)
            r = r + 1
            For c = 1 To 8
                fin(r, c) = arr(j, c)
            Next c
        Next j
    Next i

    If lastRow >= 2 Then wsData.Range("A2:H" & lastRow).ClearContents
    wsData.Range("H2").Resize(total, 1).NumberFormat = "@"   ' 年月を文字として入れる(日付に変換させない)
    wsData.Range("A2").Resize(total, 8).Value = fin
    wsData.Range("A2").Resize(total, 1).NumberFormat = "yyyy/mm/dd"
    wsData.Range("E2").Resize(total, 3).NumberFormat = "#,##0"
    wsData.Range("A1:H" & (total + 1)).Sort Key1:=wsData.Range("A1"), Order1:=xlAscending, Header:=xlYes

    ' --- 7. 対象月のリストを更新する ---
    Dim monthText As String
    monthText = 対象月リストを更新(wsData, wsList, wsDash, total)

    Application.Calculation = calcMode
    settingsChanged = False
    Application.Calculate
    Application.ScreenUpdating = True
    wsDash.Activate

    ' --- 8. 結果を1回だけ表示 ---
    msg = "取り込みが完了しました。" & vbCrLf & vbCrLf & _
          "・取り込んだファイル: " & okFiles & " 件" & vbCrLf & _
          "・追加した行: " & Format(addRows, "#,##0") & " 行" & vbCrLf & _
          "・置き換えで消した古い行: " & Format(delRows, "#,##0") & " 行" & vbCrLf & _
          "・売上データの合計: " & Format(total, "#,##0") & " 行" & vbCrLf & _
          "・対象月: " & monthText & vbCrLf & _
          "・処理時間: " & Format(Timer - t0, "0.0") & " 秒"
    If skipText <> "" Then msg = msg & vbCrLf & vbCrLf & "【取り込まなかったファイル】" & skipText
    MsgBox msg, vbInformation, "データ取込"
    Exit Sub

Fail:
    If settingsChanged Then Application.Calculation = calcMode
    Application.ScreenUpdating = True
    MsgBox "取り込み中にエラーが発生しました。" & vbCrLf & _
           "(" & Err.Number & ") " & Err.Description, vbCritical
End Sub

' CSV 1ファイルを読み込み、売上データと同じ8列の配列にして返す。
' 問題があるときは False を返し、reason に理由を入れる。
Private Function CSVを読む(ByVal fullPath As String, stores As Collection, cats As Collection, _
                          ByRef out As Variant, ByRef reason As String) As Boolean
    Dim wb As Workbook
    Dim arr As Variant, tmp As Variant
    Dim i As Long, c As Long, m As Long, n As Long
    Dim d As Date
    Dim store As String, cat As String

    On Error GoTo Fail
    Set wb = Workbooks.Open(fullPath, UpdateLinks:=0, ReadOnly:=True)
    arr = wb.Worksheets(1).UsedRange.Value
    wb.Close SaveChanges:=False
    Set wb = Nothing

    If Not IsArray(arr) Then
        reason = "データがありません"
        Exit Function
    End If
    If UBound(arr, 2) <> 7 Then
        reason = "列の数が7列ではありません"
        Exit Function
    End If
    If Trim(CStr(arr(1, 1))) <> "日付" Then
        reason = "見出し行がありません(1列目が「日付」ではありません)"
        Exit Function
    End If

    n = UBound(arr, 1)
    ReDim tmp(1 To n, 1 To 8)
    For i = 2 To n
        If Trim(CStr(arr(i, 1))) = "" And Trim(CStr(arr(i, 2))) = "" Then GoTo NextRow

        If Not IsDate(arr(i, 1)) Then
            reason = i & "行目: 日付が正しくありません"
            Exit Function
        End If
        store = Trim(CStr(arr(i, 2)))
        If Not キーあり(stores, store) Then
            reason = i & "行目: 店舗名「" & store & "」が、リストシートの店舗にありません"
            Exit Function
        End If
        cat = Trim(CStr(arr(i, 3)))
        If Not キーあり(cats, cat) Then
            reason = i & "行目: カテゴリ「" & cat & "」が、リストシートのカテゴリにありません"
            Exit Function
        End If
        For c = 5 To 7
            If Trim(CStr(arr(i, c))) = "" Or Not IsNumeric(arr(i, c)) Then
                reason = i & "行目: " & c & "列目が数字ではありません"
                Exit Function
            End If
        Next c

        d = CDate(arr(i, 1))
        m = m + 1
        tmp(m, 1) = DateSerial(Year(d), Month(d), Day(d))
        tmp(m, 2) = store
        tmp(m, 3) = cat
        tmp(m, 4) = Trim(CStr(arr(i, 4)))
        tmp(m, 5) = CDbl(arr(i, 5))
        tmp(m, 6) = CDbl(arr(i, 6))
        tmp(m, 7) = CDbl(arr(i, 7))
        tmp(m, 8) = Year(d) & "年" & Right("0" & Month(d), 2) & "月"
NextRow:
    Next i

    If m = 0 Then
        reason = "データがありません(見出しだけです)"
        Exit Function
    End If

    ReDim out(1 To m, 1 To 8)
    For i = 1 To m
        For c = 1 To 8
            out(i, c) = tmp(i, c)
        Next c
    Next i
    CSVを読む = True
    Exit Function

Fail:
    reason = "読み込みエラー: " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Function

' 売上データの「年月」を重複なしで並べ、リストシートのA列とダッシュボードのC4を更新する。
Private Function 対象月リストを更新(wsData As Worksheet, wsList As Worksheet, wsDash As Worksheet, _
                                  ByVal total As Long) As String
    Dim months As New Collection
    Dim arr As Variant
    Dim list() As String
    Dim i As Long, j As Long, n As Long, first As Long
    Dim s As String, t As String

    arr = wsData.Range("H2").Resize(total, 1).Value
    For i = 1 To total
        s = CStr(arr(i, 1))
        If Not キーあり(months, s) Then months.Add s, s
    Next i

    n = months.Count
    ReDim list(1 To n)
    For i = 1 To n
        list(i) = months(i)
    Next i
    For i = 1 To n - 1                 ' 並べ替え(「2026年07月」の形は、文字の順で時系列になる)
        For j = i + 1 To n
            If list(j) < list(i) Then
                t = list(i): list(i) = list(j): list(j) = t
            End If
        Next j
    Next i

    first = 1
    If n > 36 Then first = n - 35      ' プルダウンは36か月分(リスト!A2:A37)
    wsList.Range("A2:A37").NumberFormat = "@"   ' 文字として入れる(日付に変換させない)
    wsDash.Range("C4").NumberFormat = "@"
    wsList.Range("A2:A37").ClearContents
    For i = first To n
        wsList.Cells(i - first + 2, 1).Value = list(i)
    Next i
    wsDash.Range("C4").Value = list(n) ' 最新の月を表示する

    If n = 1 Then
        対象月リストを更新 = list(1)
    Else
        対象月リストを更新 = list(first) & " ～ " & list(n) & "(" & (n - first + 1) & "か月)"
    End If
End Function

' Collection に、そのキーがあるか
Private Function キーあり(col As Collection, ByVal k As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = col.Item(k)
    キーあり = (Err.Number = 0)
    Err.Clear
End Function

Sub グラフの体裁を整える()
    Dim co As ChartObject, s As Series
    For Each co In ThisWorkbook.Worksheets("ダッシュボード").ChartObjects
        With co.Chart
            Select Case .ChartType
            Case xlLine, xlLineMarkers
                .HasLegend = False
                .ChartGroups(1).VaryByCategories = False
                For Each s In .SeriesCollection
                    s.Smooth = False
                    s.Format.Line.ForeColor.RGB = RGB(68, 114, 196)
                Next s
                .PlotArea.Top = 35
                .PlotArea.Height = .ChartArea.Height - 45
            Case xlColumnClustered, xlBarClustered
                .HasLegend = True
                .Legend.Position = xlLegendPositionBottom
                .PlotArea.Top = 35
                .PlotArea.Height = .ChartArea.Height - 80
            Case xlPie
                .PlotArea.Top = 35
                .PlotArea.Height = .ChartArea.Height - 45
            End Select
        End With
    Next co
    MsgBox "グラフの体裁を整えました。"
End Sub
Sub ダッシュボードをPDF保存()
    Dim wsOp As Worksheet, wsDash As Worksheet
    Dim folderPath As String, fileName As String, fullPath As String
    Dim ym As String, store As String
    Dim co As ChartObject
    Dim maxRow As Long, maxCol As Long

    On Error GoTo Fail
    Set wsOp = ThisWorkbook.Worksheets("操作")
    Set wsDash = ThisWorkbook.Worksheets("ダッシュボード")

    folderPath = Trim(CStr(wsOp.Range("C5").Value))
    If folderPath = "" Then
        MsgBox "PDFの保存先フォルダを、操作シートのC5に入力してください。", vbExclamation
        Exit Sub
    End If
    If Right(folderPath, 1) <> Application.PathSeparator Then folderPath = folderPath & Application.PathSeparator

    ym = Trim(CStr(wsDash.Range("C4").Value))
    store = Trim(CStr(wsDash.Range("C5").Value))
    If ym = "" Or store = "" Then
        MsgBox "ダッシュボードの「対象月」と「店舗」を選んでください。", vbExclamation
        Exit Sub
    End If

    fileName = "売上ダッシュボード_" & ym & "_" & store & ".pdf"
    fullPath = folderPath & fileName

    Dim found As String
    On Error Resume Next
    found = Dir(fullPath)
    Err.Clear
    On Error GoTo Fail
    If found <> "" Then
        If MsgBox("「" & fileName & "」は、すでにあります。上書きしますか?", vbYesNo + vbQuestion) <> vbYes Then
            MsgBox "PDFの保存を中止しました。", vbInformation
            Exit Sub
        End If
    End If

    ' 印刷範囲: 表とグラフが、A4・縦・1枚に収まるようにする
    maxRow = 58: maxCol = 6
    For Each co In wsDash.ChartObjects
        If co.BottomRightCell.Row > maxRow Then maxRow = co.BottomRightCell.Row
        If co.BottomRightCell.Column > maxCol Then maxCol = co.BottomRightCell.Column
    Next co
    With wsDash.PageSetup
        .PrintArea = wsDash.Range(wsDash.Cells(1, 1), wsDash.Cells(maxRow, maxCol)).Address
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With

    wsDash.ExportAsFixedFormat Type:=xlTypePDF, fileName:=fullPath, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False

    MsgBox "PDFを保存しました。" & vbCrLf & fullPath, vbInformation
    Exit Sub

Fail:
    MsgBox "PDFの保存中にエラーが発生しました。" & vbCrLf & _
           "保存先フォルダ(C5)のパスを確認してください。" & vbCrLf & _
           "(" & Err.Number & ") " & Err.Description, vbCritical
End Sub
