Attribute VB_Name = "AnaGomaFinder"
'==============================================================================
' 穴ゴマ検索マクロ (AnaGomaFinder)
'
' 概要:
'   1対2予約だが1対1になっているコマ（穴ゴマ）を検出し、
'   「穴ゴマ一覧」シートに結果を出力します。
'
' 使い方:
'   日程表のシートをアクティブにした状態でマクロ「穴ゴマ検索」を実行してください。
'
' 判定ロジック:
'   - 3行1組のグループ内で、生徒枠の片方に生徒がいて、もう片方が空欄
'   - かつ、空欄セルがグレー（黒、テキスト1、白+基本色50%）で
'     塗りつぶされていない場合 → 穴ゴマとして検出
'   - グレー塗りつぶしあり → 1対1申込のため穴ゴマではない
'
' シート構成:
'   縦軸: 6コマの時間帯（各17グループ × 3行）
'   横軸: 月～日（生徒列 B,D,F,H,J,L,N / 講師列 C,E,G,I,K,M,O）
'==============================================================================

Option Explicit

' ============================================================================
' メインプロシージャ
' ============================================================================
Public Sub 穴ゴマ検索()
    Dim wsSource As Worksheet
    Dim wsResult As Worksheet
    Dim wb As Workbook
    Dim resultRow As Long

    ' --- 定数定義 ---
    ' 時間帯の開始行
    Dim periodStartRows(0 To 5) As Long
    periodStartRows(0) = 3    ' 1限: 10:30～12:00
    periodStartRows(1) = 56   ' 2限: 12:05～13:35
    periodStartRows(2) = 109  ' 3限: 13:40～15:10
    periodStartRows(3) = 162  ' 4限: 16:20～17:50
    periodStartRows(4) = 215  ' 5限: 17:55～19:25
    periodStartRows(5) = 268  ' 6限: 19:30～21:00

    ' 時間帯の表示名
    Dim periodNames(0 To 5) As String
    periodNames(0) = "1限 (10:30～12:00)"
    periodNames(1) = "2限 (12:05～13:35)"
    periodNames(2) = "3限 (13:40～15:10)"
    periodNames(3) = "4限 (16:20～17:50)"
    periodNames(4) = "5限 (17:55～19:25)"
    periodNames(5) = "6限 (19:30～21:00)"

    ' 曜日名
    Dim dayNames(0 To 6) As String
    dayNames(0) = "月": dayNames(1) = "火": dayNames(2) = "水"
    dayNames(3) = "木": dayNames(4) = "金": dayNames(5) = "土"
    dayNames(6) = "日"

    ' 生徒列 (B=2, D=4, F=6, H=8, J=10, L=12, N=14)
    Dim studentCols(0 To 6) As Long
    studentCols(0) = 2: studentCols(1) = 4: studentCols(2) = 6
    studentCols(3) = 8: studentCols(4) = 10: studentCols(5) = 12
    studentCols(6) = 14

    ' 講師列 (C=3, E=5, G=7, I=9, K=11, M=13, O=15)
    Dim teacherCols(0 To 6) As Long
    teacherCols(0) = 3: teacherCols(1) = 5: teacherCols(2) = 7
    teacherCols(3) = 9: teacherCols(4) = 11: teacherCols(5) = 13
    teacherCols(6) = 15

    Const GROUPS_PER_PERIOD As Long = 17 ' 各時間帯のグループ数 (51行 / 3行)

    ' --- ループ変数 ---
    Dim d As Long  ' 曜日インデックス
    Dim p As Long  ' 時間帯インデックス
    Dim g As Long  ' グループインデックス
    Dim startRow As Long
    Dim studentName1 As String
    Dim studentName2 As String
    Dim teacherName As String

    ' --- 初期設定 ---
    Set wsSource = ActiveSheet
    Set wb = wsSource.Parent

    ' 画面更新を停止（高速化）
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' 結果シートの作成（既存の場合は削除して再作成）
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("穴ゴマ一覧").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsResult = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsResult.Name = "穴ゴマ一覧"

    ' --- ヘッダー設定 ---
    Call SetupHeader(wsResult)
    resultRow = 2

    ' --- メインループ: 全曜日 × 全時間帯 × 全グループを走査 ---
    For d = 0 To 6
        For p = 0 To 5
            For g = 0 To GROUPS_PER_PERIOD - 1
                startRow = periodStartRows(p) + g * 3

                ' 生徒名を取得
                studentName1 = GetCellText(wsSource.Cells(startRow, studentCols(d)))
                studentName2 = GetCellText(wsSource.Cells(startRow + 1, studentCols(d)))

                ' 講師名を取得（3行グループのいずれかから）
                teacherName = GetTeacherName(wsSource, startRow, teacherCols(d))

                ' -------------------------------------------
                ' 穴ゴマ判定
                ' -------------------------------------------

                ' ケース1: 1行目に生徒あり、2行目が空欄
                If Len(studentName1) > 0 And Len(studentName2) = 0 Then
                    ' 2行目（生徒の下）がグレー → 1対1申込（穴ゴマではない）
                    ' 2行目がグレーでない    → 穴ゴマ！
                    If Not IsOneOnOneMarker(wsSource.Cells(startRow + 1, studentCols(d))) Then
                        Call WriteResult(wsResult, resultRow, _
                                         dayNames(d), periodNames(p), teacherName, _
                                         studentName1, _
                                         wsSource.Cells(startRow, studentCols(d)).Address(False, False))
                        resultRow = resultRow + 1
                    End If
                End If

                ' ケース2: 2行目に生徒あり、1行目が空欄
                If Len(studentName2) > 0 And Len(studentName1) = 0 Then
                    ' 3行目（生徒の下）がグレー → 1対1申込
                    If Not IsOneOnOneMarker(wsSource.Cells(startRow + 2, studentCols(d))) Then
                        Call WriteResult(wsResult, resultRow, _
                                         dayNames(d), periodNames(p), teacherName, _
                                         studentName2, _
                                         wsSource.Cells(startRow + 1, studentCols(d)).Address(False, False))
                        resultRow = resultRow + 1
                    End If
                End If

            Next g
        Next p
    Next d

    ' --- 結果の書式設定 ---
    Call FormatResult(wsResult, resultRow)

    ' 画面更新を再開
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    ' 結果シートをアクティブにする
    wsResult.Activate
    wsResult.Range("A1").Select

    ' 完了メッセージ
    Dim anaGomaCount As Long
    anaGomaCount = resultRow - 2

    If anaGomaCount > 0 Then
        MsgBox "穴ゴマ一覧を作成しました。" & vbCrLf & vbCrLf & _
               "検出された穴ゴマ: " & anaGomaCount & " 件" & vbCrLf & vbCrLf & _
               "振替生徒の候補をこれらのコマに配置できます。", _
               vbInformation, "穴ゴマ検索完了"
    Else
        MsgBox "穴ゴマは見つかりませんでした。" & vbCrLf & vbCrLf & _
               "全ての1対2予約コマが埋まっているか、" & vbCrLf & _
               "1対1申込のみです。", _
               vbInformation, "穴ゴマ検索完了"
    End If

End Sub

' ============================================================================
' 1対1マーカー判定
' 黒、テキスト1、白+基本色50% のグレー塗りつぶしかどうかを判定する
' ============================================================================
Private Function IsOneOnOneMarker(cell As Range) As Boolean
    Dim isThemeGray As Boolean

    IsOneOnOneMarker = False
    isThemeGray = False

    ' 塗りつぶしなしの場合はマーカーではない
    If cell.Interior.Pattern = xlNone Then Exit Function

    ' 方法1: テーマカラーで判定
    ' xlThemeColorDark1 = テキスト1（黒）
    ' TintAndShade ≈ 0.5 = 白+基本色50%
    On Error Resume Next
    If cell.Interior.ThemeColor = xlThemeColorDark1 Then
        If Abs(cell.Interior.TintAndShade - 0.5) < 0.15 Then
            isThemeGray = True
        End If
    End If
    On Error GoTo 0

    If isThemeGray Then
        IsOneOnOneMarker = True
        Exit Function
    End If

    ' 方法2: RGB値で判定（テーマカラー以外で設定された場合のフォールバック）
    Dim clr As Long, r As Long, g As Long, b As Long
    clr = cell.Interior.Color
    r = clr Mod 256
    g = (clr \ 256) Mod 256
    b = (clr \ 65536) Mod 256

    ' 中間グレー RGB(128, 128, 128) 付近を許容範囲でチェック
    If Abs(r - 128) < 25 And Abs(g - 128) < 25 And Abs(b - 128) < 25 Then
        IsOneOnOneMarker = True
    End If

End Function

' ============================================================================
' セルのテキスト値を安全に取得（結合セル対応）
' ============================================================================
Private Function GetCellText(cell As Range) As String
    On Error Resume Next
    If cell.MergeCells Then
        GetCellText = Trim(CStr(cell.MergeArea.Cells(1, 1).Value))
    Else
        GetCellText = Trim(CStr(cell.Value))
    End If
    If Err.Number <> 0 Then GetCellText = ""
    On Error GoTo 0
End Function

' ============================================================================
' 講師名を3行グループから取得
' ============================================================================
Private Function GetTeacherName(ws As Worksheet, startRow As Long, teacherCol As Long) As String
    Dim tName As String
    Dim i As Long

    For i = 0 To 2
        tName = GetCellText(ws.Cells(startRow + i, teacherCol))
        If Len(tName) > 0 Then
            GetTeacherName = tName
            Exit Function
        End If
    Next i

    GetTeacherName = ""
End Function

' ============================================================================
' 結果行の書き込み
' ============================================================================
Private Sub WriteResult(ws As Worksheet, row As Long, _
                        dayName As String, periodName As String, _
                        teacherName As String, studentName As String, _
                        cellAddress As String)
    ws.Cells(row, 1).Value = dayName
    ws.Cells(row, 2).Value = periodName
    ws.Cells(row, 3).Value = teacherName
    ws.Cells(row, 4).Value = studentName
    ws.Cells(row, 5).Value = cellAddress
End Sub

' ============================================================================
' ヘッダー設定
' ============================================================================
Private Sub SetupHeader(ws As Worksheet)
    ws.Cells(1, 1).Value = "曜日"
    ws.Cells(1, 2).Value = "時間帯"
    ws.Cells(1, 3).Value = "講師名"
    ws.Cells(1, 4).Value = "在籍生徒"
    ws.Cells(1, 5).Value = "セル位置"

    With ws.Range("A1:E1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 114, 196)
        .HorizontalAlignment = xlCenter
    End With
End Sub

' ============================================================================
' 結果シートの書式設定
' ============================================================================
Private Sub FormatResult(ws As Worksheet, lastRow As Long)
    ' 列幅の自動調整
    ws.Columns("A:E").AutoFit

    ' 最小列幅の設定
    If ws.Columns("A").ColumnWidth < 6 Then ws.Columns("A").ColumnWidth = 6
    If ws.Columns("B").ColumnWidth < 22 Then ws.Columns("B").ColumnWidth = 22
    If ws.Columns("C").ColumnWidth < 12 Then ws.Columns("C").ColumnWidth = 12
    If ws.Columns("D").ColumnWidth < 12 Then ws.Columns("D").ColumnWidth = 12
    If ws.Columns("E").ColumnWidth < 10 Then ws.Columns("E").ColumnWidth = 10

    If lastRow < 3 Then Exit Sub ' データなし

    Dim dataRange As Range
    Set dataRange = ws.Range("A1:E" & lastRow - 1)

    ' 罫線（薄いグレー）
    With dataRange.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(180, 180, 180)
    End With

    ' 外枠を太く
    dataRange.BorderAround Weight:=xlMedium, Color:=RGB(68, 114, 196)

    ' データ行の交互色（読みやすさ向上）
    Dim i As Long
    For i = 2 To lastRow - 1
        If i Mod 2 = 0 Then
            ws.Range("A" & i & ":E" & i).Interior.Color = RGB(242, 246, 252)
        End If
    Next i

    ' 曜日列・セル位置列の中央揃え
    ws.Range("A2:A" & lastRow - 1).HorizontalAlignment = xlCenter
    ws.Range("E2:E" & lastRow - 1).HorizontalAlignment = xlCenter
End Sub
