Option Explicit

' ===================================================================
' 顧客リストクレンジングマクロ
'
' 機能:
'   (1) 重複行の削除（メールアドレス基準、最初に出てきた行を残す）
'   (2) 前後の空白除去（半角・全角・NBSP対応）
'   (3) 会社名の表記ゆれ統一（(株) → 株式会社、㈱ → 株式会社、等)
'   (4) 電話番号の全角→半角変換
'   (5) 空白行の削除（実質的な空行＝B〜E列がすべて空）
'
' 前提条件:
'   - 1行目: 見出し（ID / 会社名 / 担当者名 / メールアドレス / 電話番号）
'   - 2行目以降: データ
'   - 列順: A=ID, B=会社名, C=担当者名, D=メールアドレス, E=電話番号
'
' 動作環境:
'   - Windows / Mac いずれの Excel でも動作（Collection使用）
' ===================================================================

Sub CleanseCustomerList()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long, j As Long
    Dim emailColl As Collection
    Dim emailKey As String
    Dim deletedDup As Long
    Dim deletedEmpty As Long
    Dim normalizedCount As Long
    Dim toDelete() As Boolean
    Dim hasData As Boolean

    Set ws = ActiveSheet
    Set emailColl = New Collection

    Application.ScreenUpdating = False

    ' 最終行を取得
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        Application.ScreenUpdating = True
        MsgBox "データが見つかりません。", vbExclamation
        Exit Sub
    End If

    ' 削除フラグ配列を初期化
    ReDim toDelete(1 To lastRow)

    ' 第1パス：上から下にデータをチェック・整形（行はまだ削除しない）
    For i = 2 To lastRow

        ' (1) 実質的な空白行の判定（B〜E列がすべて空ならスキップ）
        hasData = False
        For j = 2 To 5
            If Len(StrongTrim(CStr(ws.Cells(i, j).Value))) > 0 Then
                hasData = True
                Exit For
            End If
        Next j

        If Not hasData Then
            toDelete(i) = True
            deletedEmpty = deletedEmpty + 1
            GoTo NextRow
        End If

        ' (2) 前後の空白を全列で削除（半角・全角・NBSP対応）
        For j = 1 To 5
            ws.Cells(i, j).Value = StrongTrim(CStr(ws.Cells(i, j).Value))
        Next j

        ' (3) 会社名（B列）の表記ゆれ統一
        ws.Cells(i, 2).Value = NormalizeCompany(CStr(ws.Cells(i, 2).Value))

        ' (4) 電話番号（E列）を半角に変換
        ws.Cells(i, 5).Value = NormalizePhone(CStr(ws.Cells(i, 5).Value))

        normalizedCount = normalizedCount + 1

        ' (5) メールアドレスで重複チェック（最初に出てきた行を残す）
        emailKey = LCase(CStr(ws.Cells(i, 4).Value))

        If emailKey <> "" Then
            If KeyExists(emailColl, emailKey) Then
                toDelete(i) = True
                deletedDup = deletedDup + 1
                normalizedCount = normalizedCount - 1
            Else
                emailColl.Add True, emailKey
            End If
        End If

NextRow:
    Next i

    ' 第2パス：下から上に、削除フラグが立っている行を実際に削除
    For i = lastRow To 2 Step -1
        If toDelete(i) Then
            ws.Rows(i).Delete
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "クレンジングが完了しました。" & vbCrLf & vbCrLf & _
           "整形件数: " & normalizedCount & " 件" & vbCrLf & _
           "重複削除: " & deletedDup & " 件" & vbCrLf & _
           "空白行削除: " & deletedEmpty & " 件", vbInformation

End Sub


' -------------------------------------------------------------------
' 強化版 Trim
'   半角スペース・全角スペース・タブ・NBSP・改行を前後から除去
'   標準の Trim は半角スペースしか除去しないため、業務データの
'   クレンジングでは全角空白(U+3000)等の対応が必須
' -------------------------------------------------------------------
Function StrongTrim(s As String) As String
    Dim r As String
    r = s

    ' 標準のTrimで半角空白とタブを除去
    r = Trim(r)

    ' 前方の全角空白(U+3000)、NBSP(U+00A0)、改行を除去
    Do While Len(r) > 0
        Select Case AscW(Left(r, 1))
            Case 12288, 160, 9, 10, 13, 32
                r = Mid(r, 2)
            Case Else
                Exit Do
        End Select
    Loop

    ' 後方の同様の文字を除去
    Do While Len(r) > 0
        Select Case AscW(Right(r, 1))
            Case 12288, 160, 9, 10, 13, 32
                r = Left(r, Len(r) - 1)
            Case Else
                Exit Do
        End Select
    Loop

    StrongTrim = r
End Function


' -------------------------------------------------------------------
' Collection に指定のキーが存在するかチェック（Mac互換）
'   Windows の Scripting.Dictionary.Exists の代替
' -------------------------------------------------------------------
Function KeyExists(coll As Collection, key As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = coll(key)
    KeyExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function


' -------------------------------------------------------------------
' 会社名の表記ゆれ統一
'   (株) / 半角(株) / ㈱  →  株式会社
'   (有) / 半角(有) / ㈲  →  有限会社
' -------------------------------------------------------------------
Function NormalizeCompany(name As String) As String
    Dim r As String
    r = name

    ' 株式会社系
    r = Replace(r, "(株)", "株式会社")
    r = Replace(r, "(株)", "株式会社")
    r = Replace(r, "㈱", "株式会社")

    ' 有限会社系
    r = Replace(r, "(有)", "有限会社")
    r = Replace(r, "(有)", "有限会社")
    r = Replace(r, "㈲", "有限会社")

    NormalizeCompany = r
End Function


' -------------------------------------------------------------------
' 電話番号を半角に変換（Mac/Windows両対応、ASC関数使用）
'   Excel組み込みのASC関数で全角→半角を一括変換し、
'   その後でASCが処理しないダッシュ系文字を置換する2段構え。
' -------------------------------------------------------------------
Function NormalizePhone(phone As String) As String
    Dim r As String
    r = phone

    ' Excel組み込みのASC関数で全角→半角に一括変換
    ' (０〜９、－、英字、カナなどを処理)
    On Error Resume Next
    r = WorksheetFunction.Asc(r)
    On Error GoTo 0

    ' その他のダッシュ系文字（ASCで処理されないもの）を半角ハイフンに統一
    r = Replace(r, "ー", "-")    ' 長音符
    r = Replace(r, "‐", "-")    ' HYPHEN
    r = Replace(r, "–", "-")     ' EN DASH
    r = Replace(r, "—", "-")     ' EM DASH
    r = Replace(r, "−", "-")     ' MINUS SIGN
    r = Replace(r, ChrW(12540), "-")
    r = Replace(r, ChrW(8211), "-")
    r = Replace(r, ChrW(8212), "-")
    r = Replace(r, ChrW(8208), "-")
    r = Replace(r, ChrW(8722), "-")

    NormalizePhone = r
End Function
