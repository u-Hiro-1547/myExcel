Attribute VB_Name = "sendMsgFormatFile"
'マルス要求送信電文フォーマット情報、トリップス受信電文識別情報のファイルへの出力を行う

Sub outSendFormatFile()
Dim j, i As Integer
Dim x, y As Integer
Dim hstartx, hstarty As Integer            '    ヘッダ情報開始位置
Dim istartx, istarty As Integer            '    情報部情報開始位置
Dim tstartx, tstarty As Integer            '    トリップス受信電文識別開始位置
Dim mstartx, mstarty As Integer            '    マルス受信電文識別開始位置
Dim aph_s_name   As String                 '    APHシート名
Dim x90_s_name   As String                 '    操作情報シート名
Dim x91_s_name   As String                 '    K用共通情報シート名
Dim s_name   As String                     '    情報シート名の取り出しエリア
Dim s_prifx   As String                     '   情報シート識別名
Dim s_trips_prefix   As String              '   トリップス受信電文識別情報シート名
Dim s_mars_prefix   As String              '   トリップス受信電文識別情報シート名

Dim this     As String                     'ファイル（自ファイル）
Dim tmp1    As String

Dim path     As String                      'パス
Dim formatFileName As String
Dim fd      As Integer

Dim chk_str  As String                     ' ファイル名チェック用ワークエリア
Dim chk_rs   As String                     ' ファイル名チェック用ワークエリア
'Dim rs_cnt, rs_point, roop_cnt, bf_value, re_point As Integer
Dim flg_rs   As Boolean
    
this = ActiveWorkbook.Name
aph_s_name = "fix_APH"
x90_s_name = "fix_0x90（操作情報）"
x91_s_name = "fix_0x91(K共通情報)"
hstartx = 2
hstarty = 2
istartx = 2
istarty = 21
s_prifx = "fix_I"
s_trips_prefix = "トリップス受信電文識別情報"
tstartx = 1
tstarty = 2
s_mars_prefix = "マルス受信電文識別情報"
mstartx = 1
mstarty = 2

'出力ファイル情報設定
path = "\TEMP\"
formatFileName = path & "senMsgFormatfile" & Format(Now, "mmdd") & ".csv"
'formatFileName = path & "senMsgFormatfile" & Format(Now, "mmddhhmmss") & ".csv"

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'    Kill (formatFileName)
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

fd = FreeFile()
'Open formatFileName For Append As fd
Open formatFileName For Output As fd
    
'後で件数を設定する為に1行目はダミー
Print #fd, "??"
Print #fd, "# sccsid : %W% %E% %U%"
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'トリップス受信電文識別情報の作成
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
y = tstarty
Workbooks(this).Worksheets(s_trips_prefix).Activate
Print #fd, "# トリップス受信電文識別情報" & Date & " " & Time
'  電文識別子データの設定
tmp1 = Cells(y, tstartx).Value & "," & Cells(y, tstartx + 1).Value & "," _
       & Cells(y, tstartx + 2).Value & "," & Cells(y, tstartx + 3).Value
Print #fd, tmp1


'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'マルス受信電文識別情報の作成
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
y = mstarty
Workbooks(this).Worksheets(s_mars_prefix).Activate
'マルス受信電文識別情報の作成
Print #fd, "# マルス受信電文識別情報"
'  電文識別子データの設定
tmp1 = Cells(y, mstartx).Value _
       & "," & Cells(y, mstartx + 1).Value & "," & Cells(y, mstartx + 2).Value & "," & Cells(y, mstartx + 3).Value _
       & "," & Cells(y, mstartx + 4).Value & "," & Cells(y, mstartx + 5).Value & "," & Cells(y, mstartx + 6).Value _
       & "," & Cells(y, mstartx + 7).Value & "," & Cells(y, mstartx + 8).Value & "," & Cells(y, mstartx + 9).Value _
       & "," & Cells(y, mstartx + 10).Value & "," & Cells(y, mstartx + 11).Value & "," & Cells(y, mstartx + 12).Value
Print #fd, tmp1

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'ヘッダ情報の作成
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
y = hstarty
Workbooks(this).Worksheets("マルス送信電文情報").Activate
Print #fd, "# マルス要求（送信）電文フォーマット情報（ヘッダ部）"
Do While IsEmpty(Cells(y, hstartx).Value) = False          'A列が使用されている間下記処理を行なう
    '  コメント　電文識別子データの設定
    tmp1 = "#     リンクOP（" & Cells(y, hstartx + 1).Value & "）"
    Print #fd, tmp1
    tmp1 = ""
    
    '  電文識別子データの設定（ヘッダ電文識別子、リンクOP、全体長）
    tmp1 = Cells(y, hstartx).Value & "," & Cells(y, hstartx + 1).Value & "," & Cells(y, hstartx + 2).Value
    
    '  APHヘッダデータの設定
    tmp1 = makeSeetData(tmp1, aph_s_name, _
            Cells(y, istartx + 2).Value, Cells(y, istartx + 3).Value, Cells(y, istartx + 4).Value)
    '  操作情報データの設定
    tmp1 = makeSeetData(tmp1, x90_s_name)
    '  K共通情報データの設定
    tmp1 = makeSeetData(tmp1, x91_s_name)
    Print #fd, tmp1 & ","
    
    y = y + 1
    Workbooks(this).Worksheets("マルス送信電文情報").Activate
Loop
    
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'情報部情報の作成
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
y = istarty
Workbooks(this).Worksheets("マルス送信電文情報").Activate
Print #fd, "# マルス要求（送信）電文フォーマット情報（情報部）"
Do While IsEmpty(Cells(y, istartx).Value) = False          'A列が使用されている間下記処理を行なう
    '  コメント　電文識別子データの設定
    tmp1 = "#     リンクOP（" & Cells(y, istartx + 1).Value & "）"
    Print #fd, tmp1
    tmp1 = ""
    
    '  電文識別子データの設定
    tmp1 = Cells(y, istartx).Value & "," & Cells(y, istartx + 1).Value
    
    '  情報部データの設定
    For i = 1 To Worksheets.Count
        s_name = Worksheets(i).Name
        chk_str = Left(s_name, 7)
        If (chk_str = (s_prifx & Cells(y, istartx + 1).Value)) Then
        '  情報部データの設定
            tmp1 = makeSeetData(tmp1, s_name)

            Print #fd, tmp1 & ","
           Exit For
        End If
    Next i '繰り返し処理 ワークシート分
    
    y = y + 1
    Workbooks(this).Worksheets("マルス送信電文情報").Activate
Loop
    
Print #fd, "#"

Close #fd


'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'ファイル行数の取得
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim rec As String
Dim recCnt As Integer
recCnt = 0
fd = FreeFile()
Open formatFileName For Input As fd Len = 32000

Do Until EOF(fd)
  Line Input #fd, rec
  If ((Left(rec, 1) <> "#")) Then
    recCnt = recCnt + 1
  End If
Loop
Close #fd

'行数レコード分を引く
recCnt = recCnt - 1

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'ファイル行数の書き込み
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
fd = FreeFile()
Open formatFileName For Binary As fd Len = 2
rec = Format(recCnt, "00")
Put #fd, , rec
Close #fd


End Sub

'シート情報を1行に出力
Public Function makeSeetData(startpStr As String, seetName As String, _
                Optional recLen As String, Optional sub1 As String, Optional sub2 As String) As String

Dim tmp1 As String
Dim chk_no As String
Dim cnt As Integer
Dim aph_s_name   As String                 '    APHシート名
aph_s_name = "fix_APH"

'対象シートをActiveにする
Worksheets(seetName).Activate

tmp1 = startpStr
cnt = 1
    Do While cnt < 10    '項番１を探す
        chk_no = Cells(cnt, 1).Value
        If (chk_no = "1") Then
            Exit Do
        End If
        cnt = cnt + 1
    Loop

    Do While IsEmpty(Cells(cnt, 1).Value) = False   'A列が使用されている間下記処理を行なう
        chk_rs = Cells(cnt, 1).Value
        If (chk_rs = "RS") Then
            tmp1 = tmp1 & "," & "RS:" & Cells(cnt, 20).Value & ":" & Cells(cnt, 21).Value & ":" & Cells(cnt, 22).Value
        ElseIf (chk_rs = "RE") Then
            tmp1 = tmp1 & "," & "RE"
        Else
'        20行目が空でなくて"<"で開始されていない場合のみ出力行とする
            If (IsEmpty(Cells(cnt, 20).Value) = False) And _
               (IsEmpty(Cells(cnt, 21).Value) = False) And _
               (Left(Cells(cnt, 21).Value, 1) <> "<") Then
                tmp1 = tmp1 & "," & _
                       Cells(cnt, 20).Value & "," & _
                       Cells(cnt, 21).Value & "," & _
                       Left((Cells(cnt, 22).Value), 1) & ","
                If ((seetName = aph_s_name) And (Cells(cnt, 1).Value = 2)) Then
                    tmp1 = tmp1 & "KB" & recLen & ","
                ElseIf ((seetName = aph_s_name) And (Cells(cnt, 1).Value = 9)) Then
                    tmp1 = tmp1 & sub1 & ","
                ElseIf ((seetName = aph_s_name) And (Cells(cnt, 1).Value = 10)) Then
                    tmp1 = tmp1 & sub2 & ","
                Else
                    tmp1 = tmp1 & RepStr(Cells(cnt, 23).Value, "△", " ") & ","
                End If
                tmp1 = tmp1 & RepStr(Cells(cnt, 24).Value, "△", " ") & "," & _
                       Cells(cnt, 25).Value & "," & _
                       Left((Cells(cnt, 26).Value), 1) & "," & _
                       RepStr(Cells(cnt, 27).Value, "△", " ")
            End If
        End If
        cnt = cnt + 1
        
    Loop
    makeSeetData = tmp1

End Function



'文字変換関数
Public Function RepStr(s As String, org As String, rep As String) As String

  Dim a As String
  Dim i As Long
  Dim j As Long
  Dim k As Long

  a = s
  k = Len(org) - 1
  j = Len(rep)
  i = 1 - j
  Do
    i = InStr(i + j, a, org)
    If i > 0 Then a = Left(a, i - 1) & rep & Right(a, Len(a) - i - k)
  Loop Until i = 0

  RepStr = a

End Function

