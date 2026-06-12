Attribute VB_Name = "Module_make_Mfm"
'
'各シートの開始位置の設定を行う
'シート名"fm_"で開始されているシートが対象となる

Sub start_point_cnt()

Dim suffix   As String                      'ファイルタイプ（拡張子）
Dim path     As String                      'パス
Dim f_name   As String                      'ファイル名の取り出しエリア
Dim s_name   As String                      'ファイル名の取り出しエリア
Dim this     As String                      ' （自ファイル）
Dim wk_sheet As String                      ' 自ファイルに追加する各データファイル用シート

Dim chk_str  As String                      ' ファイル名チェック用ワークエリア
Dim chk_name As String                      ' ファイル名チェック用ワークエリア
Dim chk_rs  As String                      ' ファイル名チェック用ワークエリア
Dim chk_no  As String                      ' 対象外Noチェック用ワークエリア
Dim line     As Integer                     ' 集計結果シート名に使用
Dim rec_len  As Integer
Dim j, i As Integer
Dim rs_cnt, rs_point, roop_cnt, bf_value As Integer
Dim flg_rs   As Boolean

Dim startp  As Integer



path = "C:\ishino\jr\jr_work2\ITA\"
suffix = "*.xls"
this = ActiveWorkbook.Name


'フォーマットパターンの場合

For i = 1 To Worksheets.Count
   s_name = Worksheets(i).Name
   chk_str = Left(s_name, 4)
   
   If (chk_str = "fix_") Then
   
        '11 列目 (開始位置)、12列目（項目長）
        Workbooks(this).Worksheets(i).Activate    '自ファイル記入用シートをアクティブにする
          j = 1
          chk_name = s_name
        
        If (chk_name = "fix_APH") Then
          startp = 0
          rec_len = 0
        ElseIf (chk_name = "fix_0x90（操作情報）") Then
          startp = 104
          rec_len = 104
        ElseIf (chk_name = "fix_0x91(K共通情報)") Then
          startp = 140
          rec_len = 140
        Else
          startp = 208
          rec_len = 208
        End If
   
    '     startp = 140
    '     rec_len = 140
        rs_point = 0
        rs_cnt = 0
        roop_cnt = 0
        bf_value = 0
     
        '     開始位置の取得
        Do While j < 10    '項番１を探す
            chk_rs = Cells(j, 1).Value
            If (chk_rs = "1") Then
                Exit Do
            End If
            j = j + 1
        Loop
    
        Do While IsEmpty(Cells(j, 1).Value) = False          'A列が使用されている間下記処理を行なう
           chk_rs = Cells(j, 1).Value
           chk_no = Left(chk_rs, 1)
           If (chk_no <> "<") Then
               If (chk_rs = "RS") Then
            '        使用変数　初期化
            '            rs_point = 0
            '            rs_cnt = 0
            '            roop_cnt = 0
            '            bf_value = 0
                   
                   flg_rs = True
                   rs_point = j
                   rs_cnt = 0
                   roop_cnt = Cells(j, 20).Value
                   bf_value = rec_len  '此処までの長さをバッファに持つ
               ElseIf (chk_rs = "RE") Then
                  flg_rs = False
                  Cells(rs_point, 21).Value = rs_cnt
                  re_point = j
                  '"RE"行の開始位置に繰り返し回数を含めた開始位置を設定
                   Cells(j, 20).Value = roop_cnt * rs_cnt + bf_value
                  '開始位置に繰り返し回数を含めた値を設定
                   startp = roop_cnt * rs_cnt + bf_value
                  'レコード長に繰り返し回数を含めた値を設定
                   rec_len = roop_cnt * rs_cnt + bf_value
            
               Else
               
                   If IsNull(Cells(j, 21).Value) Or (Left((Cells(j, 21).Value), 1) = "<") Or _
                       (IsNumeric(Cells(j, 21).Value) = False) Then
                   Else
                       If (flg_rs) Then
                           rs_cnt = rs_cnt + Cells(j, 21).Value
                       End If
                       Cells(j, 20).Value = startp
                       startp = startp + Cells(j, 21).Value
                       rec_len = rec_len + Cells(j, 21).Value
                   End If
               End If
           End If
           
           j = j + 1
        Loop
        Cells(j, 20).Value = startp
        Cells(j, 21).Value = rec_len
    
   End If     ' 取得シート名が"fm_”で始まっている？　-end

Next i                                   '繰り返し処理

End Sub

