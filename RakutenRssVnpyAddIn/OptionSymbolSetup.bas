Attribute VB_Name = "OptionSymbolSetup"
Option Explicit

'設定シートの AN:BG (Call/先物/指標) と BH:CA (Put) に RSS 銘柄パケットを書き込む
'参考: sc0.7119_scx0.7_xla\限月取得_RSS2.bas PutStrikePrice_RSS2
'RakutenRssVnpyAddIn (OptionSheetReader.cs) は 8?238 行を読み込む
'  10行: 1限先物 / 11行: 2限先物
'  12?124行: 1限オプション / 126?238行: 2限オプション

'設定シート。アドイン(OptionSheetReader.cs)が読むのと同じシートを使う。
'ブックによって名前が違うので、完全一致で見つからなければ接頭辞で探す。
Const strConfigSheetName As String = "設定_vnpy_rakuten_rss_option"
Const strConfigSheetPrefix As String = "設定"

'入力セル
Const strYYMM1Range As String = "C6"        '1限月の限月(yymm)
Const strYYMM2Range As String = "F6"        '2限月の限月(yymm)
Const strATMRange As String = "C10"         'ATM
Const strStrikeBandRange As String = "D10"  'ATMから上下の範囲
Const strStrikeStepRange As String = "E10"  '権利行使価格の刻み
Const strOverlapRange As String = "F10"     'Call/Put の ATM 重複幅

Const lngCallPacketColAN = 40
Const lngPutPacketColBH = 60
Const lngPacketCols = 20                    'AN~BG / BH~CA (末尾は建玉残高)

'建玉の RSS 項目名。実機で確認済み（"建玉残高" ではなく "建玉"）。
'先物 161110019 で 21264 が返り、JPXの建玉残高表と一致する。
Const strOpenInterestField As String = "建玉"

Const lngHeaderRow = 5
Const lngNVIRow = 8
Const lngVIXRow = 9
Const lngFutures1Row = 10
Const lngFutures2Row = 11
Const lngStrikeStartRow = 12                '権利行使価格の開始行
Const lngMaxRow = 238                       'アドインが読み込む最終行

Public Sub WriteFutureOptionSymbols()

Dim ws As Worksheet
Dim strYYMM1 As String
Dim strYYMM2 As String
Dim lngATM As Long
Dim lngBand As Long
Dim lngStep As Long
Dim lngOverlap As Long
Dim lngCount As Long
Dim lngMonth2StartRow As Long
Dim lngLastRow As Long
Dim lngWritten As Long
Dim lngCalc As Long

Set ws = GetConfigSheet()
If ws Is Nothing Then
    MsgBox "設定シートが見つかりません (" & strConfigSheetName & ")"
    Exit Sub
End If

With ws
    strYYMM1 = Trim(CStr(.Range(strYYMM1Range).Text))
    strYYMM2 = Trim(CStr(.Range(strYYMM2Range).Text))
    If Not IsYYMM(strYYMM1) Or Not IsYYMM(strYYMM2) Then
        MsgBox "限月を yymm 形式 (例: 2611) で " & strYYMM1Range & " と " & strYYMM2Range & " に入力してください"
        Exit Sub
    End If
    If Not IsPositiveNumber(.Range(strATMRange).Value) Or _
       Not IsPositiveNumber(.Range(strStrikeBandRange).Value) Or _
       Not IsPositiveNumber(.Range(strStrikeStepRange).Value) Then
        MsgBox "ATM(" & strATMRange & ")・ATMから上下(" & strStrikeBandRange & ")・円刻み(" & strStrikeStepRange & ") を入力してください"
        Exit Sub
    End If
    lngStep = .Range(strStrikeStepRange).Value
    lngATM = Application.WorksheetFunction.MRound(.Range(strATMRange).Value, lngStep)
    lngBand = .Range(strStrikeBandRange).Value
    lngOverlap = 0
    If IsPositiveNumber(.Range(strOverlapRange).Value) Then lngOverlap = .Range(strOverlapRange).Value
End With

lngCount = (2 * lngBand) \ lngStep + 1
lngMonth2StartRow = lngStrikeStartRow + lngCount + 1
lngLastRow = lngMonth2StartRow + lngCount - 1
If lngLastRow > lngMaxRow Then
    MsgBox "行数が足りません (最終行 " & lngLastRow & " > " & lngMaxRow & ")。ATMから上下 または 円刻み を見直してください"
    Exit Sub
End If

lngCalc = Application.Calculation
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
On Error GoTo Finally

With ws
    .Range(.Cells(lngNVIRow, lngCallPacketColAN), .Cells(lngMaxRow, lngPutPacketColBH + lngPacketCols - 1)).ClearContents
    .Range(.Cells(lngNVIRow, lngCallPacketColAN + 3), .Cells(lngMaxRow, lngCallPacketColAN + 3)).NumberFormat = "@"
    .Range(.Cells(lngNVIRow, lngPutPacketColBH + 3), .Cells(lngMaxRow, lngPutPacketColBH + 3)).NumberFormat = "@"
End With

Call WriteHeaders(ws)

Call WriteIndexRow(ws, lngNVIRow, "NVI", "vi-n0")
Call WriteIndexRow(ws, lngVIXRow, "VIX", "vi-x0")

lngWritten = 0
lngWritten = lngWritten + WriteFutureRow(ws, lngFutures1Row, strYYMM1)
lngWritten = lngWritten + WriteFutureRow(ws, lngFutures2Row, strYYMM2)

lngWritten = lngWritten + WriteOptionRows(ws, lngStrikeStartRow, strYYMM1, "=$AU$" & lngFutures1Row, lngATM, lngBand, lngStep, lngOverlap)
lngWritten = lngWritten + WriteOptionRows(ws, lngMonth2StartRow, strYYMM2, "=$AU$" & lngFutures2Row, lngATM, lngBand, lngStep, lngOverlap)

Finally:
Application.Calculation = lngCalc
Application.ScreenUpdating = True

If Err.Number <> 0 Then
    MsgBox "エラーが発生しました: " & Err.Description & vbCrLf & "マーケットスピードⅡ(RSS)にログインしているか確認してください"
Else
    MsgBox "先物・オプション銘柄を書き込みました: " & lngWritten & " 件" & vbCrLf & _
           "1限 " & strYYMM1 & " / 2限 " & strYYMM2 & " / ATM " & lngATM & " ±" & lngBand
End If

End Sub

Private Sub WriteHeaders(ws As Worksheet)

Dim varJP As Variant
Dim varEN As Variant

varJP = Array("銘柄コード", "銘柄名称", "取引単位", "限月", "CP区分", "権利行使価格", "売買開始日", "売買最終日", _
              "最良売気配値1", "最良売気配数量1", "最良買気配値1", "最良買気配数量1", "現在値", "出来高", "売買代金", _
              "始値", "高値", "安値", "前日終値", "建玉")
varEN = Array("Symbol", "SymbolName", "TradingUnit", "DerivMonth", "PutOrCall", "StrikePrice", "TradeStart", "TradeEnd", _
              "Sell1.Price", "Sell1.Qty", "Buy1.Price", "Buy1.Qty", "CurrentPrice", "TradingVolume", "TradingValue", _
              "OpeningPrice", "HighPrice", "LowPrice", "PreviousClose", "OpenInterest")

With ws
    .Cells(lngHeaderRow, lngCallPacketColAN).Value = "Call"
    .Cells(lngHeaderRow, lngPutPacketColBH).Value = "Put"
    .Range(.Cells(lngHeaderRow + 1, lngCallPacketColAN), .Cells(lngHeaderRow + 1, lngCallPacketColAN + lngPacketCols - 1)).Value = varJP
    .Range(.Cells(lngHeaderRow + 2, lngCallPacketColAN), .Cells(lngHeaderRow + 2, lngCallPacketColAN + lngPacketCols - 1)).Value = varEN
    .Range(.Cells(lngHeaderRow + 1, lngPutPacketColBH), .Cells(lngHeaderRow + 1, lngPutPacketColBH + lngPacketCols - 1)).Value = varJP
    .Range(.Cells(lngHeaderRow + 2, lngPutPacketColBH), .Cells(lngHeaderRow + 2, lngPutPacketColBH + lngPacketCols - 1)).Value = varEN
End With

End Sub

Private Sub WriteIndexRow(ws As Worksheet, lngRow As Long, strIndex As String, strDerivMonth As String)

Dim strFunc As String
strFunc = "=RssIndexMarket(""" & strIndex & ""","

With ws
    .Cells(lngRow, lngCallPacketColAN).Value = strFunc & """指標コード"")"
    .Cells(lngRow, lngCallPacketColAN + 1).Value = strFunc & """指標名称"")"
    .Cells(lngRow, lngCallPacketColAN + 2).Value = 1
    .Cells(lngRow, lngCallPacketColAN + 3).Value = strDerivMonth
    .Cells(lngRow, lngCallPacketColAN + 4).Value = "V"
    .Cells(lngRow, lngCallPacketColAN + 5).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 6).Value = ""
    .Cells(lngRow, lngCallPacketColAN + 7).Value = "2026/02/12"
    .Cells(lngRow, lngCallPacketColAN + 8).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 9).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 10).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 11).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 12).Value = strFunc & """現在値"")"
    .Cells(lngRow, lngCallPacketColAN + 13).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 14).Value = 0
    .Cells(lngRow, lngCallPacketColAN + 15).Value = strFunc & """始値"")"
    .Cells(lngRow, lngCallPacketColAN + 16).Value = strFunc & """高値"")"
    .Cells(lngRow, lngCallPacketColAN + 17).Value = strFunc & """安値"")"
    .Cells(lngRow, lngCallPacketColAN + 18).Value = strFunc & """前日終値"")"
    .Cells(lngRow, lngCallPacketColAN + 19).Value = 0      '指標に建玉は無い
End With

End Sub

'1限/2限 先物(ミニ) を AN:BF に書き込む。書き込んだ件数を返す
Private Function WriteFutureRow(ws As Worksheet, lngRow As Long, strYYMM As String) As Long

Dim strRSSCode As String

strRSSCode = GetRSSCode("N225MF", strYYMM)
If strRSSCode = "" Then Exit Function

Call WritePacket(ws, lngRow, lngCallPacketColAN, strRSSCode, 5, strYYMM, "F", 0, _
                 "=RssFOPMarket(" & strRSSCode & ",""売買最終日"")")
WriteFutureRow = 1

End Function

'1限月分の Call (ATM-重複幅 以上) と Put (ATM+重複幅 以下) を書き込む。書き込んだ件数を返す
Private Function WriteOptionRows(ws As Worksheet, lngStartRow As Long, strYYMM As String, strTradeEnd As String, _
                                 lngATM As Long, lngBand As Long, lngStep As Long, lngOverlap As Long) As Long

Dim lngStrike As Long
Dim lngRow As Long
Dim strRSSCode As String
Dim lngWritten As Long

lngRow = lngStartRow
For lngStrike = lngATM - lngBand To lngATM + lngBand Step lngStep
    If lngStrike >= lngATM - lngOverlap Then
        strRSSCode = GetRSSCode("N225OP", strYYMM, 1, lngStrike)
        If strRSSCode <> "" Then
            Call WritePacket(ws, lngRow, lngCallPacketColAN, strRSSCode, 1, strYYMM, "C", lngStrike, strTradeEnd)
            lngWritten = lngWritten + 1
        End If
    End If
    If lngStrike <= lngATM + lngOverlap Then
        strRSSCode = GetRSSCode("N225OP", strYYMM, 2, lngStrike)
        If strRSSCode <> "" Then
            Call WritePacket(ws, lngRow, lngPutPacketColBH, strRSSCode, 1, strYYMM, "P", lngStrike, strTradeEnd)
            lngWritten = lngWritten + 1
        End If
    End If
    lngRow = lngRow + 1
Next

WriteOptionRows = lngWritten

End Function

'RssFOPCode で銘柄コードを取得。取得できない場合は ""
Private Function GetRSSCode(strProduct As String, strYYMM As String, Optional lngCP As Long = 0, Optional lngStrike As Long = 0) As String

Dim varCode As Variant

On Error Resume Next
If lngCP = 0 Then
    varCode = Application.Run("RssFOPCode", strProduct, "20" & strYYMM)
Else
    varCode = Application.Run("RssFOPCode", strProduct, "20" & strYYMM, lngCP, lngStrike)
End If
If Err.Number <> 0 Then
    Err.Clear
    Exit Function
End If
On Error GoTo 0

If IsError(varCode) Then Exit Function
If Not IsNumeric(varCode) Then Exit Function
GetRSSCode = CStr(varCode)

End Function

Private Sub WritePacket(ws As Worksheet, lngRow As Long, lngCol As Long, strRSSCode As String, lngUnit As Long, _
                        strYYMM As String, strCP As String, lngStrike As Long, strTradeEnd As String)

Dim strFunc As String
strFunc = "=RssFOPMarket(" & strRSSCode & ","

With ws
    .Cells(lngRow, lngCol).Value = strRSSCode
    .Cells(lngRow, lngCol + 1).Value = strFunc & """銘柄名称"")"
    .Cells(lngRow, lngCol + 2).Value = lngUnit
    .Cells(lngRow, lngCol + 3).Value = Left(strYYMM, 2) & "-" & Right(strYYMM, 2)
    .Cells(lngRow, lngCol + 4).Value = strCP
    .Cells(lngRow, lngCol + 5).Value = lngStrike
    .Cells(lngRow, lngCol + 6).Value = ""
    .Cells(lngRow, lngCol + 7).Value = strTradeEnd
    .Cells(lngRow, lngCol + 8).Value = strFunc & """最良売気配値1"")"
    .Cells(lngRow, lngCol + 9).Value = strFunc & """最良売気配数量1"")"
    .Cells(lngRow, lngCol + 10).Value = strFunc & """最良買気配値1"")"
    .Cells(lngRow, lngCol + 11).Value = strFunc & """最良買気配数量1"")"
    .Cells(lngRow, lngCol + 12).Value = strFunc & """現在値"")"
    .Cells(lngRow, lngCol + 13).Value = strFunc & """出来高"")"
    .Cells(lngRow, lngCol + 14).Value = strFunc & """売買代金"")"
    .Cells(lngRow, lngCol + 15).Value = strFunc & """始値"")"
    .Cells(lngRow, lngCol + 16).Value = strFunc & """高値"")"
    .Cells(lngRow, lngCol + 17).Value = strFunc & """安値"")"
    .Cells(lngRow, lngCol + 18).Value = strFunc & """前日終値"")"
    .Cells(lngRow, lngCol + 19).Value = strFunc & """" & strOpenInterestField & """)"
End With

End Sub

'いまシートにある行だけに建玉残高の列(Call BG / Put CA)を足す。
'銘柄コードを引き直さないので、ATM や範囲を変えずにすぐ試せる。
'WriteFutureOptionSymbols を実行し直す場合は、こちらは不要。
'blnQuiet: True なら終了メッセージを出さない（外から呼ぶとき用）
Public Sub AddOpenInterestColumns(Optional blnQuiet As Boolean = False)

Dim ws As Worksheet
Dim lngRow As Long
Dim lngWritten As Long
Dim lngCalc As Long

Set ws = GetConfigSheet()
If ws Is Nothing Then
    MsgBox "設定シートが見つかりません (" & strConfigSheetName & ")"
    Exit Sub
End If

lngCalc = Application.Calculation
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
On Error GoTo Finally

Call WriteHeaders(ws)

For lngRow = lngNVIRow To lngMaxRow
    lngWritten = lngWritten + WriteOpenInterestCell(ws, lngRow, lngCallPacketColAN)
    lngWritten = lngWritten + WriteOpenInterestCell(ws, lngRow, lngPutPacketColBH)
Next

Finally:
Application.Calculation = lngCalc
Application.ScreenUpdating = True

If blnQuiet Then Exit Sub
If Err.Number <> 0 Then
    MsgBox "エラーが発生しました: " & Err.Description
Else
    MsgBox "建玉の列を書き込みました: " & lngWritten & " 件" & vbCrLf & _
           "項目名: " & strOpenInterestField & " (Call BG / Put CA)"
End If

End Sub

'1セル分の建玉残高を書く。銘柄コードが無い行は何もしない。書いたら 1 を返す
Private Function WriteOpenInterestCell(ws As Worksheet, lngRow As Long, lngCol As Long) As Long

Dim varCode As Variant
Dim strRSSCode As String

varCode = ws.Cells(lngRow, lngCol).Value
If IsError(varCode) Then Exit Function              'RSS未接続で #N/A などの場合
If IsEmpty(varCode) Then Exit Function
strRSSCode = Trim(CStr(varCode))
If strRSSCode = "" Then Exit Function
If Not IsNumeric(strRSSCode) Then Exit Function     '指標行(RssIndexMarket)は対象外

ws.Cells(lngRow, lngCol + 19).Value = _
    "=RssFOPMarket(" & strRSSCode & ",""" & strOpenInterestField & """)"
WriteOpenInterestCell = 1

End Function

'設定シートを返す。見つからなければ Nothing
Private Function GetConfigSheet() As Worksheet

Dim ws As Worksheet

For Each ws In ThisWorkbook.Worksheets
    If ws.Name = strConfigSheetName Then
        Set GetConfigSheet = ws
        Exit Function
    End If
Next
For Each ws In ThisWorkbook.Worksheets
    If Left(ws.Name, Len(strConfigSheetPrefix)) = strConfigSheetPrefix Then
        Set GetConfigSheet = ws
        Exit Function
    End If
Next

End Function

Private Function IsYYMM(strValue As String) As Boolean

IsYYMM = False
If Len(strValue) <> 4 Then Exit Function
If Not IsNumeric(strValue) Then Exit Function
If CLng(Right(strValue, 2)) < 1 Or CLng(Right(strValue, 2)) > 12 Then Exit Function
IsYYMM = True

End Function

Private Function IsPositiveNumber(varValue As Variant) As Boolean

IsPositiveNumber = False
If IsError(varValue) Then Exit Function
If IsEmpty(varValue) Then Exit Function
If Not IsNumeric(varValue) Then Exit Function
IsPositiveNumber = (varValue > 0)

End Function
