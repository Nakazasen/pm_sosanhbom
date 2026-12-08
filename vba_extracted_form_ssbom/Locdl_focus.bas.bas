Attribute VB_Name = "Locdl_focus"
Private Sub FilterCTTTTotal(ByVal ws As Worksheet)
    Dim lrTotal As Long
    Dim lrPivot As Long
    Dim colArr As Variant
    Dim colName As Variant
    Dim lrCol As Long

    ws.Select
    ws.Columns("A:B").ColumnWidth = 24

    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    On Error GoTo 0

    lrTotal = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    lrPivot = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lrPivot > lrTotal Then lrTotal = lrPivot
    If lrTotal < 2000 Then lrTotal = 2000

    colArr = Array("C", "D", "E", "F", "G", "H", "I", "J")
    For Each colName In colArr
        lrCol = ws.Cells(ws.Rows.Count, CStr(colName)).End(xlUp).Row
        If lrCol < lrTotal And ws.Range(CStr(colName) & "3").HasFormula Then
            ws.Range(CStr(colName) & "3").AutoFill Destination:=ws.Range(CStr(colName) & "3:" & CStr(colName) & lrTotal)
        End If
    Next colName

    On Error Resume Next
    ws.Range("$C$1:$K$" & lrTotal).AutoFilter Field:=2, Criteria1:="=NG"
    On Error GoTo 0
End Sub

Sub locdl_ss_cttt()
Call Focus(True)
    tenwbth = ActiveWorkbook.Name
    Set wbth = Workbooks(tenwbth)
    duongdan = wbth.Path
    Set ws_Cttt = wbth.Sheets("CTTT")
    Set ws_Plm = wbth.Sheets("PLM")
    Set ws_R3 = wbth.Sheets("R3")
    Set ws_cttt_total = wbth.Sheets("CTTT_Total")
    Set ws_Tongket = wbth.Sheets("Tongket")
    On Error Resume Next
    ws_Cttt.ShowAllData
    ws_Cttt.Range("$A$2:$Y$5000").AutoFilter Field:=18, Criteria1:="=NG", _
        Operator:=xlOr, Criteria2:="=#N/A"
        ws_Plm.Select
    On Error Resume Next
    ws_Plm.ShowAllData
        ws_Plm.Range("A1:S1").Select
        Selection.AutoFilter
'        ws_Plm.Range("A1:S1").AutoFilter Field:=5, Criteria1:="<>0"
        ws_Plm.Range("A1:S1").AutoFilter Field:=14, Criteria1:="#N/A"
'        ws_Plm.Range("A1:S1").AutoFilter Field:=15, Criteria1:="="
'        ws_Plm.Range("A1:S1").AutoFilter Field:=16, Criteria1:="="
    Call FilterCTTTTotal(ws_cttt_total)
'    wb_Bom.Close True
    On Error Resume Next
    ThisWorkbook.RefreshAll
    ws_Cttt.Activate
    CreateObject("WScript.Shell").Popup ChrW(272) & ChrW(227) & " l" & ChrW(7885) & "c d" & ChrW(7919) & " li" & ChrW(7879) & "u c" & ChrW(7847) & "n so s" & ChrW(225) & "nh trong sheet_CTTT_BOM_Total", , "Th" & ChrW(244) & "ng b" & ChrW(225) & "o ho" & ChrW(224) & "n th" & ChrW(224) & "nh", 0 + 64
Call Focus(False)
End Sub

Sub locdl_ss_plm()
Call Focus(True)
    tenwbth = ActiveWorkbook.Name
    Set wbth = Workbooks(tenwbth)
    duongdan = wbth.Path
    Set ws_Cttt = wbth.Sheets("CTTT")
    Set ws_Plm = wbth.Sheets("PLM")
    Set ws_R3 = wbth.Sheets("R3")
    Set ws_cttt_total = wbth.Sheets("CTTT_Total")
    Set ws_Tongket = wbth.Sheets("Tongket")
    On Error Resume Next
    ws_Cttt.ShowAllData
    ws_Cttt.Range("$A$2:$Y$5000").AutoFilter Field:=18, Criteria1:="=NG", _
        Operator:=xlOr, Criteria2:="=#N/A"
        ws_Plm.Select
     On Error Resume Next
     ws_Plm.ShowAllData
        ws_Plm.Range("A1:S1").Select
        Selection.AutoFilter
'        ws_Plm.Range("A1:S1").AutoFilter Field:=5, Criteria1:="<>0"
        ws_Plm.Range("A1:S1").AutoFilter Field:=14, Criteria1:="#N/A"
'        ws_Plm.Range("A1:S1").AutoFilter Field:=15, Criteria1:="="
'        ws_Plm.Range("A1:S1").AutoFilter Field:=16, Criteria1:="="
    Call FilterCTTTTotal(ws_cttt_total)
'    wb_Bom.Close True
  On Error Resume Next
    ThisWorkbook.RefreshAll
    ws_Plm.Activate
    CreateObject("WScript.Shell").Popup ChrW(272) & ChrW(227) & " l" & ChrW(7885) & "c d" & ChrW(7919) & " li" & ChrW(7879) & "u c" & ChrW(7847) & "n so s" & ChrW(225) & "nh trong sheet_CTTT_BOM_Total", , "Th" & ChrW(244) & "ng b" & ChrW(225) & "o ho" & ChrW(224) & "n th" & ChrW(224) & "nh", 0 + 64
Call Focus(False)
End Sub

Sub locdl_ss_total()
Call Focus(True)
    tenwbth = ActiveWorkbook.Name
    Set wbth = Workbooks(tenwbth)
    duongdan = wbth.Path

    Set ws_Cttt = wbth.Sheets("CTTT")
    Set ws_Plm = wbth.Sheets("PLM")
    Set ws_R3 = wbth.Sheets("R3")
    Set ws_cttt_total = wbth.Sheets("CTTT_Total")
    Set ws_Tongket = wbth.Sheets("Tongket")
    On Error Resume Next
    ws_Cttt.ShowAllData
    ws_Cttt.Range("$A$2:$Y$5000").AutoFilter Field:=18, Criteria1:="=NG", _
        Operator:=xlOr, Criteria2:="=#N/A"
        ws_Plm.Select
        On Error Resume Next
        ws_Plm.ShowAllData
        ws_Plm.Range("A1:S1").Select
        Selection.AutoFilter
'        ws_Plm.Range("A1:S1").AutoFilter Field:=5, Criteria1:="<>0"
        ws_Plm.Range("A1:S1").AutoFilter Field:=14, Criteria1:="#N/A"
'        ws_Plm.Range("A1:S1").AutoFilter Field:=15, Criteria1:="="
'        ws_Plm.Range("A1:S1").AutoFilter Field:=16, Criteria1:="="
    Call FilterCTTTTotal(ws_cttt_total)
'    wb_Bom.Close True
  On Error Resume Next
    ThisWorkbook.RefreshAll
    ws_cttt_total.Activate
    CreateObject("WScript.Shell").Popup ChrW(272) & ChrW(227) & " l" & ChrW(7885) & "c d" & ChrW(7919) & " li" & ChrW(7879) & "u c" & ChrW(7847) & "n so s" & ChrW(225) & "nh trong sheet_CTTT_BOM_Total", , "Th" & ChrW(244) & "ng b" & ChrW(225) & "o ho" & ChrW(224) & "n th" & ChrW(224) & "nh", 0 + 64
Call Focus(False)
End Sub
Sub Focus(ByVal Flag As Boolean)
    With Application
        .EnableEvents = Not Flag
        .ScreenUpdating = Not Flag
        .Calculation = IIf(Flag, xlCalculationManual, xlCalculationAutomatic)
    End With
End Sub
