Attribute VB_Name = "ISP"
Option Explicit

Public Sub Run_ZDSO_PMT_REP()


    Dim SapGuiAuto As Object
    Dim sapApp As Object
    Dim connection As Object
    Dim session As Object
    
    Dim ws As Worksheet
    Dim dateLow As String
    Dim dateHigh As String
    Dim bukrs As String
    Dim gjahr As String
    Dim layout As String

    Set ws = ThisWorkbook.Worksheets("0001")

    bukrs = Trim(CStr(ws.Range("A3").Value))
    If IsNumeric(bukrs) Then bukrs = Format(CLng(bukrs), "0000")
    dateLow = GetSapDate(ws.Range("B3"))
    dateHigh = GetSapDate(ws.Range("C3"))
    gjahr = Trim(ws.Range("D3").Text)
    layout = "/TEAM ARIBA"

    If bukrs = "" Or dateLow = "" Or dateHigh = "" Or gjahr = "" Then
        MsgBox "Please fill A3, B3, C3, and D3 before running the macro.", vbExclamation
        Exit Sub
    End If

    On Error GoTo SapError

    Set SapGuiAuto = GetObject("SAPGUI")
    Set sapApp = SapGuiAuto.GetScriptingEngine

    If sapApp Is Nothing Then
        MsgBox "Could not access SAP scripting engine.", vbCritical
        Exit Sub
    End If

    If sapApp.Children.Count = 0 Then
        MsgBox "No SAP connections are open.", vbCritical
        Exit Sub
    End If
    Set connection = sapApp.Children(0)

    If connection.Children.Count = 0 Then
        MsgBox "No SAP session is open in the selected connection.", vbCritical
        Exit Sub
    End If
    Set session = connection.Children(0)

    If session Is Nothing Then
        MsgBox "SAP session could not be created.", vbCritical
        Exit Sub
    End If

    session.findById("wnd[0]").Maximize
    session.findById("wnd[0]/tbar[0]/okcd").Text = "sa38"
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]/usr/ctxtRS38M-PROGRAMM").Text = "ZDSO_PMT_REP"
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]/tbar[1]/btn[8]").press

    session.findById("wnd[0]/usr/ctxtSO_BUDAT-LOW").Text = dateLow
    session.findById("wnd[0]/usr/ctxtSO_BUDAT-HIGH").Text = dateHigh
    session.findById("wnd[0]/usr/ctxtSO_BUKRS-LOW").Text = bukrs
    session.findById("wnd[0]/usr/txtSO_GJAHR-LOW").Text = gjahr
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = layout
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").SetFocus
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").caretPosition = Len(layout)

    session.findById("wnd[0]/tbar[1]/btn[8]").press
    session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").Select
    session.findById("wnd[1]/tbar[0]/btn[20]").press
    session.findById("wnd[1]/tbar[0]/btn[0]").press
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[0]/tbar[0]/btn[3]").press

    Exit Sub

SapError:
    MsgBox "SAP error: " & Err.Description, vbCritical
End Sub

Private Function GetSapDate(ByVal targetCell As Range) As String
    If IsDate(targetCell.Value) Then
        GetSapDate = Format(targetCell.Value, "ddmmyyyy")
    Else
        GetSapDate = Replace(Replace(Trim(targetCell.Text), "/", ""), "-", "")
    End If
End Function

Sub Run_ZRFARDUEITEM_02()

    Dim SapGuiAuto As Object
    Dim sapApp As Object
    Dim connection As Object
    Dim session As Object
    
    On Error GoTo SapError
    
    Set SapGuiAuto = GetObject("SAPGUI")
    Set sapApp = SapGuiAuto.GetScriptingEngine
    
    If sapApp Is Nothing Then
        MsgBox "Could not access SAP scripting engine.", vbCritical
        Exit Sub
    End If
    
    If sapApp.Children.Count = 0 Then
        MsgBox "No SAP connection is open.", vbCritical
        Exit Sub
    End If
    Set connection = sapApp.Children(0)
    
    If connection.Children.Count = 0 Then
        MsgBox "No SAP session is open.", vbCritical
        Exit Sub
    End If
    Set session = connection.Children(0)
    
    If session Is Nothing Then
        MsgBox "SAP session could not be created.", vbCritical
        Exit Sub
    End If
    
    session.findById("wnd[0]").Maximize
    session.findById("wnd[0]/tbar[0]/okcd").Text = "SA38"
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]/usr/ctxtRS38M-PROGRAMM").Text = "ZRFARDUEITEM_02"
    session.findById("wnd[0]/tbar[1]/btn[8]").press
    Dim bukrs As String
    bukrs = Trim(CStr(ThisWorkbook.Sheets("0001").Range("A3").Value))
    If IsNumeric(bukrs) Then bukrs = Format(CLng(bukrs), "0000")
    session.findById("wnd[0]/usr/ctxtS_BUKRS-LOW").Text = bukrs 'sheet 0001 - cell A3
    session.findById("wnd[0]/usr/txtS_YEARB-LOW").Text = "2026"
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/001AGING"
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").SetFocus
    session.findById("wnd[0]/usr/ctxtP_LAYOUT").caretPosition = 9
    session.findById("wnd[0]/tbar[1]/btn[8]").press
    session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").Select
    session.findById("wnd[1]/tbar[0]/btn[20]").press
    session.findById("wnd[1]/tbar[0]/btn[0]").press
    session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").setCurrentCell -1, "ZZ_SEGMENT"
    session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell").selectedRows = "0"
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    
    Exit Sub

SapError:
    MsgBox "SAP error: " & Err.Description, vbCritical

End Sub

