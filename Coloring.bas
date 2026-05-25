/clAttribute VB_Name = "Coloring"
Option Explicit


Public Sub ImportNewestDataFromTemp()

    Dim folderPath As String
    Dim fileName As String
    Dim newestFile As String
    Dim newestDate As Date
    
    Dim srcWb As Workbook
    Dim srcWs As Worksheet
    Dim dstWs As Worksheet
    
    Dim lastRow As Long
    Dim srcRange As Range
    Dim dstStartCell As Range
    
    On Error GoTo ErrorHandler
    
    folderPath = "C:\temp\"
    
    Set dstWs = ThisWorkbook.Worksheets("0001")
    Set dstStartCell = dstWs.Range("A4")
    
    'Find the newest Excel file in C:\temp
    fileName = Dir(folderPath & "*.xls*")
    
    Do While fileName <> ""
        If folderPath & fileName <> ThisWorkbook.FullName Then
            If FileDateTime(folderPath & fileName) > newestDate Then
                newestDate = FileDateTime(folderPath & fileName)
                newestFile = folderPath & fileName
            End If
        End If
        fileName = Dir
    Loop
    
    If newestFile = "" Then
        MsgBox "No Excel files were found in C:\temp.", vbExclamation
        Exit Sub
    End If
    
    application.ScreenUpdating = False
    application.DisplayAlerts = False
    
    Set srcWb = Workbooks.Open(newestFile, ReadOnly:=True)
    Set srcWs = srcWb.Worksheets("DATA")
    
    lastRow = srcWs.Cells(srcWs.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 1 Then
        MsgBox "The DATA sheet in the newest workbook is empty.", vbExclamation
        srcWb.Close SaveChanges:=False
        GoTo SafeExit
    End If
    
    Set srcRange = srcWs.Range("A1:N" & lastRow)
    
    'Clear old data in destination area
    dstWs.Range("A4:N" & dstWs.Rows.Count).ClearContents
    
    'Paste values starting at A4
    dstStartCell.Resize(srcRange.Rows.Count, srcRange.Columns.Count).Value = srcRange.Value
    
    srcWb.Close SaveChanges:=False
    
    

SafeExit:
    application.ScreenUpdating = True
    application.DisplayAlerts = True
    Exit Sub

ErrorHandler:
    On Error Resume Next
    If Not srcWb Is Nothing Then
        srcWb.Close SaveChanges:=False
    End If
    application.ScreenUpdating = True
    application.DisplayAlerts = True
    MsgBox "Error: " & Err.Description, vbCritical

End Sub
Public Sub Version2_Formatting()

    Dim folderPath As String
    Dim fileName As String
    Dim newestFile As String
    Dim newestDate As Date
    
    Dim srcWb As Workbook
    Dim srcWs As Worksheet
    Dim dstWs As Worksheet
    
    Dim lastRow As Long
    Dim srcRange As Range
    Dim dstStartCell As Range
    
    On Error GoTo ErrorHandler
    
    folderPath = "C:\temp\"
    
    Set dstWs = ThisWorkbook.Worksheets("0001")
    Set dstStartCell = dstWs.Range("A4")
    
    'Find the newest Excel file in C:\temp
    fileName = Dir(folderPath & "*.xls*")
    
    Do While fileName <> ""
        If folderPath & fileName <> ThisWorkbook.FullName Then
            If FileDateTime(folderPath & fileName) > newestDate Then
                newestDate = FileDateTime(folderPath & fileName)
                newestFile = folderPath & fileName
            End If
        End If
        fileName = Dir
    Loop
    
    If newestFile = "" Then
        MsgBox "No Excel files were found in C:\temp.", vbExclamation
        Exit Sub
    End If
    
    application.ScreenUpdating = False
    application.DisplayAlerts = False
    
    Set srcWb = Workbooks.Open(newestFile, ReadOnly:=True)
    Set srcWs = srcWb.Worksheets("DATA")
    
    lastRow = srcWs.Cells(srcWs.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 1 Then
        MsgBox "The DATA sheet in the newest workbook is empty.", vbExclamation
        srcWb.Close SaveChanges:=False
        GoTo SafeExit
    End If
    
    Set srcRange = srcWs.Range("A3:BD" & lastRow)
    
    'Clear old data in destination area
    dstWs.Range("A4:BD" & dstWs.Rows.Count).ClearContents
    
    'Paste values starting at A4
    dstStartCell.Resize(srcRange.Rows.Count, srcRange.Columns.Count).Value = srcRange.Value
    
    srcWb.Close SaveChanges:=False
    
    

SafeExit:
    application.ScreenUpdating = True
    application.DisplayAlerts = True
    Exit Sub

ErrorHandler:
    On Error Resume Next
    If Not srcWb Is Nothing Then
        srcWb.Close SaveChanges:=False
    End If
    application.ScreenUpdating = True
    application.DisplayAlerts = True
    MsgBox "Error: " & Err.Description, vbCritical

End Sub


Public Sub KeepOnlyOpenRows_0001()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Worksheets("0001")
    
    lastRow = ws.Cells(ws.Rows.Count, "K").End(xlUp).Row
    
    If lastRow < 5 Then
        MsgBox "No data found in column K from row 5 downward.", vbExclamation
        Exit Sub
    End If
    
    application.ScreenUpdating = False
    application.Calculation = xlCalculationManual
    application.EnableEvents = False
    
    'Loop from bottom to top so row deletions do not skip rows
    For i = lastRow To 5 Step -1
        If UCase(Trim(ws.Cells(i, "K").Value)) <> "OPEN" Then
            ws.Rows(i).Delete
        End If
    Next i
    
    

SafeExit:
    application.ScreenUpdating = True
    application.Calculation = xlCalculationAutomatic
    application.EnableEvents = True
    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
    Resume SafeExit

End Sub



Public Sub FormatRangeYellowWithBorders_0001()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Worksheets("0001")
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 4 Then
        MsgBox "No data found to format from A4:AN.", vbExclamation
        Exit Sub
    End If
    
    Set rng = ws.Range("A4:N4")
    
    application.ScreenUpdating = False
    
    With rng
        .Interior.Color = RGB(255, 255, 0)
        
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    End With
    

SafeExit:
    application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    application.ScreenUpdating = True
    

End Sub
Public Sub Version2_FormatRangeYellowWithBorders_0001()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Worksheets("0001")
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 4 Then
        MsgBox "No data found to format from A4:AN.", vbExclamation
        Exit Sub
    End If
    
    Set rng = ws.Range("A4:BD4")
    
    application.ScreenUpdating = False
    
    With rng
        .Interior.Color = RGB(255, 255, 0)
        
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    End With
    

SafeExit:
    application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    application.ScreenUpdating = True
    

End Sub


Public Sub ClearData_0001()

    Dim ws As Worksheet
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Worksheets("0001")
    
    ws.Range("A4:BE" & ws.Rows.Count).Clear
    
    
    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical

End Sub

Public Sub Version2_ClearData_0001()

    Dim ws As Worksheet
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Worksheets("0001")
    
    ws.Range("A4:BD" & ws.Rows.Count).Clear
    
    
    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical

End Sub

