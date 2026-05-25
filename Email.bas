Attribute VB_Name = "Email"

Private Function GetSenderByCompanyCode() As String
    Dim code As String
    code = Trim(CStr(ThisWorkbook.Sheets("0001").Range("A3").Value))
    If IsNumeric(code) Then code = Format(CLng(code), "0000")

    Select Case code
        Case "0086", "0087":          GetSenderByCompanyCode = "ar.ksa@sap.com"
        Case "0284", "0285", "0390":  GetSenderByCompanyCode = "ar.southafrica@sap.com"
        Case "0340":                  GetSenderByCompanyCode = "ar.egypt@sap.com"
        Case "0434", "0323":          GetSenderByCompanyCode = "ar.om.bh@sap.com"
        Case "0088":                  GetSenderByCompanyCode = "ar.uae@sap.com"
        Case "0400":                  GetSenderByCompanyCode = "ar.400@sap.com"
        Case "0202", "0377":          GetSenderByCompanyCode = "ar.africa@sap.com"
        Case "0394":                  GetSenderByCompanyCode = "ar.morocco@sap.com"
        Case "0001":                  GetSenderByCompanyCode = "ar.volume.globalcc@sap.com"
        Case Else:                    GetSenderByCompanyCode = ""
    End Select
End Function

Sub CreateOverdueInvoiceEmails()

    Dim wsData      As Worksheet
    Dim wsEmails    As Worksheet
    Dim outlookApp  As Object
    Dim outlookMail As Object
    Dim lastRow     As Long
    Dim lastRowEml  As Long
    Dim i           As Long
    Dim emailCount  As Integer

    Dim bpInvoices  As Object
    Dim bpCompCode  As Object
    Dim emailLookup As Object

    Dim bp          As String
    Dim tableRow    As String
    Dim compCode    As String
    Dim recipient   As String

    Set wsData = ThisWorkbook.Sheets("0001")
    Set wsEmails = ThisWorkbook.Sheets("Emails")
    Set bpInvoices = CreateObject("Scripting.Dictionary")
    Set bpCompCode = CreateObject("Scripting.Dictionary")
    Set emailLookup = CreateObject("Scripting.Dictionary")

    ' -- 1. Build email lookup from sheet "Emails" (A = company code, B = email) --
    lastRowEml = wsEmails.Cells(wsEmails.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRowEml
        compCode = Trim(CStr(wsEmails.Cells(i, "A").Value))
        If compCode <> "" And Not emailLookup.Exists(compCode) Then
            emailLookup.Add compCode, Trim(CStr(wsEmails.Cells(i, "B").Value))
        End If
    Next i

    ' -- 2. Collect unique business partners and their invoice rows -----------
    lastRow = wsData.Cells(wsData.Rows.Count, "F").End(xlUp).Row

    For i = 5 To lastRow
        bp = Trim(CStr(wsData.Cells(i, "F").Value))
        If bp = "" Then GoTo NextRow

        tableRow = "<tr>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:180px;text-align:left;'>" & wsData.Cells(i, "E").Value & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:left;'>" & Format(wsData.Cells(i, "L").Value, "DD.MM.YYYY") & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:left;'>" & Format(wsData.Cells(i, "H").Value, "#,##0.00") & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:90px;text-align:left;'>EUR</td>" & _
                   "</tr>"

        If Not bpInvoices.Exists(bp) Then
            bpInvoices.Add bp, tableRow
            bpCompCode.Add bp, Trim(CStr(wsData.Cells(i, "A").Value))
        Else
            bpInvoices(bp) = bpInvoices(bp) & tableRow
        End If
NextRow:
    Next i

    ' -- 3. Create one e-mail per business partner (max 2 for testing) --------
    On Error Resume Next
    Set outlookApp = GetObject(, "Outlook.Application")
    On Error GoTo 0
    If outlookApp Is Nothing Then
        Set outlookApp = CreateObject("Outlook.Application")
        Application.Wait Now + TimeValue("00:00:05")
    End If
    emailCount = 0

    Dim key         As Variant
    Dim subject     As String
    Dim body        As String
    Dim table       As String
    Dim headerStyle As String

    headerStyle = "border:1px solid #003366;padding:10px 20px;font-size:14pt;" & _
                  "background-color:#003366;color:#FFFFFF;text-align:left;"

    For Each key In bpInvoices.Keys

        If emailCount >= 2 Then Exit For

        compCode = bpCompCode(key)
        subject = "SAP - Overdue invoices & inquiries - " & key

        If emailLookup.Exists(compCode) Then
            recipient = emailLookup(compCode)
        Else
            recipient = ""
        End If

        table = "<table style='border-collapse:collapse;font-family:Calibri;margin:0 auto;'>" & _
                "<thead>" & _
                    "<tr>" & _
                        "<th style='" & headerStyle & "min-width:180px;'>Invoice</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Date</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Amount</th>" & _
                        "<th style='" & headerStyle & "min-width:90px;'>Currency</th>" & _
                    "</tr>" & _
                "</thead>" & _
                "<tbody>" & bpInvoices(key) & "</tbody>" & _
                "</table>"

        body = "<html><body style='font-family:Calibri;font-size:18pt;'>" & _
               "<p>Dear sir or madame,</p>" & _
               "<p>I hope you are doing well.</p>" & _
               "<p>I kindly ask you to provide us information on the overdue invoice</p>" & _
               table & _
               "<p>Thank you for your cooperation & support.</p>" & _
               "<p>Kind regards,</p>" & _
               "</body></html>"

        Set outlookMail = outlookApp.CreateItem(0)
        With outlookMail
            .To = recipient
            .subject = subject
            .HTMLBody = body
            Dim sender1 As String
            sender1 = GetSenderByCompanyCode()
            If sender1 <> "" Then .SentOnBehalfOfName = sender1
            .Display
        End With

        emailCount = emailCount + 1
    Next key



    Set outlookMail = Nothing
    Set outlookApp = Nothing
    Set bpInvoices = Nothing
    Set bpCompCode = Nothing
    Set emailLookup = Nothing

End Sub
Sub CreateOverdueInvoiceEmails_2()

    Dim wsData      As Worksheet
    Dim wsEmails    As Worksheet
    Dim outlookApp  As Object
    Dim outlookMail As Object
    Dim lastRow     As Long
    Dim lastRowEml  As Long
    Dim i           As Long
    Dim j           As Long
    Dim k           As Long
    Dim emailCount  As Integer
    Dim rowCount    As Long

    Dim emailLookup As Object
    Dim ccInvoices  As Object
    Dim ccBP        As Object
    Dim ccTotal     As Object   ' key = company code, value = running amount sum

    Dim allData()   As Variant
    Dim tempVal     As Variant
    Dim compCode    As String
    Dim recipient   As String
    Dim swapped     As Boolean

    Set wsData = ThisWorkbook.Sheets("0001")
    Set wsEmails = ThisWorkbook.Sheets("Emails")
    Set emailLookup = CreateObject("Scripting.Dictionary")
    Set ccInvoices = CreateObject("Scripting.Dictionary")
    Set ccBP = CreateObject("Scripting.Dictionary")
    Set ccTotal = CreateObject("Scripting.Dictionary")

    ' -- 1. Read Emails sheet ? every company code in A2:A gets an email ------
    lastRowEml = wsEmails.Cells(wsEmails.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRowEml
        compCode = Trim(CStr(wsEmails.Cells(i, "A").Value))
        If compCode <> "" And Not emailLookup.Exists(compCode) Then
            emailLookup.Add compCode, Trim(CStr(wsEmails.Cells(i, "B").Value))
        End If
    Next i

    ' -- 2. Collect matching rows from "0001" into a sortable array -----------
    '        E = Company Code  |  F = Business Partner  |  J = Invoice
    '        R = Posting Date  |  T = Net Due Date       |  S = Days Past Due
    '        U = Amount        |  V = Currency
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    ReDim allData(0 To lastRow, 0 To 7)
    rowCount = 0

    For i = 5 To lastRow
        compCode = Trim(CStr(wsData.Cells(i, "E").Value))
        If compCode = "" Then GoTo NextRow
        If Not emailLookup.Exists(compCode) Then GoTo NextRow

        allData(rowCount, 0) = compCode
        allData(rowCount, 1) = wsData.Cells(i, "J").Value
        allData(rowCount, 2) = wsData.Cells(i, "R").Value          ' Column R - Posting Date
        allData(rowCount, 3) = wsData.Cells(i, "T").Value          ' Column T - Net Due Date
        allData(rowCount, 4) = CDbl(wsData.Cells(i, "S").Value)     ' Column S - Days Past Due
        allData(rowCount, 5) = wsData.Cells(i, "U").Value
        allData(rowCount, 6) = wsData.Cells(i, "V").Value
        allData(rowCount, 7) = Trim(CStr(wsData.Cells(i, "F").Value))
        rowCount = rowCount + 1
NextRow:
    Next i

    If rowCount = 0 Then
        MsgBox "No matching company codes found in sheet 0001.", vbInformation
        Exit Sub
    End If

    ' -- 3. Bubble sort � days past due (col 4) descending ---------------------------
    Do
        swapped = False
        For j = 0 To rowCount - 2
            If CDbl(allData(j, 4)) < CDbl(allData(j + 1, 4)) Then
                For k = 0 To 7
                    tempVal = allData(j, k)
                    allData(j, k) = allData(j + 1, k)
                    allData(j + 1, k) = tempVal
                Next k
                swapped = True
            End If
        Next j
    Loop While swapped

    ' -- 4. Group sorted rows into HTML per company code ----------------------
    Dim tableRow As String
    Dim dpdBg    As String
    Dim amtBg    As String

    For i = 0 To rowCount - 1
        compCode = allData(i, 0)

        ' Days Past Due cell colour
        If CDbl(allData(i, 4)) < 0 Then
            dpdBg = "background-color:#d6f5d6;"
        ElseIf CDbl(allData(i, 4)) > 0 Then
            dpdBg = "background-color:#fad4d4;"
        Else
            dpdBg = ""
        End If

        ' Amount cell colour � independent, based on Amount value itself
        If CDbl(allData(i, 5)) < 0 Then
            amtBg = "background-color:#d6f5d6;"
        ElseIf CDbl(allData(i, 5)) > 0 Then
            amtBg = "background-color:#fad4d4;"
        Else
            amtBg = ""
        End If

        tableRow = "<tr>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:180px;text-align:left;'>" & allData(i, 1) & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:left;'>" & Format(allData(i, 2), "DD.MM.YYYY") & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:left;'>" & Format(allData(i, 3), "DD.MM.YYYY") & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:center;" & dpdBg & "'>" & allData(i, 4) & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:130px;text-align:left;" & amtBg & "'>" & Format(allData(i, 5), "#,##0.##") & "</td>" & _
                   "<td style='border:1px solid #ccc;padding:10px 20px;font-size:14pt;min-width:90px;text-align:left;'>" & allData(i, 6) & "</td>" & _
                   "</tr>"

        If Not ccInvoices.Exists(compCode) Then
            ccInvoices.Add compCode, tableRow
            ccBP.Add compCode, allData(i, 7)
            ccTotal.Add compCode, CDbl(allData(i, 5))
        Else
            ccInvoices(compCode) = ccInvoices(compCode) & tableRow
            ccTotal(compCode) = ccTotal(compCode) + CDbl(allData(i, 5))
        End If
    Next i

    ' -- 5. Create one e-mail per every company code in the Emails sheet -------
    On Error Resume Next
    Set outlookApp = GetObject(, "Outlook.Application")
    On Error GoTo 0
    If outlookApp Is Nothing Then
        Set outlookApp = CreateObject("Outlook.Application")
        Application.Wait Now + TimeValue("00:00:05")
    End If
    emailCount = 0

    Dim key         As Variant
    Dim subject     As String
    Dim body        As String
    Dim table       As String
    Dim headerStyle As String
    Dim totalRow    As String

    headerStyle = "border:1px solid #003366;padding:10px 20px;font-size:14pt;" & _
                  "background-color:#003366;color:#FFFFFF;text-align:left;"

    For Each key In ccInvoices.Keys

        recipient = emailLookup(key)
        subject = "(" & key & ") - SAP - Overdue invoices & inquiries - " & ccBP(key) 'before SAP PUT THE ERP (E5:E)

        totalRow = "<tr>" & _
                   "<td colspan='4' style='border:1px solid #003366;padding:10px 20px;font-size:14pt;font-weight:bold;background-color:#eef2f7;text-align:right;'>Total</td>" & _
                   "<td style='border:1px solid #003366;padding:10px 20px;font-size:14pt;font-weight:bold;background-color:#eef2f7;text-align:left;'>" & Format(ccTotal(key), "#,##0.##") & "</td>" & _
                   "<td style='border:1px solid #003366;padding:10px 20px;font-size:14pt;background-color:#eef2f7;'></td>" & _
                   "</tr>"

        table = "<table style='border-collapse:collapse;font-family:Calibri;margin:0 auto;'>" & _
                "<thead>" & _
                    "<tr>" & _
                        "<th style='" & headerStyle & "min-width:180px;'>Invoice</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Posting Date</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Net Due Date</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Days Past Due</th>" & _
                        "<th style='" & headerStyle & "min-width:130px;'>Amount</th>" & _
                        "<th style='" & headerStyle & "min-width:90px;'>Currency</th>" & _
                    "</tr>" & _
                "</thead>" & _
                "<tbody>" & ccInvoices(key) & totalRow & "</tbody>" & _
                "</table>"

        body = "<html><body style='font-family:Calibri;font-size:14pt;'>" & _
               "<p>Dear Accounts Payable Team,</p>" & _
               "<p>I hope you are doing well.</p>" & _
               "<p>We would appreciate your prompt attention to the outstanding invoice and ask that you share the relevant details with us.</p>" & _
               "<p style='font-size:12pt;color:#555555;margin-bottom:4px;'><b>Color guide:</b></p>" & _
               "<p style='font-size:12pt;color:#555555;margin:2px 0;'><span style='color:#cc0000;font-weight:bold;'>&#9632;</span> <b>Red (Amount column):</b> Indicates an overdue invoice that requires immediate attention.</p>" & _
               "<p style='font-size:12pt;color:#555555;margin:2px 0;'><span style='color:#cc0000;font-weight:bold;'>&#9632;</span> <b>Red (Days Past Due column):</b> Confirms the invoice has exceeded its due date.</p>" & _
               "<p style='font-size:12pt;color:#555555;margin:2px 0;'><span style='color:#2e7d32;font-weight:bold;'>&#9632;</span> <b>Green (Amount column):</b> Represents a credit note - Please look at the information below.</p>" & _
               "<p>We kindly request that you provide the remittance advice for the credit amounts highlighted in green, along with an update on the outstanding invoices marked in red, at your earliest convenience.</p>" & _
               table & _
               "<p>We appreciate your cooperation.</p>" & _
               "<p>Kind regards,</p>" & _
               "</body></html>"

        Set outlookMail = outlookApp.CreateItem(0)
        With outlookMail
            .To = recipient
            .subject = subject
            .HTMLBody = body
            Dim sender2 As String
            sender2 = GetSenderByCompanyCode()
            If sender2 <> "" Then .SentOnBehalfOfName = sender2
            .Display
        End With

        emailCount = emailCount + 1
    Next key



    Set outlookMail = Nothing
    Set outlookApp = Nothing
    Set ccInvoices = Nothing
    Set ccBP = Nothing
    Set ccTotal = Nothing
    Set emailLookup = Nothing

End Sub

Sub color_row()

    Dim wsData      As Worksheet
    Dim wsEmails    As Worksheet
    Dim lastRowEml  As Long
    Dim lastRowData As Long
    Dim i           As Long
    Dim j           As Long
    Dim emailCode   As String
    Dim dataCode    As String

    Set wsData = ThisWorkbook.Sheets("0001")
    Set wsEmails = ThisWorkbook.Sheets("Emails")

    ' -- Build a dictionary of company codes from Emails A2:A --
    Dim lookup As Object
    Set lookup = CreateObject("Scripting.Dictionary")

    lastRowEml = wsEmails.Cells(wsEmails.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowEml
        emailCode = Trim(CStr(wsEmails.Cells(i, "A").Value))
        If emailCode <> "" And Not lookup.Exists(emailCode) Then
            lookup.Add emailCode, True
        End If
    Next i

    ' -- Loop through 0001 E5:E and color matching rows light red --
    lastRowData = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row

    For j = 5 To lastRowData
        dataCode = Trim(CStr(wsData.Cells(j, "E").Value))
        If lookup.Exists(dataCode) Then
            wsData.Rows(j).Interior.Color = RGB(255, 204, 204)  ' light red
            wsData.Cells(j, "N").Value = "Email sent on " & Format(Date, "DD.MM.YYYY")
        End If
    Next j

    Set lookup = Nothing
    MsgBox "Email created, current date labelled and highlighted", vbInformation

End Sub
Sub clear_color_row()

    Dim wsData      As Worksheet
    Dim lastRowData As Long
    Dim j           As Long

    Set wsData = ThisWorkbook.Sheets("0001")

    lastRowData = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row

    ' -- Remove light red color and clear column N for all matching rows --
    For j = 5 To lastRowData
        If wsData.Rows(j).Interior.Color = RGB(255, 204, 204) Then
            wsData.Rows(j).Interior.ColorIndex = xlNone
            wsData.Cells(j, "N").ClearContents
        End If
    Next j

    MsgBox "Previous email notes cleared", vbInformation

End Sub
