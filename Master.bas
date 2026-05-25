Attribute VB_Name = "Master"
Public Sub Masterall_Report()
Call ClearData_0001
Call Run_ZDSO_PMT_REP
Call ImportNewestDataFromTemp
Call KeepOnlyOpenRows_0001
Call FormatRangeYellowWithBorders_0001
End Sub


Public Sub Masterversion2()
Call Version2_ClearData_0001
Call Run_ZRFARDUEITEM_02
Call Version2_Formatting
Call Version2_FormatRangeYellowWithBorders_0001
End Sub

Public Sub Master_Email_sender()
Call CreateOverdueInvoiceEmails_2
Call color_row
End Sub

