Private Sub Workbook_BeforeClose(Cancel As Boolean)
Dim i As Integer
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.EnableEvents = False

'Sheets(1).ToggleButton1.Value = False
'For i = 0 To Sheets(1).ListBox1.ListCount
'Sheets(1).ListBox1.Selected(i) = False
'Next

Application.EnableEvents = True
Application.Calculation = xlCalculationAutomatic
Application.ScreenUpdating = True
ThisWorkbook.Save
End Sub

Private Sub Workbook_Open()
Worksheets("Form").Activate
'Application.Visible = False
Formulir.Show
End Sub
