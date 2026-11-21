Private Sub Workbook_BeforeClose(Cancel As Boolean)

    ActiveWindow.DisplayHeadings = True
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayFormulas = True
    ThisWorkbook.Save

End Sub


Private Sub Workbook_Open()

    frmAdmin.Show
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.DisplayFormulas = False
    ActiveWindow.DisplayGridlines = False
    
End Sub
