







Private Sub Workbook_BeforeClose(Cancel As Boolean)

'Application.DisplayFormulaBar = True

'Application.DisplayStatusBar = True

'ActiveWindow.DisplayWorkbookTabs = True

'ActiveWindow.DisplayHeadings = True

'Application.ExecuteExcel4Macro "show.toolbar(""Ribbon"",True)"

ActiveWorkbook.Save

End Sub

Private Sub Workbook_Open()

'Sheets("nominal sama").Activate

'Application.DisplayFormulaBar = False

'Application.DisplayStatusBar = False

'ActiveWindow.DisplayHeadings = False

'ActiveWindow.DisplayWorkbookTabs = False

'Application.ExecuteExcel4Macro "show.toolbar(""Ribbon"",False)"

'NoSelection:

End Sub

