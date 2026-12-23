








Private Sub CommandButton1_Click()

Sheets("nominal beda2").Select

End Sub



Private Sub Worksheet_Activate()

ThisWorkbook.Unprotect

Sheets("nominal sama").Select

'ActiveWindow.DisplayHeadings = False

Range("J8, J10").Select

Selection.ClearContents

ThisWorkbook.Protect

End Sub

