








Private Sub CommandButton1_Click()

Sheets("nominal sama").Select

End Sub



Private Sub Worksheet_Activate()

ThisWorkbook.Unprotect

Sheets("nominal beda2").Select

'ActiveWindow.DisplayHeadings = False

Range("L11").Select

Selection.ClearContents

'MsgBox "Sheet ini digunakan apabila nominal biling berbeda-beda setiap bulan, pastikan kolom nominal perbulan terisi", vbOKOnly, "Klik OK"

ThisWorkbook.Protect

End Sub



