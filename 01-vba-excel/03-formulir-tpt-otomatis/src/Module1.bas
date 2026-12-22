Sub Home()
Worksheets("Form").Activate
Formulir.Show
End Sub

Sub button3_click()
Dim answer As Integer
answer = MsgBox("Formulir akan dicetak, pastikan ukuran kertas sesuai!", vbInformation + vbOKCancel + vbDefaultButton2, "Perhatian")
If answer = vbOK Then
ActiveSheet.PrintOut
Else:
Exit Sub
End If
End Sub

Sub sheetasli() 'nama semua sheet utuh sesuai index
Worksheets(1).Range("AM2").Select
For i = 1 To Worksheets.Count
    With Selection
        .Value = Worksheets(i).Name
        .Offset(1, 0).Select
        .Offset(0, -1).Value = i 'penomoran
    End With
Next i

End Sub

