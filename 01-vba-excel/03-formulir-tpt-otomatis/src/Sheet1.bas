Private Sub bukaform_Click()
Formulir.Show
End Sub

Private Sub hapusdata_Click()
Dim X As Range
Set X = Cells(Rows.Count, "K").End(xlUp)

If X.Value = "NPWP" Then
Exit Sub
Else
Range("K4", "M" & X.Row).ClearContents
End If
End Sub

Private Sub ListBox1_Click()
On Error Resume Next
If ToggleButton1.Value = True Then
    For i = 2 To Sheets.Count
    Sheets(i).TextBox1.Value = Sheets(1).Range("AB1").Value
    Next i
Else
    For i = 2 To Sheets.Count
    Sheets(i).TextBox1.Value = vbNullString
    Next i
End If
End Sub

Private Sub Masukkansheets_Click()
ActiveSheet.Unprotect Password:=””
Dim X As Worksheet
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Range("A1").Copy
    Range("A3:C40, N3:Q20").Select
    Selection.PasteSpecial Paste:=xlPasteFormats ', Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Selection.ClearContents
Range("A3").Select
For i = 2 To Sheets.Count
Selection.Offset(i - 2, 0).Value = Sheets(i).Name
Next i
Call lagi
Call sheetasli
Application.Calculation = xlCalculationAutomatic
Application.ScreenUpdating = True
ActiveSheet.Protect Password:=””
End Sub

Sub lagi() 'rumus berhasil rebih ringkas dari yang diatas untuk hapus cell badan dan border dan fill color
last = Range("A9999").End(xlUp).Row
For i = last To 3 Step -1
    If Right((Cells(i, "A").Value), 5) = "Badan" Then 'hapus row yang ada kata "badan"
        Cells(i, "A").Delete
    ElseIf Right((Cells(i, "A").Value), 2) = "IP" Then 'hapus row yang ada kata "IP"
        Cells(i, "A").Delete
    ElseIf Left((Cells(i, "A").Value), 5) = "Lamp." Then 'hapus row yang ada kata "Lamp."
        Cells(i, "A").Copy
        Call pindahlampiran
        Cells(i, "A").Delete
    End If
Next i
UsedRange.Replace What:=" OP", Replacement:=vbNullString
With Range("A3:C" & Cells(Rows.Count, 1).End(xlUp).Row)
    .BorderAround LineStyle:=xlContinuous, Weight:=xlThick
    .Interior.ColorIndex = 6
End With
With Range("N3:Q" & Cells(Rows.Count, 14).End(xlUp).Row)
    .BorderAround LineStyle:=xlContinuous, Weight:=xlThick
    .Interior.ColorIndex = 6
End With

End Sub

'Sub masuksheet()
'For i = 2 To Sheets.Count
'    Selection.Offset(i - 1, 0) = Sheets(i).Name
'Next i
'End Sub

Private Sub ToggleButton1_Click() 'toggle aktif/non aktif untuk inputan npwp
On Error GoTo line
If ToggleButton1.Value = True Then
    For i = 2 To Sheets.Count
    Sheets(i).TextBox1.Value = Sheets(1).Range("AB1").Value
    Next i
Else
    For i = 2 To Sheets.Count
    Sheets(i).TextBox1.Value = vbNullString
    Next i
End If
line:
End Sub
