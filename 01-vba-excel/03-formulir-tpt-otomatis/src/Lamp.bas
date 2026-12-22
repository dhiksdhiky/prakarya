Private Sub lihatedit_Click()
Dim ws As String
ws = combobox1.Value
If ws = "Pilih lampiran pada dropdown>" Then
MsgBox "Silakan pilih form pada menu dropdown!"
Else:
Worksheets(ws).Activate
Lamp.Hide
Formulir.Hide
End If

End Sub

Private Sub printform_Click()
Dim ws As String, answer As Integer
ws = combobox1.Value
On Error GoTo errhandler
If ws = "Pilih lampiran pada dropdown>" Then
MsgBox "Silakan pilih form pada menu dropdown!"
Else:
answer = MsgBox("Lampiran " & ws & " akan dicetak sebanyak " & TextBox1.Text & " kali, pastikan ukuran kertas sudah sesuai!", vbOKCancel + vbInformation + vbDefaultButton2, "Peringatan")
    If answer = vbOK Then
    Worksheets(ws).PrintOut Copies:=TextBox1.Value, Collate:=True, IgnorePrintAreas:=False
    End If
End If

For i = 2 To Sheets.Count
    If Formulir.TextBox22.Value = "Tidak terdapat data WP yang aktif" Then
    Sheets(i).TextBox1.Value = vbNullString
    ElseIf Formulir.TextBox22.Value = "Input data NPWP terlebih dahulu" Then
    Sheets(i).TextBox1.Value = vbNullString
    Else
    Sheets(i).TextBox1.Text = Formulir.TextBox22.Text
    End If
Next i

errhandler:
Exit Sub

End Sub

Private Sub UserForm_Initialize()
For i = 3 To Sheet1.Range("N9999").End(xlUp).Row
Me.combobox1.AddItem Sheet1.Cells(i, 14).Value
Next i
combobox1.Value = "Pilih lampiran pada dropdown>"
End Sub
