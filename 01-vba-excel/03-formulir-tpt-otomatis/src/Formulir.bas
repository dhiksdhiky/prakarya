Private Sub CommandButton1_Click()
Unload Me
Application.Visible = True
End Sub

Private Sub CommandButton2_Click()
inputmanual.Show
End Sub

Private Sub CommandButton3_Click()
If Range("K4").Value = vbNullString Then
TextBox22.Value = "Input data NPWP terlebih dahulu"
Else
TextBox22.Text = Range("K" & Rows.Count).End(xlUp).Value & " " & Range("L" & Rows.Count).End(xlUp).Value
End If
End Sub

Private Sub CommandButton4_Click()
On Error Resume Next
If Me.Width = 487 Then '---ciut
    Me.Width = 700 '---panjangkan
    Me.Left = Me.Left - Me.lstWP.Width / 2
    Me.CommandButton4.Caption = "Clear"
Else '---panjang
    Me.Width = 487 '---ciutkan
    Me.Left = Me.Left + Me.lstWP.Width / 2
    Me.CommandButton4.Caption = "DB"
    Formulir.TextBox22.Value = "Tidak terdapat data WP yang aktif"
    lstWP.Selected(lstWP.ListIndex) = False
End If
Exit Sub
'rusak:
MsgBox "tidak ada data WP yang dipilih"
End Sub

Private Sub CommandButton5_Click()
Lamp.Show
End Sub

Private Sub CommandButton6_Click()
TextBox23.Visible = False
ttdPengurus.Value = False
CommandButton6.Visible = False
Label1.Visible = False
End Sub


Private Sub CommandButton7_Click()
Dim X As Range
Set X = Cells(Rows.Count, "K").End(xlUp)

If X.Value = "NPWP" Then
Exit Sub
Else
Range("K4", "M" & X.Row).ClearContents
End If

End Sub

Private Sub lstWP_Click()

With Formulir

    On Error GoTo err_handler
    
    .TextBox22.Value = Me.lstWP.List(Me.lstWP.ListIndex, 1) & " " & Me.lstWP.List(Me.lstWP.ListIndex, 2)
                            
    Exit Sub
    
End With
    
err_handler:
    
    MsgBox "Data gambar tidak ditemukan."

End Sub

Private Sub printform_Click()
Dim ws As String, answer As Integer
ws = combobox1.Value
On Error GoTo errhandler

For i = 2 To Sheets.Count
    If Formulir.TextBox22.Value = "Tidak terdapat data WP yang aktif" Then
    Sheets(i).TextBox1.Value = vbNullString
    ElseIf Formulir.TextBox22.Value = "Input data NPWP terlebih dahulu" Then
    Sheets(i).TextBox1.Value = vbNullString
    Else
    Sheets(i).TextBox1.Text = Formulir.TextBox22.Text
    End If
Next i

If ws = "Pilih Form pada dropdown>" Then
MsgBox "Silakan pilih form pada menu dropdown!"
ElseIf ws = "Perubahan Data" Then
MsgBox "Pilih jenis wajib pajak!"
ElseIf ws = "Pengukuhan PKP" Then
MsgBox "Pilih jenis wajib pajak!"
ElseIf ws = "UMKM 500 Juta" Then
answer = MsgBox("Formulir " & ws & " akan dicetak bolak-balik sebanyak " & TextBox1.Text & " kali, pastikan ukuran kertas sudah sesuai!", vbOKCancel + vbInformation + vbDefaultButton2, "Peringatan")
    If answer = vbOK Then
    Worksheets(ws).PrintOut Copies:=TextBox1.Value, Collate:=True, IgnorePrintAreas:=False
    End If
Else:
answer = MsgBox("Formulir " & ws & " akan dicetak sebanyak " & TextBox1.Text & " kali, pastikan ukuran kertas sudah sesuai!", vbOKCancel + vbInformation + vbDefaultButton2, "Peringatan")
    If answer = vbOK Then
    Worksheets(ws).PrintOut Copies:=TextBox1.Value, Collate:=True, IgnorePrintAreas:=False
    End If
End If
For j = 2 To Sheets.Count
    If Formulir.ttdPengurus.Value = True Then
        Sheets(j).CheckBox1.Value = True
    Else
        Sheets(j).CheckBox1.Value = False
    End If
Next j
errhandler:
Exit Sub
End Sub

Private Sub lihatedit_Click()
Dim ws As String
ws = combobox1.Value
If ws = "Pilih Form pada dropdown>" Then
MsgBox "Silakan pilih form pada menu dropdown!"
ElseIf ws = "Perubahan Data" Then
MsgBox "Pilih jenis wajib pajak!"
ElseIf ws = "Pengukuhan PKP" Then
MsgBox "Pilih jenis wajib pajak!"
Else:
Worksheets(ws).Activate
Formulir.Hide
End If

For i = 2 To Sheets.Count
    If Formulir.TextBox22.Value = "Tidak terdapat data WP yang aktif" Then
    Sheets(i).TextBox1.Value = vbNullString
    ttdPengurus.Value = False
    ElseIf Formulir.TextBox22.Value = "Input data NPWP terlebih dahulu" Then
    Sheets(i).TextBox1.Value = vbNullString
    ttdPengurus.Value = False
    Else
    Sheets(i).TextBox1.Text = Formulir.TextBox22.Text
    End If
Next i
For j = 2 To Sheets.Count
    If Formulir.ttdPengurus.Value = True Then
        Sheets(j).CheckBox1.Value = True
    Else
        Sheets(j).CheckBox1.Value = False
    End If
Next j

Exit Sub
End Sub

Private Sub SpinButton1_Change()
TextBox1.Text = SpinButton1.Value
If SpinButton1.Value = 100 Then
MsgBox "Jumlah cetakan maksimal 99 kali"
SpinButton1.Value = 99
ElseIf SpinButton1.Value = 0 Then
MsgBox "Jumlah cetakan minimal 1 kali"
SpinButton1.Value = 1
End If
End Sub

Private Sub TextBox23_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
TextBox23.Value = ""
End Sub

Private Sub ToggleButton1_Click()
combobox1.Value = Left(combobox1.Value, 14)
If ToggleButton1.Value = True Then
ToggleButton2.Value = False
ToggleButton3.Value = False
combobox1.Value = combobox1.Text & " OP"
ttdPengurus.Visible = False
End If
Exit Sub
End Sub
Private Sub ToggleButton2_Click()
combobox1.Value = Left(combobox1.Value, 14)
If ToggleButton2.Value = True Then
ToggleButton1.Value = False
ToggleButton3.Value = False
ttdPengurus.Enabled = True
combobox1.Value = combobox1.Text & " Badan"
End If
Exit Sub
End Sub

Private Sub ToggleButton3_Click()
combobox1.Value = Left(combobox1.Value, 14)
If ToggleButton3.Value = True Then
ToggleButton1.Value = False
ToggleButton2.Value = False
ttdPengurus.Enabled = True
combobox1.Value = combobox1.Text & " IP"
End If
Exit Sub
End Sub

Private Sub ttdPengurus_Click()
If ttdPengurus.Value = True Then
    Formulir.TextBox23.Visible = True
    CommandButton6.Visible = True
    TextBox23.Value = "Nama Pengurus/Penandatangan"
    Label1.Visible = True
End If
End Sub

Private Sub UserForm_Initialize()

Dim i As Long
TextBox22.Value = "Tidak terdapat data WP yang aktif"
ttdPengurus.Value = False
For i = 3 To Sheet1.Range("A9999").End(xlUp).Row
Me.combobox1.AddItem Sheet1.Cells(i, 1).Value
Next i
ToggleButton1.Enabled = False
ToggleButton2.Enabled = False
ToggleButton3.Enabled = False
combobox1.Value = "Pilih Form pada dropdown>"
MultiPage1.Home.Visible = True
MultiPage1.Value = 0
Me.CommandButton4.Caption = "DB"
Me.Width = 487

lastwp = Sheets(1).Cells(Rows.Count, "K").End(xlUp).Row
Sheets(1).Range("J4:M" & lastwp).Name = "wp"
Formulir.lstWP.RowSource = "wp"
'If Sheets(1).ToggleButton1.Value = True Then
 '   Formulir.TextBox22.Value = Sheets(1).ListBox1.Value
'End If

Formulir.TextBox23.Visible = False
CommandButton6.Visible = False
Label1.Visible = False
End Sub
Private Sub combobox1_change()
If Left(combobox1.Value, 9) = "Perubahan" Then
ToggleButton1.Enabled = True
ToggleButton2.Enabled = True
ToggleButton3.Enabled = True
ElseIf Left(combobox1.Value, 10) = "Pengukuhan" Then
ToggleButton1.Enabled = True
ToggleButton2.Enabled = True
ToggleButton3.Enabled = False
Else
ToggleButton1.Value = False
ToggleButton2.Value = False
ToggleButton3.Value = False
ToggleButton1.Enabled = False
ToggleButton2.Enabled = False
ToggleButton3.Enabled = False
End If
For i = 0 To Sheets.Count - 1
MultiPage1.Pages(i).Visible = False
Next i
For i = 1 To Sheets.Count
    If combobox1.Value = Sheets(i).Name Then
    MultiPage1.Pages(i - 1).Visible = True
    End If
Next i
ttdPengurus.Visible = True
MultiPage1.Value = 0
End Sub
