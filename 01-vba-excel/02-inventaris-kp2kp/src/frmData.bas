Sub Submit_Data()

Call unprotectsheets

    Dim irow As Long
    
    If frmData.txtRowNumber.Value = "" Then
    
        irow = shDatabase.Range("G" & Rows.Count).End(xlUp).row + 1
        
    Else
    
        irow = frmData.txtRowNumber.Value + 4
        
    End If
    
    With shDatabase.Range("G" & irow)
        
        .Offset(0, 0).Value = "=Row()-5"
                
            If frmData.optSouvenir.Value = True Then
            
                frmData.txtCode.Value = shDropdown.Range("W9").Value
            
                '.Offset(0, 1).Value = "S-" & shDropdown.Range("V9").Value
        
                .Offset(0, 1).Value = frmData.txtCode.Value
            
                shDropdown.Range("U9").Value = shDropdown.Range("U9").Value + 1
            
            ElseIf frmData.optBMN.Value = True Then
            
                frmData.txtCode.Value = shDropdown.Range("W7").Value
            
                '.Offset(0, 1).Value = "B-" & shDropdown.Range("V7").Value
        
                .Offset(0, 1).Value = frmData.txtCode.Value
            
                shDropdown.Range("U7").Value = shDropdown.Range("U7").Value + 1
            
            Else
            
                frmData.txtCode.Value = shDropdown.Range("W8").Value
            
                '.Offset(0, 1).Value = "N-" & shDropdown.Range("V8").Value
        
                .Offset(0, 1).Value = frmData.txtCode.Value
            
                shDropdown.Range("U8").Value = shDropdown.Range("U8").Value + 1
            
            End If
            
        .Offset(0, 2).Value = frmData.txtNama.Value
        
        .Offset(0, 3).Value = frmData.txtMerk.Value
        
        If frmData.optSouvenir.Value = True Then
        
            .Offset(0, 4).Value = "Souv"
            
        ElseIf frmData.optBMN.Value = True Then
        
            .Offset(0, 4).Value = "V"
            
        Else
        
            .Offset(0, 4).Value = "X"
            
        End If
                
        .Offset(0, 5).Value = frmData.cmbKondisi.Value
                       
        .Offset(0, 6).Value = frmData.txtJumlah.Value
        
        .Offset(0, 8).Value = frmData.cmbRuangan.Value & "-" & frmData.cmbTSimpan.Value & _
        "-" & frmData.cmbTVertikal.Value & "-" & frmData.cmbTHorizontal.Value
        
        If frmData.txtTanggal.Value = "kosong = hari ini" Then
        
        .Offset(0, 7).Value = Date
        
        Else
        
        .Offset(0, 7).Value = frmData.txtTanggal.Value
        
        End If
        
        .Offset(0, 9).Value = frmData.txtCiri.Value
        
        .Offset(0, 10).Value = frmData.txtPathGambar.Value
        
        .Offset(0, 11).Value = Application.UserName
        
    End With
    
    Call protectsheets
      
    Call Reset_Data

End Sub


Private Sub cmdDatabasediganti_Click() 'code untuk buka/tutup database

With frmData

    If .Height = 250 Then                                   'lstbox (database) tidak terlihat
    
        If .cmdDatabase.Caption = "Batal Edit" Then         'batal edit go reset data
        
        Call Reset_Data
        
        End If
        
        .Height = 400                                       'buka database
                        
        .cmdDatabase.Caption = "Tutup Database"             'merubah tombol input menjadi edit
        
        .StartUpPosition = 2
        
        .imgBarang.Picture = LoadPicture(vbNullString)
        
        .cmdGambar.Visible = False
                    
    ElseIf .Height = 400 Then                               'listbox (database) terlihat
    
        Call Reset_Data
        
    End If

End With

End Sub

Private Sub cmdDatabase_Click() 'code untuk buka/tutup database

With frmData

    If .cmdDatabase.Caption = "Open Database" Then
    
        If shDatabase.Range("G" & Rows.Count).End(xlUp).row = 5 Then
        
        frmData.lblGambar.Caption = "Database tidak ditemukan, silakan input data"
        
        frmData.frInput.Caption = "Database kosong"
        
        Else
        
        frmData.lblGambar.Caption = "Klik database untuk melihat gambar barang"
        
        frmData.frInput.Caption = "Database"
        
        End If
                                                   
    .cmdInput.Visible = False
    
    .lstDatabase.Visible = True
    
    .cmdDatabase.Caption = "Close Database"
    
    .cmdDelete.Visible = True
    
    .cmdGambar.Visible = False
    
    .lblGambar.Visible = True
    
    ElseIf .cmdDatabase.Caption = "Close Database" Then
    
    Call Reset_Data
    
    End If
    
End With

End Sub


Private Sub cmdDelete_Click()

Call unprotectsheets

    If Selected_List = 0 Then
    
        MsgBox "tidak terdapat data yang terpilih"
        
        Exit Sub
        
    End If
    
    Dim i As VbMsgBoxResult
    
    i = MsgBox("Nomor barang tidak bisa digunakan kembali, jumlah barang akan dikosongkan dan dipindah ke deleted data." & vbNewLine & "*tidak bisa undo", vbOKCancel + vbInformation + vbDefaultButton2, "Hapus Data?")
    
    If i = vbCancel Then
    
    Exit Sub
    
    ElseIf i = vbOK Then
    
    Dim row As Long
    
    row = Me.lstDatabase.List(Me.lstDatabase.ListIndex, 0) + 5
    
    With shDatabase.Range("G" & row)
    
        .Offset(0, 6).Value = 0
        
        .Offset(0, 7).Value = Date
    
        .Offset(0, 8).Value = "Data sudah dihapus"
    
        .Offset(0, 11).Value = Application.UserName
        
        shDatabase.Range("G" & row & ":R" & row).Copy
        
        shdeleted.Range("A" & shdeleted.Range("A" & Rows.Count).End(xlUp).row + 1).PasteSpecial
        
        shdeleted.Range("A" & shdeleted.Range("A" & Rows.Count).End(xlUp).row).Value = "=Row()-3"
        
        shDatabase.Range("G" & row & ":R" & row).Delete
        
    End With
    
    Call Reset_Data
    
    MsgBox "data yang dipilih berhasil dihapus"
    
    End If
    
Call protectsheets

End Sub


Private Sub cmdGambar_Click()
        
    If frmData.optSouvenir.Value = True Then
            
        frmData.txtCode.Value = shDropdown.Range("W9").Value
                        
    ElseIf frmData.optBMN.Value = True Then
            
        frmData.txtCode.Value = shDropdown.Range("W7").Value
            
    Else
            
        frmData.txtCode.Value = shDropdown.Range("W8").Value
                
    End If
            
    If Me.txtCode.Value = "" Then
    
        MsgBox "silakan pilih jenis barang antara souvenir, BMN, atau Non-BMN"
        
        Exit Sub
        
    Else
    
        Call Load_Gambar
        
    End If

End Sub

Private Sub cmdInput_Click() 'code untuk submit/edit database
    
With frmData

    Dim i As VbMsgBoxResult
    
    i = MsgBox("Pastikan data benar sebelum input", vbOKCancel + vbQuestion, "Submit Data")
    
    If i = vbCancel Then Exit Sub
    
    'validasi nama barang
    If .txtNama.Value = "" Or IsNumeric(.txtNama.Value) Then
        MsgBox "Nama barang tidak boleh kosong atau diisi hanya dengan angka"
        .txtNama.BackColor = vbRed
        .txtNama.SetFocus
        Exit Sub
    End If

    'validasi kondisi barang
    If .cmbKondisi.Value = "" Then
        MsgBox "Pilih kondisi barang"
        .cmbKondisi.SetFocus
        Exit Sub
    End If
    
    'validasi ciri barang
    If .txtCiri.Value = "" Then
        MsgBox "Karakteristik/ciri barang tidak boleh kosong"
        .txtCiri.BackColor = vbRed
        .txtCiri.SetFocus
        Exit Sub
    End If
    
    'validasi ruang simpan barang
    If .cmbRuangan.Value = "" Then
        MsgBox "Informasi lokasi barang minimal ruangan dan tempat simpan"
        .cmbRuangan.SetFocus
        Exit Sub
    End If

    'validasi ciri barang
    If .cmbTSimpan.Value = "" Then
        MsgBox "Informasi lokasi barang minimal ruangan dan tempat simpan"
        .cmbTSimpan.SetFocus
        Exit Sub
    End If

        Call Submit_Data
        
End With
        
End Sub


Private Sub lstDatabase_Click() 'code untuk melihat/menutup database (gambar)

With frmData

    If Me.lstDatabase.List(Me.lstDatabase.ListIndex, 10) = "" Then
    
        .lblGambarKosong.Visible = True
    
    ElseIf Me.lstDatabase.List(Me.lstDatabase.ListIndex, 10) <> "" Then
    
        .lblGambarKosong.Visible = False
    
    End If
    
    On Error GoTo err_handler

    .imgBarang.PictureSizeMode = fmPictureSizeModeStretch
    
    .imgBarang.Picture = LoadPicture(Me.lstDatabase.List(Me.lstDatabase.ListIndex, 10))
    
    .txtPathGambar.Value = Me.lstDatabase.List(Me.lstDatabase.ListIndex, 10)
    
    .cmdGambar.Visible = False
    
    .cmdDelete.Visible = True
    
    .lblGambar.Visible = False
    
End With

    Exit Sub
    
err_handler:
    
    MsgBox "Data gambar tidak ditemukan."
   
End Sub


Private Sub optBMN_Click()

Call Reset_Data

End Sub

Private Sub optNon_Click()

Call Reset_Data

End Sub

Private Sub optSouvenir_Click()

Call Reset_Data

End Sub

Private Sub spJumlah_Change()

    frmData.txtJumlah.Value = frmData.spJumlah.Value
    
End Sub


Private Sub txtCiri_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

frmData.txtCiri.Value = ""

frmData.txtCiri.BackColor = vbWhite

End Sub

Private Sub txtNama_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

frmData.txtNama.BackColor = vbWhite

frmData.txtNama.Value = ""

End Sub

Private Sub UserForm_Initialize() 'code berjalan saat form aktif

frmData.optSouvenir.Value = True

    Call Reset_Data

End Sub

Function ValidEntry() As Boolean

    ValidEntry = True
    
    With frmData
    
    'validasi nama barang
    
        If .txtNama.Value = "" Or IsNumeric(.txtNama.Value) Then
        
        MsgBox "Nama barang tidak boleh diisi dengan angka"
        
        .txtNama.BackColor = vbRed
        
        .txtNama.SetFocus
        
        End If
        
    End With
        
End Function

