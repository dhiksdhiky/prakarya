Option Explicit

Private Sub cmdSubmit_Click()

Call unprotectsheets

    Dim irow As Long
    
    If frmRekam.txtRowNumber.Value = "" Then
    
        irow = shDatabase.Range("G" & Rows.Count).End(xlUp).row + 1
        
    Else
    
        irow = frmRekam.txtRowNumber.Value + 4
        
    End If
    
    If cmbKode.Value = "" Then
        
        MsgBox "harap pilih data yang ingin direkam pada dropdown atau listbox di bawah"
        
        cmbKode.BackColor = vbRed
        
        cmbKode.SetFocus
        
        Exit Sub
        
    End If
    
    If frmRekam.tggPindah.Value = False Then
    
        If txtAgenda.Value = "diisi agenda keluar masuk barang (wajib)" Then
    
            MsgBox "isi agenda/alasan keluar masuk barang"
        
            txtAgenda.BackColor = vbRed
            
            txtAgenda.SetFocus
            
            Exit Sub
            
        ElseIf txtAgenda.Value = "" Then
    
            MsgBox "isi agenda/alasan keluar masuk barang"
        
            txtAgenda.BackColor = vbRed
            
            txtAgenda.SetFocus
            
            Exit Sub
            
        End If
        
    Else
    
        txtAgenda.Value = "Pemindahan barang"
                
    End If

    shRekam.Range("G6:O6").Insert 'insert cell agar data diinput terbaru selalu di atas
    
    With shRekam.Range("G6")
        
        .Value = "=Row()-5"
        
        .Offset(0, 4).Value = frmRekam.lstRekam.List(frmRekam.lstRekam.ListIndex, 8) 'posisi awal
                    
        If tggMasuk.Value = True Then
              
            .Offset(0, 1).Value = tggMasuk.Caption
            
            .Offset(0, 5).Value = frmRekam.lstRekam.List(frmRekam.lstRekam.ListIndex, 8) 'posisi akhir (sama)
            
            shDatabase.Range("G" & irow).Offset(0, 6).Value = shDatabase.Range("G" & irow).Offset(0, 6).Value + txtJumlah.Value
        
        ElseIf tggKeluar.Value = True Then
        
            .Offset(0, 1).Value = tggKeluar.Caption
            
            .Offset(0, 5).Value = frmRekam.lstRekam.List(frmRekam.lstRekam.ListIndex, 8)
            
            shDatabase.Range("G" & irow).Offset(0, 6).Value = shDatabase.Range("G" & irow).Offset(0, 6).Value - txtJumlah.Value
            
        Else 'tggPindah
        
            .Offset(0, 1).Value = tggPindah.Caption
            
            .Offset(0, 5).Value = frmRekam.cmbRuangan & "-" & frmRekam.cmbTSimpan & "-" & frmRekam.cmbTVertikal & "-" & frmRekam.cmbTHorizontal
            
            shDatabase.Range("G" & irow).Offset(0, 8).Value = frmRekam.cmbRuangan & "-" & frmRekam.cmbTSimpan & "-" & frmRekam.cmbTVertikal & "-" & frmRekam.cmbTHorizontal
        
        End If
        
        If frmRekam.txtTanggal.Value = "hari ini = kosongkan" Then
            
            .Offset(0, 2).Value = Date
            
        ElseIf frmRekam.txtTanggal.Value = vbNullString Then
        
            .Offset(0, 2).Value = Date
        
        Else
        
            .Offset(0, 2).Value = txtTanggal.Value
            
        End If
        
        .Offset(0, 3).Value = cmbKode.Value
        
        .Offset(0, 6).Value = txtJumlah.Value
                
        .Offset(0, 7).Value = txtAgenda.Value
        
        .Offset(0, 8).Value = Application.UserName
        
    End With
    
    MsgBox "Perekaman berhasil oleh " & Application.UserName
    
    Call Reset_Rekam
    
    Call protectsheets

End Sub


Private Sub lstRekam_Click()

With frmRekam

    On Error GoTo err_handler

    .imgRekam.PictureSizeMode = fmPictureSizeModeStretch
    
    .imgRekam.Picture = LoadPicture(Me.lstRekam.List(Me.lstRekam.ListIndex, 10))
    
    .txtPathGambar.Value = Me.lstRekam.List(Me.lstRekam.ListIndex, 10)
    
    .lblPathLokasi.Caption = .lstRekam.List(.lstRekam.ListIndex, 8)
    
    .lblPathLokasi.Width = 288
                        
    Exit Sub
    
End With
    
err_handler:
    
    MsgBox "Data gambar tidak ditemukan."

End Sub
Private Sub lstRekam_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

    Dim irow As Long
    
    If frmRekam.txtRowNumber.Value = "" Then
    
        irow = shDatabase.Range("G" & Rows.Count).End(xlUp).row + 1
        
    Else
    
        irow = frmRekam.txtRowNumber.Value + 4
        
    End If

    
    If Selected_Rekam = 0 Then
    
        MsgBox "tidak terdapat barang yang dipilih."
        
    Exit Sub
    
    End If

    With frmRekam
    
        If .tggPindah.Value = True Then
        
        .txtJumlah.Value = .lstRekam.List(.lstRekam.ListIndex, 6)
     
        .lblRekam.Visible = False
        
        End If
    
    End With
    
    Call Masuk_Rekam
    
End Sub

Private Sub spJumlah_Change()

    frmRekam.txtJumlah.Value = frmRekam.spJumlah.Value

End Sub

Private Sub tggKeluar_Click()

With frmRekam

    If .tggKeluar.Value = True Then  'code untuk rekam keluar
        
        .tggMasuk.Value = False
    
        .tggPindah.Value = False
        
        Call Reset_Rekam
        
        .tggKeluar.BackColor = vbGreen
        
        If shDatabase.Range("G" & Rows.Count).End(xlUp).row = 5 Then
        
        .lblRekam.Caption = "Database tidak ditemukan, silakan input data di menu penginputan"
        
        .lblRekam.Width = 306

        .lblRekam.Visible = True
        
        End If
     
    End If
    
    .cmdSubmit.Visible = True
    
    Call buka_rekam
    
End With
    
End Sub

Private Sub tggMasuk_Click()

With frmRekam
        
    If .tggMasuk.Value = True Then  'code untuk rekam masuk
        
        .tggKeluar.Value = False
    
        .tggPindah.Value = False
        
        Call Reset_Rekam
        
        .tggMasuk.BackColor = vbGreen
        
        If shDatabase.Range("G" & Rows.Count).End(xlUp).row = 5 Then
        
            .lblRekam.Caption = "Database tidak ditemukan, silakan input data di menu penginputan"

            .lblRekam.Width = 306
                
            .lblRekam.Visible = True
        
        End If
     
     End If
     
     .cmdSubmit.Visible = True
     
    Call buka_rekam
    
End With
    
End Sub

Private Sub tggPindah_Click()

With frmRekam

    If .tggPindah.Value = True Then  'code untuk rekam keluar
        
        .tggMasuk.Value = False
    
        .tggKeluar.Value = False
                
        Call Reset_Rekam
        
        .tggPindah.BackColor = vbGreen
                
        .spJumlah.Enabled = False
                
        If shDatabase.Range("G" & Rows.Count).End(xlUp).row = 5 Then
        
        .lblRekam.Caption = "Database tidak ditemukan, silakan input data di menu penginputan"
        
        .lblRekam.Width = 306

        .lblRekam.Visible = True
        
        End If
        
    End If
    
    .cmdSubmit.Visible = True
    
    Call buka_pindah
    
End With

End Sub


Private Sub cmdExit_Click()

 Unload Me
 
End Sub

Private Sub txtAgenda_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

    frmRekam.txtAgenda.Value = ""
    
    frmRekam.txtAgenda.BackColor = vbWhite

End Sub

Private Sub txtJumlah_Change()

With frmRekam

If tggPindah.Value = True Then

    MsgBox "jumlah barang pindah harus sama dengan jumlah keseluruhan barang" & vbNewLine & "satu kode barang hanya untuk satu lokasi, silakan input baru dan rekam keluar untuk lokasi lama sesuai barang yang berpindah"
    
    .txtJumlah.Value = .lstRekam.List(.lstRekam.ListIndex, 6)
    
End If

End With

End Sub

Private Sub txtTanggal_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

frmRekam.txtTanggal.Value = ""

End Sub

Private Sub UserForm_Initialize()

    Call Reset_Rekam

End Sub

Private Sub cmbKode_Change()

With frmRekam
    
    .lstRekam.ListIndex = .cmbKode.ListIndex
    
    .cmbKode.BackColor = vbWhite
    
    If .tggPindah.Value = True Then
    
        .txtJumlah.Value = .lstRekam.List(.lstRekam.ListIndex, 6)
    
    End If
    
    Call Masuk_Rekam
    
End With
    
End Sub
