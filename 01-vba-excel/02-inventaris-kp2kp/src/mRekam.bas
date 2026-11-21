Option Explicit

Sub Reset_Rekam()

Dim lastdata, lastruangan, lasttsimpan, lastloc, lastkondisi, lastadmin, i  As Long

lastdata = shDatabase.Range("G" & Rows.Count).End(xlUp).row

With frmRekam

    shDatabase.Range("H6:H" & lastdata).Name = "dbKode"

    shDatabase.Range("G6:Q" & lastdata).Name = "database"
    
        With shDropdown  'mengatur daftar dropdown di form berdasarkan isian di shDropdown
       
        lastruangan = .Range("H" & Rows.Count).End(xlUp).row
    
        .Range("H6:H" & lastruangan).Name = "ruangan"
    
        lasttsimpan = .Range("J" & Rows.Count).End(xlUp).row
    
        .Range("J6:J" & lasttsimpan).Name = "tempatsimpan"
    
        lastloc = .Range("L" & Rows.Column).End(xlUp).row
    
        .Range("L7:L" & .Range("L13").End(xlUp).row).Name = "vertikal"
    
        .Range("L15:L" & .Range("L21").End(xlUp).row).Name = "horizontal"
        
    End With
    
    .cmdSubmit.Visible = False
    
    .tggKeluar.BackColor = vbButtonFace
    
    .tggMasuk.BackColor = vbButtonFace
    
    .tggPindah.BackColor = vbButtonFace
    
    .cmbKode.RowSource = "dbKode"

    .lstRekam.RowSource = "database"
    
    .cmbRuangan.RowSource = "ruangan"
    
    .cmbTSimpan.RowSource = "tempatsimpan"
    
    .cmbTHorizontal.RowSource = "horizontal"
    
    .cmbTVertikal.RowSource = "vertikal"
    
    .lstRekam.ColumnCount = 9
    
    .lstRekam.ColumnHeads = True
    
    .lstRekam.ColumnWidths = "20,30,50,50,25,0,34,0,140"
        
    .Height = 125
    
    .txtAgenda.Text = "diisi agenda keluar masuk barang (wajib)"
    
    .spJumlah.Visible = False
    
    .txtJumlah.Visible = False
    
    .imgRekam.Visible = False
    
    .cmbRuangan.Visible = False
    
    .cmbTSimpan.Visible = False
    
    .cmbTHorizontal.Visible = False
    
    .cmbTVertikal.Visible = False
    
    .txtAgenda.Font.Size = 9
    
    .lblRekam.Caption = "Pilih kode barang pada dropdown atau double klik barang pada listbox di bawah"
    
    .lblRekam.Visible = True
    
    .txtTanggal.Visible = False
    
    .txtPathGambar.Visible = False
    
    .txtRowNumber.Visible = False
    
    .cmbKode.Visible = False
    
    .frRekam.Visible = False
    
    .txtAgenda.Visible = False
    
    .lblJumlah.Visible = False
    
    .lblKode.Visible = False
    
    .lblLocSekarang.Visible = False
        
    .lblLokasiH.Visible = False
    
    .lblLokasiV.Visible = False
    
    .lblRekam.Visible = True
    
    .lblRekam.Width = 306
    
    .lblRekam.Left = 30
    
    .lblRuangan.Visible = False
    
    .lblTanggal.Visible = False
    
    .lblTSimpan.Visible = False
    
    .lblPathLokasi.Visible = False
    
    .lblJudul.Visible = True
            
    .frRekam.Visible = True
    
End With
    
End Sub


Sub buka_perekaman()

frmRekam.Show

End Sub

Function Selected_Rekam() As Long

    Dim i As Long
    
    Selected_Rekam = 0
    
    If frmRekam.lstRekam.ListCount < 1 Then Exit Function
    
    For i = 0 To frmRekam.lstRekam.ListCount - 1
                
        If frmRekam.lstRekam.Selected(i) = True Then
        
            Selected_Rekam = i + 1
            
            Exit For
               
        End If

    Next i

End Function


Sub buka_rekam()

With frmRekam
    
    .Height = 283

    .lblTanggal.Visible = True
    
    .lblKode.Visible = True
    
    .lblJumlah.Visible = True
    
    .cmbKode.Visible = True
    
    .frRekam.Visible = True
    
    .frRekam.Caption = "Agenda/alasan perekaman"
    
    .txtTanggal.Visible = True
    
    .txtAgenda.Visible = True
    
    .txtJumlah.Visible = True
    
    .spJumlah.Visible = True
    
    .imgRekam.Visible = True
    
    .lblJudul.Visible = False
    
    .frRekam.Top = 102
    
End With

End Sub

Sub buka_pindah()

With frmRekam

    .Height = 283

    .lblTanggal.Visible = True
    
    .lblKode.Visible = True
        
    .lblJumlah.Visible = True
    
    .lblLocSekarang.Visible = True
    
    .lblPathLokasi.Visible = True
        
    .lblLokasiH.Visible = True
    
    .lblLokasiV.Visible = True
    
    .lblRuangan.Visible = True
    
    .lblTSimpan.Visible = True
    
    .frRekam.Visible = True
    
    .frRekam.Caption = "Lokasi tujuan"
    
    .cmbKode.Visible = True
    
    .txtTanggal.Visible = True
    
    .txtJumlah.Visible = True
    
    .spJumlah.Visible = True
    
    .cmbRuangan.Visible = True
    
    .cmbTSimpan.Visible = True
    
    .cmbTHorizontal.Visible = True
    
    .cmbTVertikal.Visible = True
    
    .imgRekam.Visible = True
    
    .lblJudul.Visible = False
    
    .frRekam.Top = 108
    
End With

End Sub

Sub Masuk_Rekam()

Dim locstrg, Result() As String

    If Selected_Rekam = 0 Then
    
        MsgBox "tidak ada data yang dipilih."
        
    Exit Sub
        
    End If
    
    With frmRekam
    
        .lblPathLokasi.Width = 288
                
        'set rownumber listbox (PART PALING PENTING!)
        
        .txtRowNumber.Value = .lstRekam.List(.lstRekam.ListIndex, 0) + 1
    
        'masukkan data
    
        .cmbKode.Value = .lstRekam.List(.lstRekam.ListIndex, 1)
        
        .lblPathLokasi.Caption = .lstRekam.List(.lstRekam.ListIndex, 8)
        
    End With

End Sub
