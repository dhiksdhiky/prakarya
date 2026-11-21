Option Explicit

Sub Reset_Data()

Dim lastdb, lastruangan, lasttsimpan, lastloc, lastkondisi, lastadmin, i  As Long

    lastdb = shDatabase.Range("G" & Rows.Count).End(xlUp).row
    
    shDatabase.Range("G6:Q" & lastdb).Name = "database"
    
    With shDropdown  'mengatur daftar dropdown di form berdasarkan isian di shDropdown
       
        lastruangan = .Range("H" & Rows.Count).End(xlUp).row
    
        .Range("H6:H" & lastruangan).Name = "ruangan"
    
        lasttsimpan = .Range("J" & Rows.Count).End(xlUp).row
    
        .Range("J6:J" & lasttsimpan).Name = "tempatsimpan"
    
        lastloc = .Range("L" & Rows.Column).End(xlUp).row
    
        .Range("L7:L" & .Range("L13").End(xlUp).row).Name = "vertikal"
    
        .Range("L15:L" & .Range("L21").End(xlUp).row).Name = "horizontal"
    
        lastkondisi = .Range("N" & Rows.Count).End(xlUp).row
    
        .Range("N6:N" & lastkondisi).Name = "kondisi"
    
    End With

    'mengatur tampilan form (terutama dropdown yang sudah di seting diatas)

    With frmData
    
        For i = 0 To .lstDatabase.ListCount                 'code for unlist all selected_list in listbox (lstdatabase)
            
            .lstDatabase.Selected(i) = False
                
        Next i
        
        .cmdInput.Visible = True
                
        .lstDatabase.Visible = False
        
        .cmdDelete.Visible = False
        
        .cmdInput.Caption = "Insert Data"
        
        .cmdDatabase.Caption = "Open Database"
                
        .imgBarang.Picture = LoadPicture(vbNullString)
        
        .cmdGambar.Visible = True
            
        .txtRowNumber.Value = ""
        
        .txtPathGambar.Value = ""
        
        .txtCiri.Value = ""
        
        .txtCode.Value = ""
        
        .txtNama = ""
        
        .txtMerk = ""
        
        .txtJumlah = 1
        
        .txtPathGambar = ""
        
        .txtRowNumber = ""
        
        .txtTanggal = "kosong = hari ini"
        
        .cmbKondisi = ""
        
        .cmbRuangan = ""
        
        .cmbTHorizontal = ""
        
        .cmbTVertikal = ""
        
        .cmbTSimpan = ""
                
        .cmbRuangan.RowSource = "ruangan"
        
        .cmbTSimpan.RowSource = "tempatsimpan"
        
        .cmbTVertikal.RowSource = "vertikal"
        
        .cmbTHorizontal.RowSource = "horizontal"
        
        .cmbKondisi.RowSource = "kondisi"
        
        .cmdGambar.Visible = True
        
        .lblGambar.Visible = False
        
        .lblGambarKosong.Visible = False
        
        .frInput.Visible = True
        
        .frInput.Caption = "Detail barang"
        
        With .lstDatabase 'mengatur listbox database
        
            If shDatabase.Range("G" & Rows.Count).End(xlUp).row = 5 Then
            
            .RowSource = vbNullString
                        
            Else
            
            .RowSource = "database"
            
            .ColumnCount = 11
    
            .ColumnHeads = True
    
            .ColumnHeads = True
            
            .ColumnWidths = "20,30,50,50,30,40,40,50,145,144,1"
        
            .TextAlign = fmTextAlignLeft
            
            End If
                                    
        End With
                            
    End With
    
End Sub

Function Selected_List() As Long

    Dim i As Long
    
    Selected_List = 0
    
    If frmData.lstDatabase.ListCount < 1 Then Exit Function
    
    For i = 0 To frmData.lstDatabase.ListCount - 1
                
        If frmData.lstDatabase.Selected(i) = True Then
        
            Selected_List = i + 1
            
            Exit For
               
        End If

    Next i

End Function

Sub Buat_Folder() 'membuat folder untuk menyimpan gambar
    
    Dim strFolder As String
    
    strFolder = ThisWorkbook.Path & Application.PathSeparator & "Gambar Barang"
    
    If Dir(strFolder, vbDirectory) = vbNullString Then
    
        MkDir strFolder
        
    End If
    
End Sub

Sub Load_Gambar()

 Dim ImgSourcePath As String
 
 Dim ImgDestination As String
 
 ImgSourcePath = Trim(GetImagePath()) 'trim untuk menghilangkan spasi yang tidak perlu
 
 Call Buat_Folder
 
 With frmData
 
 On Error GoTo err_handler
 
 ImgDestination = ThisWorkbook.Path & "\Gambar Barang\" & .txtCode & _
 "." & Split(ImgSourcePath, ".")(UBound(Split(ImgSourcePath, "."))) 'split untuk memisahkan kata menggunakan "."
 
        FileCopy ImgSourcePath, ImgDestination
        
        .imgBarang.PictureSizeMode = fmPictureSizeModeStretch
        
        .imgBarang.Picture = LoadPicture(ImgDestination)
        
        .txtPathGambar.Value = ImgDestination
        
        .cmdGambar.Visible = False
        
        .lblGambar.Visible = False
        
 End With
 
Exit Sub
 
err_handler:

Exit Sub
          
End Sub


Function GetImagePath() As String 'mengambil gambar

    GetImagePath = vbNullString
    
    With Application.FileDialog(msoFileDialogFilePicker)
        
        .AllowMultiSelect = False
                
        .Filters.Add "Images", "*.gif; *.jpf; *.jpeg"
        
        If .Show <> 0 Then
        
            GetImagePath = .SelectedItems(1)
        
        End If
    
    End With
    
End Function

Sub PrintData()

Call unprotectsheets

Dim lastprint As Long

lastprint = shDatabase.Range("G" & Rows.Count).End(xlUp).row

With shPrint

    .Range("A5:J" & shPrint.Range("A" & Rows.Count).End(xlUp).row).Delete

shDatabase.Range("G5:P" & lastprint).Copy

    .Range("A5:J" & lastprint).PasteSpecial xlPasteFormats

    .Range("A5:J" & lastprint).PasteSpecial xlPasteValuesAndNumberFormats

    '.PrintPreview
    
End With

With shPrint.PageSetup

        .LeftMargin = Application.InchesToPoints(1)
        .RightMargin = Application.InchesToPoints(1)
        .TopMargin = Application.InchesToPoints(1)
        .BottomMargin = Application.InchesToPoints(1)
        .Orientation = xlLandscape
        .CenterHorizontally = True
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .Zoom = False
        
End With

Call protectsheets

Sheets(1).Activate

shPrint.PrintPreview

End Sub

