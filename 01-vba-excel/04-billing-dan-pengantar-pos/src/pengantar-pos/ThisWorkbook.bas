









Sub TAMBAH()

    Dim urutan As Integer

    

    urutan = Sheets("Data").UsedRange.Rows.Count + 1

        

    Sheets("Data").Cells(urutan, "A").Value = Sheets("Input").Range("B2").Value

    Sheets("Data").Cells(urutan, "B").Value = Sheets("Input").Range("C2").Value

    Sheets("Data").Cells(urutan, "C").Value = Sheets("Input").Range("D2").Value

    Sheets("Data").Cells(urutan, "D").Value = Sheets("Input").Range("E2").Value

    Sheets("Data").Cells(urutan, "E").Value = Sheets("Input").Range("F2").Value

    Sheets("Data").Cells(urutan, "F").Value = Sheets("Input").Range("G2").Value

    Sheets("Data").Cells(urutan, "G").Value = Sheets("Input").Range("H2").Value

    Sheets("Data").Cells(urutan, "H").Value = Sheets("Input").Range("I2").Value

    Sheets("Data").Cells(urutan, "I").Value = Sheets("Input").Range("A2").Value

End Sub



Sub BUAT()



For i = 1 To Sheets.Count



    If Sheets(i).Name = "Surat (2)" Then

        MsgBox "sudah terdapat pengantar(" & Sheets(i).Name & "), hapus pengantar atau langsung pindahkan data"

        Sheets(i).Activate

        Exit Sub

    End If



Next i

    Sheets("Surat").Copy _

    After:=Sheets("Data")

    

End Sub



Sub HAPUS()

Application.DisplayAlerts = False

On Error GoTo kosong

    Sheets("Surat (2)").Delete

Exit Sub

kosong:

MsgBox "Tidak terdapat surat pengantar, silakan buat pengantar terlebih dahulu"

Application.DisplayAlerts = True

End Sub



Sub update()

   

    Dim baris_akhir1 As Long

    Dim baris_akhir2 As Long

    

        baris_akhir1 = Sheets("Data").Range("A" & Rows.Count).End(xlUp).Row



        baris_akhir2 = Sheets("Database").Range("A" & Rows.Count).End(xlUp).Row + 1



        Sheets("Data").Range("A2:I" & baris_akhir1).Copy Sheets("Database").Range("A" & baris_akhir2)



        Sheets("Surat (2)").Delete

        

        Sheets("Data").Range("A2:A500").EntireRow.Delete

        

        Sheets("Input").Cells(2, 2).Value = ""



End Sub



Sub PINDAH()

    Dim i As Integer, jumlah_surat As Integer, ulang As Integer

    Application.ScreenUpdating = False

    jumlah_surat = Sheets("Data").UsedRange.Rows.Count - 2

    ulang = 0

    

    If ActiveSheet.Name <> "Surat (2)" Then GoTo ambyar

    Sheets("Surat (2)").Cells(21, 2).Value = "Tanggal : " & Sheets("Surat (2)").Cells(10, 1).Value

    

    For i = 0 To jumlah_surat - 1 '---insert row

        If Sheets("Data").Cells(i + 2, 8).Value <> vbNullString Then

            Sheets("Surat (2)").Rows(17).Insert

            'Sheets("Surat (2)").Cells(17, 1).insertrow.Insert

            'Selection.EntireRow.Insert

        End If

    Next i

    

    'Sheets("Surat (2)").Cells(16, 1).Select

    'Selection.EntireRow.Delete

    

    'For i = 1 To (jumlah_surat + 1)

        'Sheets("Surat (2)").Cells(16, 1).Select

        'Selection.EntireRow.Insert

    'Next i

    

    Sheets("Surat (2)").Cells(16, 1).Select

    Selection.EntireRow.Delete

    

    For i = 0 To jumlah_surat

        Sheets("Surat (2)").Cells(16 + ulang, 1).Value = i + 1

        Sheets("Surat (2)").Cells(16 + ulang, 2).Value = Sheets("Data").Cells(i + 2, 4).Value

        Sheets("Surat (2)").Cells(16 + ulang, 3).Value = Sheets("Data").Cells(i + 2, 3).Value

        Sheets("Surat (2)").Cells(16 + ulang, 4).Value = Sheets("Data").Cells(i + 2, 5).Value

        Sheets("Surat (2)").Cells(16 + ulang, 5).Value = Sheets("Data").Cells(i + 2, 6).Value

        Sheets("Surat (2)").Cells(16 + ulang, 6).Value = Sheets("Data").Cells(i + 2, 7).Value

        Sheets("Surat (2)").Cells(16 + ulang, 7).Value = Sheets("Data").Cells(i + 2, 8).Value

        ulang = ulang + 1

        

    Next i

Exit Sub

ambyar:

MsgBox "Tidak bisa pindah data pada sheet ini karena sheet template. Seharusnya sheet (2)"

ThisWorkbook.Sheets("Data").Activate

End Sub



Sub amplop()

Dim data, surat, amplop As Worksheet

Dim terakhir As Long

Set data = ThisWorkbook.Worksheets("Data")

Set surat = ThisWorkbook.Worksheets("Surat (2)")

Set amplop = ThisWorkbook.Worksheets("tempel surat")



pembagi = 1

barismax = 11



jmlsurat = data.UsedRange.Rows.Count - 1

'jmlsurat = 20



    pembagi = jmlsurat / barismax

    pembagi = WorksheetFunction.RoundDown(pembagi, 0) + 1

    jmlkolom = pembagi

    

amplop.Cells.Delete Shift:=xlUp



'For x = 1 To jmlkolom '---atur lebar kolom



    'amplop.Columns(x * 2 - 1).ColumnWidth = 5

    'amplop.Columns(x * 2).ColumnWidth = 26

    

'Next x



'For y = 1 To 11 '---atur lebar baris per 11 penerima



    'amplop.Rows(y * 2 - 1).RowHeight = 30

    'amplop.Rows(y * 2).RowHeight = 15

    

'Next y



'For capek = 1 To jmlkolom



    For i = 1 To jmlsurat * 2 Step 2



    lastrow = amplop.UsedRange.Rows.Count

    

        If Len(((i + 1) / 2) / 12) > 2 Then

        amplop.Cells(i, 1).Value = (i + 1) / 2

        GoTo lanjut

        Else

        GoTo ganti

        End If



lanjut:



    Next i

        

GoTo lanjutom



ganti:



lastrow = amplop.UsedRange.Rows.Count

lastcol = amplop.UsedRange.Columns.Count

terakhir = amplop.Cells(lastrow, lastcol).Value

'for capek = amplop.UsedRange



    For capek = terakhir + 1 To jmlsurat Step 2

        amplop.Cells(capek - terakhir, lastcol + 2).Value = capek / 2 + 6

    Next capek

    

    'For capek = 1 To jmlkolom



        'amplop.Cells((capek * 2) - 1, 3).Value = (i + 1) / 2

        

    'Next capek



    

'amplop.Cells(i, 2).Value = Left(surat.Cells((i + 1) / 2 + 15, i / i + 1).Value, 60)

'amplop.Range(Cells(i, 1), Cells(i + 1, i / i + 1)).BorderAround Weight:=xlThin

'amplop.UsedRange.WrapText = True

'amplop.UsedRange.Font.Name = "arial"

'amplop.UsedRange.Font.Size = 8

'amplop.Range("A1:A" & jmlsurat * 2).HorizontalAlignment = xlCenter

'amplop.Range("A1:A" & jmlsurat * 2).VerticalAlignment = xlCenter

'amplop.Range("B1:B" & jmlsurat * 2).VerticalAlignment = xlTop





lanjutom:

End Sub

