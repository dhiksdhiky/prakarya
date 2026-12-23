
Sub bisa()

On Error GoTo kosong

Dim data, surat, amplop As Worksheet

Dim terakhir, a As Long

Set data = ThisWorkbook.Worksheets("Data")

Set surat = ThisWorkbook.Worksheets("Surat (2)")

Set amplop = ThisWorkbook.Worksheets("tempel surat")



Application.DisplayAlerts = False



On Error GoTo kosong

If ActiveSheet.Name <> "Surat (2)" Then GoTo ambyar

With amplop



    .Activate

    .Cells.Delete



jmlsurat = data.UsedRange.Rows.Count - 1

'jmlsurat = 5

barismax = 8



pembagi = jmlsurat / barismax

pembagi = WorksheetFunction.RoundDown(pembagi, 0) + 1

jmlkolom = pembagi



For i = 1 To jmlsurat '___input nomor dan nama penerima



        .Cells(i, 1).Value = i

        .Cells(i, 2).Value = Left(surat.Cells(i + 15, i / i + 1).Value, 60)



Next i





For x = 1 To jmlkolom '---atur lebar kolom



    .Columns(x * 2 - 1).ColumnWidth = 2.5

    .Columns(x * 2).ColumnWidth = 26

    

Next x



For masuk = jmlsurat To 2 Step -1 '___insert row agar memberi jarak 1 row dari masing-masing penerima



        .Rows(masuk).Insert

    

Next masuk



For alamat = 1 To jmlsurat



        .Cells(alamat * 2, 2).Value = Left(surat.Cells(alamat + 15, 4).Value, 70) & ", " & surat.Cells(alamat + 15, 5).Value '___input alamat

        .Cells(alamat, 2).BorderAround Weight:=xlHairline '___border tipis

        .Cells(alamat * 2, 2).BorderAround Weight:=xlHairline

    

Next alamat



For y = 1 To 11 '---atur lebar baris per 11 penerima



        .Rows(y * 2 - 1).RowHeight = 30

        .Rows(y * 2).RowHeight = 30

    

Next y



For Border = 1 To jmlsurat * 2 Step 2 '____border medium



        .Range(Cells(Border, 1), Cells(Border + 1, 2)).BorderAround Weight:=xlThin

    

Next Border



batas = barismax * 2



lagi:



    .Range(Cells(batas + 1, 1), Cells(batas * 2, 2)).Copy '___pindahkan data ke samping kanan



    .Cells(1).End(xlToRight).Select

    

On Error GoTo kosong '___apabila tidak terdapat data pada surat pengantar



Selection.Offset(0, 1).PasteSpecial



    .Range(Cells(batas + 1, 1), Cells(batas * 2, 2)).Select



Selection.Delete Shift:=xlUp



If .Cells(batas + 1, 1).Value <> vbNullString Then GoTo lagi '___pindah data ke samping sampai data 0



lastcol = .UsedRange.Columns.Count



For c = 1 To lastcol Step 2 '____atur alignment ke tengah



        .Columns(c).HorizontalAlignment = xlCenter

        .Columns(c).VerticalAlignment = xlCenter

        .Columns(c + 1).VerticalAlignment = xlCenter

    

Next c



    .UsedRange.WrapText = True

    .UsedRange.Font.Name = "arial"

    .UsedRange.Font.Size = 8

    .PageSetup.Orientation = xlLandscape



End With



Exit Sub



kosong:



MsgBox "Surat pengantar kosong, pindahkan data terlebih dahulu."

surat.Activate

Exit Sub



ambyar:

MsgBox "Tidak bisa buat tempelan amplop pada sheet template." & vbNewLine & "Buat surat pengantar sheet(2) lalu pindahkan data."

ThisWorkbook.Sheets("Data").Activate



Application.DisplayAlerts = True



End Sub



