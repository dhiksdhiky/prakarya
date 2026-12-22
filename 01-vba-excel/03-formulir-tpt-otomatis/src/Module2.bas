
Function filterNAMA(X, Y) 'x = npwp y = mentahan
If Mid(Y, 3, 1) = "." Then 'ada titik strip, jumlah npwp 20
    If Len(Y) <> 20 Then 'ada nama
        filterNAMA = Right(Y, Len(Y) - 21)
    Else 'tidak ada nama, jalankan vlookup
        filterNAMA = Application.WorksheetFunction.VLookup(X, Worksheets(1).Range("K4:M12"), 2, False)
    End If
ElseIf Mid(Y, 3, 1) <> "." Then 'tidak ada titik strip, jumlah npwp 15
    If Len(Y) <> 15 Then 'ada nama
        If Y <> vbNullString Then
        filterNAMA = Right(Y, Len(Y) - 16)
        ElseIf Y = vbNullString Then
        filterNAMA = vbNullString
        End If
    Else 'tidak ada nama, vlookup
        filterNAMA = Application.WorksheetFunction.VLookup(Y, Worksheets(1).Range("K4:M12"), 2, False)
    End If
End If
End Function

Sub pindahlampiran()
lastdata = Cells(Rows.Count, 14).End(xlUp).Row
If Range("N3").Value = vbNullString Then
Range("N" & lastdata + 2).PasteSpecial
ElseIf Range("N3").Value <> vbNullString Then
Range("N" & lastdata + 1).PasteSpecial
End If
End Sub
