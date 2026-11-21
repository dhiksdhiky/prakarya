Sub InputData()
Sheets(1).Activate
For i = 1 To 3
    For j = 1 To 3
        Sheets(j).Shapes(i).Fill.ForeColor.RGB = vbGreen
        'Sheets(j).Shapes(i).TextFrame.HorizontalAlignment = xlHAlignCenter
    Next j
Next i
With ActiveSheet.Shapes(1)
    .Fill.ForeColor.RGB = vbRed
    .TextFrame.HorizontalAlignment = xlHAlignRight
End With
End Sub

Sub InputData2()
Sheets(2).Activate
For i = 1 To 3
    For j = 1 To 3
        Sheets(j).Shapes(i).Fill.ForeColor.RGB = vbGreen
        'Sheets(j).Shapes(i).TextFrame.HorizontalAlignment = xlHAlignCenter
    Next j
Next i
With ActiveSheet.Shapes(2)
    .Fill.ForeColor.RGB = vbRed
    .TextFrame.HorizontalAlignment = xlHAlignRight
End With
frmRekam.Show
End Sub

Sub InputData3()
Sheets(3).Activate
For i = 1 To 3
    For j = 1 To 3
        Sheets(j).Shapes(i).Fill.ForeColor.RGB = vbGreen
        'Sheets(j).Shapes(i).TextFrame.HorizontalAlignment = xlHAlignCenter
    Next j
Next i
With ActiveSheet.Shapes(3)
    .Fill.ForeColor.RGB = vbRed
    .TextFrame.HorizontalAlignment = xlHAlignRight
End With
'frmData.Show
End Sub

Sub bukadatabase()

frmData.Show

End Sub

Sub hapusDB() 'digunakan untuk menghapus seluruh database

Call unprotectsheets

Dim answer As Integer

lastdata = shDatabase.Range("G" & Rows.Count).End(xlUp).row

answer = MsgBox("Apakah Anda yakin ingin menghapus database?" & vbNewLine & "*tidak bisa undo", vbOKCancel + vbInformation + vbDefaultButton2, "Peringatan")

    If answer = vbOK Then
    
        If lastdata = 5 Then
        
        shDropdown.Range("U7:U9").Value = 1
        
        Exit Sub
        
        Else
        
        shDatabase.Activate
    
        shDatabase.Range("G6:R" & lastdata).Select
    
        Selection.ClearContents
        
        shDropdown.Range("U7:U9").Value = 1
        
        End If
    
    End If

Call protectsheets
    
End Sub

Sub fillkosong()

Call unprotectsheets

Dim lastrow, i As Long

lastrow = shDatabase.Range("G" & Rows.Count).End(xlUp).row

i = 6

If lastrow = 5 Then

shDatabase.Range("G6:Q9999").Interior.Color = RGB(255, 255, 255)

Else

Do While i <= lastrow

    If shDatabase.Cells(i, 13).Value = 0 Then
    
    shDatabase.Range(Cells(i, 7), Cells(i, 17)).Interior.Color = RGB(255, 0, 0)
    
    End If
    
    i = i + 1
    
Loop

End If

Call protectsheets

End Sub

Sub bukadeleteddata()

Sheets(4).Activate

End Sub

Sub protectsheets()

Dim i As Long

For i = 1 To Sheets.Count

    If i <> 3 Then

    Sheets(i).Protect Password:="dhikarahim"
    
    End If
    
Next i

End Sub

Sub unprotectsheets()

Dim i As Long

For i = 1 To Sheets.Count

    Sheets(i).Unprotect Password:="dhikarahim"
    
Next i

End Sub
