Private Sub CommandButton1_Click()
Dim nama As Range
Dim npwp As Range
Set npwp = Range("K" & Rows.Count).End(xlUp) 'textbox1 = nama
Set nama = Range("L" & Rows.Count).End(xlUp) 'textbox2 = npwp
On Error GoTo err_handler
If Mid(TextBox2.Value, 3, 1) = "." Then
    If Len(TextBox2.Value) <> 20 Then
    MsgBox "NPWP harus 15 digit"
    GoTo err_handler
    End If
ElseIf Mid(TextBox2.Value, 3, 1) <> "." Then
    If Len(TextBox2.Value) <> 15 Then
    MsgBox "NPWP harus 15 digit"
    GoTo err_handler
    End If
End If
If Range("K4:K" & npwp.Row).Count = 10 Then
    Range("K4:M4").Delete Shift:=xlUp
    With npwp
        .Offset(1, 1).Value = UCase(TextBox1.Value)
        .Offset(1).Value = "'" & TextBox2.Value
        .Offset(1, 2).Value = Now()
    End With
Else
With npwp
        .Offset(1, 1).Value = UCase(TextBox1.Value)
        .Offset(1).Value = "'" & TextBox2.Value
        .Offset(1, 2).Value = Now()
    End With
End If

lastwp = Sheets(1).Cells(Rows.Count, "K").End(xlUp).Row
Sheets(1).Range("J4:M" & lastwp).Name = "wp"
Formulir.lstWP.RowSource = "wp"


Formulir.TextBox22.Value = npwp.Offset(1, 0).Value & " " & nama.Offset(1, 0).Value
Unload inputmanual
err_handler:
End Sub

Private Sub CommandButton2_Click()
Unload inputmanual
End Sub

