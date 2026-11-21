

Private Sub cmbAdmin_Click()

frmAdmin.cmdSubmit.Caption = "Masuk"
End Sub

Private Sub cmbAdmin_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

frmAdmin.cmbAdmin.Value = ""

End Sub

Private Sub cmdSubmit_Click()

    If frmAdmin.cmbAdmin.Value = "Pilih Nama Petugas--->" Or frmAdmin.cmbAdmin.Value = "" Then
    
        MsgBox "Pilih Nama Petugas Dulu!"
        
        Exit Sub
    
    End If

    Application.UserName = frmAdmin.cmbAdmin.Text
    
    Unload Me

End Sub

Private Sub UserForm_Initialize()

    With frmAdmin
    
    .cmbAdmin.Text = "Pilih Nama Petugas--->"

    shDropdown.Range("P6", shDropdown.Range("P" & Rows.Count).End(xlUp)).Name = "Admin"
        
    .cmbAdmin.RowSource = "Admin"
    
    .cmbAdmin.Font.Size = 17
    
    .cmdSubmit.Font.Size = 13
    
    .cmdSubmit.Font.Bold = True
    
    .cmdSubmit.Caption = "Pilih pada Dropdown"
            
    End With
    
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then
    
    Cancel = True
    
    End If
        
End Sub
