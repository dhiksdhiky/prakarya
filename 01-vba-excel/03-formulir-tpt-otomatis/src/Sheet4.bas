Private Sub TextBox2_BeforeDragOver(ByVal Cancel As MSForms.ReturnBoolean, ByVal Data As MSForms.DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As MSForms.fmDragState, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)
    TextBox2.Value = ""
End Sub

Private Sub TextBox2_GotFocus()
    TextBox2.Value = ""
End Sub
