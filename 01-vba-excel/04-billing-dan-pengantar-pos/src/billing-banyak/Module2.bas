
Sub printbillingsama()


'Application.ScreenUpdating = False

Dim i As String

With Sheets("nominal sama")

On Error GoTo errhandler

If .Range("J8").Value = "" Then GoTo err_handler

ActiveWindow.SelectedSheets.PrintOut From:=1, To:=1, Copies:=1, Collate:=True, _

        IgnorePrintAreas:=False

End With

Exit Sub

err_handler:

MsgBox "masukkan nama WP dan nominal biling!"

Range("J8").Select

errhandler:

Application.ScreenUpdating = True

End Sub



Sub printbillingbeda()

'Application.ScreenUpdating = False

Dim i As String

With Sheets("nominal beda2")

On Error GoTo errhandler

If .Range("L11").Value = "" Then GoTo err_handler

ActiveWindow.SelectedSheets.PrintOut From:=1, To:=1, Copies:=1, Collate:=True, _

        IgnorePrintAreas:=False

End With

Exit Sub

err_handler:

MsgBox "masukkan nama WP dan jumlah bulan!"

Range("L11").Select

errhandler:

Application.ScreenUpdating = True

End Sub

