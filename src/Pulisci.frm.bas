'----------- attivazione userform ------------------'
Private Sub UserForm_Activate()
    CLEAN = False
    SI.SetFocus
End Sub
'----------- NO -> esci ----------------------------'
Private Sub NO_Click()
    CLEAN = False
    Me.Hide
End Sub
'----------- SI -> continua ------------------------'
Private Sub SI_Click()
    CLEAN = True
    Me.Hide
End Sub
