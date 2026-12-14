Option Explicit
Function InitAlphacamAddIn(AcamVersion As Long) As Integer
    Dim frm As Frame
    Set frm = App.Frame
    frm.AddMenuItem2 "EST", "starter", acamMenuNEW, "NASCONDI"
    frm.AddButton frm.CreateButtonBar("EST"), "EST.bmp", frm.LastMenuCommandID
    InitAlphacamAddIn = 1
End Function
Function starter() 'funzione chiamata dal bottone che apre userform base'
    Main.Run
End Function
'dopo un DXF/DWG importato o un disegno aperto: i cerchi spezzati in piu' archi diventano un cerchio solo
'(una sola entrata quando si lavorano). Un errore qui non deve fermare l'apertura del disegno
Sub AfterInputCad(CadType As Integer, FileName As String)
    On Error GoTo fine
    If unisciCerchi(App.ActiveDrawing) > 0 Then App.ActiveDrawing.Redraw
fine:
End Sub
Sub AfterOpenFile(FileName As String)
    On Error GoTo fine
    If unisciCerchi(App.ActiveDrawing) > 0 Then App.ActiveDrawing.Redraw
fine:
End Sub
