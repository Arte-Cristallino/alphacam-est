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
