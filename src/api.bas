Option Explicit
' Funzioni di EST senza form, per provarlo e usarlo da riga di comando (acam esegui):
'   acam esegui EST.api.Esegui                 tecnologia salvata nelle impostazioni
'   acam esegui EST.api.Esegui s:laminato      tecnologia scelta (laminato, nobilitato, massello)
' Fa quello che fa il bottone VAI del form: pulisce le geometrie residue, estrae le features dal
' solido del disegno aperto e assegna le operazioni. Non salva le impostazioni.
' Ritorna un riassunto; un errore arriva ad acam con modulo e riga.

Public Function Esegui(Optional ByVal tipo As String = "", Optional ByVal estraiFeatures As Boolean = True, Optional ByVal assegnaOperazioni As Boolean = True) As String
    Dim MyDir As String: MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\EST"
    Dim drw As Drawing: Set drw = App.ActiveDrawing
    If drw.SolidParts.Count = 0 Then
        Esegui = "nessun solido nel disegno"
        Exit Function
    End If
    If drw.Geometries.Count > 0 Then drw.Clear True, False, True, True, True, False, False, False
    getSettings MyDir, LSS
    LSS.MyDir = MyDir
    If tipo <> "" Then LSS.tipo = tipo
    readINFO MyDir + "/tecnologie", LSS.tipo, INFO
    drw.ScreenUpdating = False
    Dim SOLID As SolidPart: Set SOLID = drw.SolidParts(1)
    AVVISI = ""
    'con piu' solidi EST lavora solo il primo: lo dico
    If drw.SolidParts.Count > 1 Then AVVISI = "il disegno ha " & drw.SolidParts.Count & " solidi: EST lavora solo il primo" & vbNewLine
    If estraiFeatures Then features.getFeatures SOLID, drw, INFO.FEATURE_info
    If assegnaOperazioni Then operazioni.assegna drw, SOLID, MyDir, INFO
    drw.ScreenUpdating = True
    drw.Refresh
    Esegui = "tipo=" & LSS.tipo & " geometrie=" & drw.Geometries.Count & " operazioni=" & drw.Operations.Count
    If AVVISI <> "" Then Esegui = Esegui & vbNewLine & "avvisi:" & vbNewLine & AVVISI
End Function
