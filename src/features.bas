' segno aggiunto a PRF dei segmenti in cima a una parete inclinata (svasature, smussi): resta sull'elemento
Private Const PRF_OBL As Double = 100000
'----------- launcher di features ----------------------------------------------'
Public Function getFeatures(ByRef SOLID As SolidPart, ByRef drw As Drawing, ByRef INFO As infoFEATURES)
    Dim facets As Variant: facets = SOLID.facets(INFO.facetErr)
    'inizializzo livello vuoti
    Dim X_lev(), Y_lev(), Z_lev() As Variant
    'estraggo features per coppie: XY, XZ, YZ (INDIPENDENTI)
    features.Z_facets facets, drw, Z_lev, SOLID, INFO
    features.Y_facets facets, drw, Y_lev, SOLID, INFO, Z_lev
    features.X_facets facets, drw, X_lev, SOLID, INFO, Z_lev
    
End Function
Public Function RemoveUsed(ByRef V As Variant, i As Variant)
    Dim j As Integer
    If i = Empty Then
        Exit Function
    End If
    If eq(V(i + 1), V(i + 4)) And eq(V(i + 1), V(i + 7)) Then
        Exit Function
    End If
    If eq(V(i), V(i + 3)) And eq(V(i), V(i + 6)) Then
        Exit Function
    End If
    For j = 0 To 8
        V(i + j) = vbNull
    Next j
End Function
'--------- estraggo facets perpendicolari a Z -----------------------------------'
Public Function Z_facets(ByRef V As Variant, ByRef drw As Drawing, ByRef Z_lev As Variant, SOLID As SolidPart, ByRef INFO As infoFEATURES)
    Dim i As Long
    Dim k As Long: k = 0
    Dim H As Long: H = 0
    Dim geoInt As GeoCad: Set geoInt = drw.CreateCadGeometry
    Dim geoEst As GeoCad: Set geoEst = drw.CreateCadGeometry
    Dim PRF As Double
    '------------ definisco piano per geometrie ---------------------------------'
    Dim SOPRA As WorkPlane
    Set SOPRA = drw.CreateWorkPlane(SOLID.minX, SOLID.MinY, SOLID.maxZ, SOLID.MaxX, SOLID.MinY, SOLID.maxZ, SOLID.minX, SOLID.maxY, SOLID.maxZ)
    SOPRA.Name = "SOPRA"
    Dim lyr As Layer
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    '----------- proposte di connessioni ----------------------------------------'
    Dim PRPint() As Variant
    Dim PRPest() As Variant
    'quote dove finisce una parete inclinata (svasatura, smusso): li' comincia quello che sta sotto (fusto, altro cono)
    Dim Z_giunti() As Variant
    'oltre questa distanza (vista dall'alto) il terzo vertice non sta sotto lo spigolo: parete inclinata
    Dim tollObl As Double: tollObl = 2 * INFO.facetErr + 0.01
    For i = LBound(V) To UBound(V) Step 9
        'facets con 3 z uguali non servono per stampare segmenti
        If Not (eq(V(i + 2), V(i + 5)) And eq(V(i + 2), V(i + 8))) Then
            'P1z = P2z
            If eq(V(i + 2), V(i + 5)) Then
                'salvo solo i segmenti in alto (non ho doppioni)
                If V(i + 2) > V(i + 8) Then
                    spigolo PRPint, k, Z_giunti, V(i), V(i + 1), V(i + 2), V(i + 3), V(i + 4), V(i + 5), V(i + 6), V(i + 7), V(i + 8), i, SOLID, tollObl
                'se P1z = P2z = SOLID.minZ --> lo uso per estrarre profilo da sotto
                ElseIf eq(V(i + 2), SOLID.minZ) Then
                    connections PRPest, V(i), V(i + 1), SOLID.maxZ, V(i + 3), V(i + 4), SOLID.maxZ, -1, H, i
                End If
            ElseIf eq(V(i + 5), V(i + 8)) Then
                If V(i + 5) > V(i + 2) Then
                    spigolo PRPint, k, Z_giunti, V(i + 3), V(i + 4), V(i + 5), V(i + 6), V(i + 7), V(i + 8), V(i), V(i + 1), V(i + 2), i, SOLID, tollObl
                ElseIf eq(V(i + 5), SOLID.minZ) Then
                    connections PRPest, V(i + 3), V(i + 4), SOLID.maxZ, V(i + 6), V(i + 7), SOLID.maxZ, -1, H, i
                End If
            ElseIf eq(V(i + 2), V(i + 8)) Then
                If V(i + 2) > V(i + 5) Then
                    spigolo PRPint, k, Z_giunti, V(i), V(i + 1), V(i + 2), V(i + 6), V(i + 7), V(i + 8), V(i + 3), V(i + 4), V(i + 5), i, SOLID, tollObl
                ElseIf eq(V(i + 2), SOLID.minZ) Then
                    connections PRPest, V(i), V(i + 1), SOLID.maxZ, V(i + 6), V(i + 7), SOLID.maxZ, -1, H, i
                End If
            End If
        'se sono 3 zeta uguali salvo livello per piano
        Else
            newItem Z_lev, V(i + 2)
        End If
    Next i
    '--------- ordino i livelli di Z (per prendere livello sotto) ------------------'
    Quicksort Z_lev, LBound(Z_lev), UBound(Z_lev)
    Dim minZ As Double: minZ = Z_lev(0)
    Dim maxZ As Double: maxZ = Z_lev(UBound(Z_lev))
    
    '--------------------- stampo da PRPmax ----------------------------------------'
    'dizionario per salvare profondità
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    'dizionario per salvare indici di V da cancellare
    Dim Vdict As Object: Set Vdict = CreateObject("Scripting.Dictionary")
    Dim chiave As String
    'stampo i segmenti che stanno su un piano, e quelli che partono da una giunzione (il fusto o un secondo
    'cono sotto una svasatura); controllo se path vuoto (valgono anche aperti).
    'Il segmento in cima a una parete inclinata porta nell'attributo PRF anche il segno PRF_OBL e la corsa in pianta
    '(codificaObl): l'attributo dell'elemento e' l'unica cosa che arriva sicura fino al profilo
    Dim emptyPathInt As Boolean: emptyPathInt = True
    If Not Not (PRPint) Then
        For i = LBound(PRPint, 2) To UBound(PRPint, 2)
            If IsInArray(Z_lev, PRPint(2, i)) Or IsInArray(Z_giunti, PRPint(2, i)) Then
                geoInt.AddLineWithAttribute PRPint(0, i), PRPint(1, i), PRPint(2, i), PRPint(3, i), PRPint(4, i), PRPint(5, i), "PRF", _
                    IIf(PRPint(8, i), codificaObl(PRPint(6, i), PRPint(9, i)), PRPint(6, i))
                'aggiorno dizionario con V stampati
                chiave = Low(PRPint(0, i), PRPint(3, i)) & "_" & Low(PRPint(1, i), PRPint(4, i)) & "_" & Low(PRPint(2, i), PRPint(5, i)) & "_" & _
                            Up(PRPint(0, i), PRPint(3, i)) & "_" & Up(PRPint(1, i), PRPint(4, i)) & "_" & Up(PRPint(2, i), PRPint(5, i))
                Vdict(chiave) = PRPint(7, i)
                emptyPathInt = False
            End If
        Next
    End If
    '-------------- correggo i segmenti di geoMax in archi + aggiorno dict ---------'
    If Not emptyPathInt Then
        Dim patsInt As Paths
        Dim pat As path
        Dim elem As Element
        'con geo.finish chiudo tutte le linee a contatto e forma profili chiusi --> assegno a parhs object
        Set patsInt = geoInt.Finish
        'assegno profondità a ogni path e fitto a archi e linee
        For Each pat In patsInt
            If pat.Closed = True Then
                '-------- profondità elemento meno fondo per archi (e cerchi) ------'
                'un profilo tutto in cima a pareti inclinate (svasatura) prende l'altezza del cono;
                'in un profilo misto gli elementi inclinati non contano, come prima (segnale di spessore)
                PRF = SOLID.maxZ - SOLID.minZ
                Dim prfObl As Double: prfObl = SOLID.maxZ - SOLID.minZ
                Dim nObl As Long: nObl = 0
                Dim nElem As Long: nElem = 0
                Dim corsaTot As Double: corsaTot = 0
                Dim prfE As Double, corsaE As Double
                For Each elem In pat.Elements
                    nElem = nElem + 1
                    If elem.Attribute("PRF") >= PRF_OBL / 2 Then
                        nObl = nObl + 1
                        decodificaObl elem.Attribute("PRF"), prfE, corsaE
                        If prfE < prfObl Then prfObl = prfE
                        corsaTot = corsaTot + corsaE
                    ElseIf elem.Attribute("PRF") < PRF Then
                        PRF = elem.Attribute("PRF")
                    End If
                Next elem
                pat.Attribute("obliquo") = 0
                If nObl > 0 And nObl = nElem Then
                    PRF = prfObl
                    pat.Attribute("obliquo") = 1
                    'di quanto la parete rientra scendendo di PRF: con PRF da' l'angolo della svasatura
                    pat.Attribute("corsa") = corsaTot / nObl
                End If
                'PRF = pat.Elements(1).Attribute("PRF") 'non 100% sicuro ma probabile
                pat.FitLines INFO.linErr
                pat.FitArcs INFO.cordErr, INFO.cordRmax
                'FitArcs lascia a pezzi i cerchi piccoli (poligono di faccette) o interrotti da un altro foro
                cerchioDaFaccette pat, drw, tollObl
                '------------- aggiorno il dict con archi già fittati ----------------------------'
                For Each elem In pat.Elements
                    'rimuovo da V i punti usati --> leggo dal dizionario
                    RemoveUsed V, Vdict(Low(elem.StartXG, elem.EndXG) & "_" & Low(elem.StartYG, elem.EndYG) & "_" & Low(elem.StartZG, elem.EndZG) & "_" & _
                            Up(elem.StartXG, elem.EndXG) & "_" & Up(elem.StartYG, elem.EndYG) & "_" & Up(elem.StartZG, elem.EndZG))
                    'riassegno profondità persa a nuovo arco (e tolgo il segno di parete inclinata)
                    If elem.IsArc Or elem.Attribute("PRF") >= PRF_OBL / 2 Then
                        dict(Low(elem.StartXG, elem.EndXG) & "_" & Low(elem.StartYG, elem.EndYG) & "_" & _
                            Up(elem.StartXG, elem.EndXG) & "_" & Up(elem.StartYG, elem.EndYG)) = PRF
                    Else
                        dict(Low(elem.StartXG, elem.EndXG) & "_" & Low(elem.StartYG, elem.EndYG) & "_" & _
                            Up(elem.StartXG, elem.EndXG) & "_" & Up(elem.StartYG, elem.EndYG)) = elem.Attribute("PRF")
                    End If
                Next elem
                'quota del profilo: StartZG vale per linee e archi (CenterZG solo per gli archi: con le linee dava 0)
                pat.Attribute(Z_TOP) = pat.Elements(1).StartZG  'livello sopra
                pat.Attribute(Z_BOTTOM) = pat.Elements(1).StartZG - PRF  'livello sotto
                'porto il profilo sul piano di cima tenendolo dov'e' in pianta (SetWorkPlane reinterpreta le
                'coordinate senza convertirle: un profilo sotto la cima finiva spostato dell'origine del piano)
                pat.ProjectGeometryToParallelWorkPlane SOPRA
            Else
                'non mi servono i path aperti --> cancello
                pat.Delete
            End If
        Next pat
    End If
    '------- creo profilo esterno visto da sotto e portato in alto ------------------'
    Dim emptyPathEst As Boolean: emptyPathEst = True
    For i = LBound(PRPest, 2) To UBound(PRPest, 2)
        geoEst.AddLineWithAttribute PRPest(0, i), PRPest(1, i), PRPest(2, i), PRPest(3, i), PRPest(4, i), PRPest(5, i), "PRF", -1
        'rimuovo direttamente i punti esterni da V
        RemoveUsed V, PRPest(7, i)
        emptyPathEst = False
    Next i
    Dim patsEst As Paths
    If Not emptyPathEst Then
        Set patsEst = geoEst.Finish
    End If
    '---------- cerco profilo con lunghezza massima di Est e Max ---------------------'
    Dim iInt, iEST As Long
    Dim Lint, Lest As Double
    Lint = 0
    Lest = 0
    'prima decido per tutti da dove si raggiungono (con le quote di partenza), poi cambio quote e scarto:
    'cosi' nessun profilo perde il genitore a meta' giro
    Dim cerchio As Boolean, ragg As Boolean, zInizio As Double
    Dim zDa() As Double: ReDim zDa(1 To patsInt.Count)
    Dim raggiunto() As Boolean: ReDim raggiunto(1 To patsInt.Count)
    For i = 1 To patsInt.Count
        If patsInt(i).length > 0 Then
            raggiunto(i) = raggiungibile(patsInt(i), patsInt, SOLID.maxZ, 0, zInizio)
            zDa(i) = zInizio
        End If
    Next i
    'profilo con lunghezza massima da patsMax
    For i = 1 To patsInt.Count
        '----------- assegno proprietà -----------------------------------------------'
        If patsInt(i).length > 0 Then
              cerchio = patsInt(i).Elements.Count = 1 And patsInt(i).Elements(1).IsArc And eq(patsInt(i).Elements(1).IncludedAngle, 360)
              ragg = raggiunto(i)
              'sotto una parete inclinata che non si lavora si comincia dalla cima della catena
              If ragg And patsInt(i).Attribute("obliquo") <> 1 Then patsInt(i).Attribute(Z_TOP) = zDa(i)
              If patsInt(i).Attribute("obliquo") = 1 Then
                    'parete inclinata tutto intorno: svasatura (cerchio) o smusso (altre forme), fino al fondo del cono;
                    'se non si raggiunge dall'alto (raccordo sul fondo, cono visto da sotto) non e' una lavorazione da qui
                    If Not ragg Then
                        patsInt(i).Attribute("scarta") = 1
                    ElseIf cerchio Then
                        patsInt(i).Attribute("tipo") = "SVASA"
                        Set lyr = drw.CreateLayer("SVASA")
                        patsInt(i).SetLayer lyr
                    Else
                        patsInt(i).Attribute("tipo") = "SMUSSO"
                        Set lyr = drw.CreateLayer("SMUSSO")
                        patsInt(i).SetLayer lyr
                    End If
              ElseIf cerchio And isForo(Round(2 * patsInt(i).Elements(1).Radius, 0)) Then
                    'foro sulla faccia superiore, o sul fondo di un profilo che si lavora dall'alto (lamatura,
                    'fusto sotto una svasatura); i fori che partono da sotto non si fanno da qui
                    If ragg Then
                        patsInt(i).Attribute("tipo") = "CV"
                        '----------------- setto layer FORO ------------------------------------------'
                        Set lyr = drw.CreateLayer("FORID" & CStr(Round(2 * patsInt(i).Elements(1).Radius, 0)))
                        patsInt(i).SetLayer lyr
                        patsInt(i).Group = 1
                        patsInt(i).Attribute("used") = 0
                    Else
                        patsInt(i).Attribute("scarta") = 1
                    End If
              'svuotamento interno (sicuramente chiuso poi correggo)
              Else
                    patsInt(i).Attribute("tipo") = "PCI"
                    If eq(patsInt(i).Attribute(Z_BOTTOM) - SOLID.minZ, 0) Then
                        '---------- setto layer INT --------------------------------------'
                        Set lyr = drw.CreateLayer("INT")
                        patsInt(i).SetLayer lyr
                    Else
                        '---------- setto layer SVUOTAM -----------------------------------'
                        Set lyr = drw.CreateLayer("SVUOTA")
                        patsInt(i).SetLayer lyr
                    End If
              End If
        End If
        '------------- ricerca massimo (non uno smusso: il bordo inclinato sta fuori dal profilo vero) ----'
        If patsInt(i).length > Lint Then
            If patsInt(i).Attribute("obliquo") <> 1 And patsInt(i).Attribute("scarta") <> 1 Then
                Lint = patsInt(i).length
                iInt = i
            End If
        End If
    Next i
    For i = 1 To patsInt.Count
        If patsInt(i).length > 0 Then
            If patsInt(i).Attribute("scarta") = 1 Then patsInt(i).Delete
        End If
    Next i
    '-------------- profilo con lunghezza massima da patsEst --------------------------'
    For i = 1 To patsEst.Count
      If patsEst(i).length > Lest Then
          Lest = patsEst(i).length
          iEST = i
      End If
    Next i
    '-------------- salvo solo l'esterno ----------------------------------------------'
    patsEst(iEST).FitLines INFO.linErr
    patsEst(iEST).FitArcs INFO.cordErr, INFO.cordRmax
    Dim pEst As path: Set pEst = patsEst(iEST).Copy
    patsEst.Delete
    
riprova:
    '------ svuotamento sopra lo faccio (Amax < Aest) ----------------------------------'
    If patsInt(iInt).GetArea(acamBLUE) < pEst.GetArea(acamBLUE) - INFO.Aerr Then
        '------- profilo esterno deve avere profondità totale + assegno workplane ------'
        pEst.Attribute(Z_TOP) = 0#
        pEst.Attribute(Z_BOTTOM) = -SOLID.maxZ + SOLID.minZ
        pEst.Attribute("tipo") = "PCE"
        '-------------- setto layer EST -----------------------------------------------'
        Set lyr = drw.CreateLayer("EST")
        pEst.SetLayer lyr
        '--- seleziono tutti i paths per svuotamento e li metto in unico --------------'
        Dim pInt As Paths: Set pInt = drw.CreatePathCollection
        For Each pat In patsInt
            'aggiungo solo se svuotamento e tocca bordo esterno
            If pat.Attribute("tipo") = "PCI" And pat.TestIntersectPath(pEst, 0, 0) Then
                pInt.Add pat
            End If
        Next pat
        'svuotamento
        svuotaEXT drw, pInt, pEst, dict, Z_lev, SOLID, INFO
    '------- se (Amax > Aest) bounding box --> riprova --------------------------------'
    ElseIf patsInt(iInt).GetArea(acamBLUE) > pEst.GetArea(acamBLUE) + INFO.Aerr Then
        pEst.ReplaceElements drw.CreateRectangle(SOLID.minX, SOLID.MinY, SOLID.MaxX, SOLID.maxY)
        GoTo riprova
    '-------- se (Amax = Aest) fine ---------------------------------------------------'
    Else
        'se non serve cancella patsEst e mando a fondo pMax
        pEst.Delete
        patsInt(iInt).Attribute(Z_TOP) = 0#
        patsInt(iInt).Attribute(Z_BOTTOM) = -SOLID.maxZ + SOLID.minZ
        patsInt(iInt).Attribute("tipo") = "PCE"
        '-------------- setto layer EST ------------------------------------------------'
        Set lyr = drw.CreateLayer("EST")
        patsInt(iInt).SetLayer lyr
    End If
    '-------- modifico Z_lev per Yfacets e Xfacets -------------------------------------'
    ReDim Z_lev(1)
    Z_lev(0) = minZ
    Z_lev(1) = maxZ
End Function

'--------- estraggo facets perpendicolari a Y -----------------------'
Public Function Y_facets(ByRef V As Variant, ByRef drw As Drawing, ByRef Y_lev As Variant, SOLID As SolidPart, ByRef INFO As infoFEATURES, Z_lev As Variant)
    Dim i As Long
    Dim k As Long: k = 0
    Dim geo As GeoCad: Set geo = drw.CreateCadGeometry
    Dim PRF As Double
    '------------ definisco piani per geometrie ---------------------------------'
    Dim FRONTALE As WorkPlane
    Set FRONTALE = drw.CreateWorkPlane(SOLID.minX, SOLID.MinY, SOLID.maxZ, SOLID.MaxX, SOLID.MinY, SOLID.maxZ, SOLID.minX, SOLID.MinY, SOLID.maxZ + 1)
    FRONTALE.Name = "FRONTALE"
    Dim POSTERIORE As WorkPlane
    Set POSTERIORE = drw.CreateWorkPlane(SOLID.minX, SOLID.maxY, SOLID.maxZ, SOLID.minX - 1, SOLID.maxY, SOLID.maxZ, SOLID.minX, SOLID.maxY, SOLID.maxZ + 1)
    POSTERIORE.Name = "POSTERIORE"
    Dim lyr As Layer
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    '----------- proposte di connessioni ----------------------------------------'
    Dim PRP() As Variant
    For i = 0 To UBound(V) Step 9
        If Not IsNull(V(i)) Then
            '3 punti su stesso piano non salvo segmento
            If Not (eq(V(i + 1), V(i + 4)) And eq(V(i + 1), V(i + 7))) Then
                If eq(V(i + 1), V(i + 4)) Then
                    If Not (IsInArray(Z_lev, V(i + 2)) Or IsInArray(Z_lev, V(i + 5))) Then
                        PRF = V(i + 1) - V(i + 7)
                        connections PRP, V(i), V(i + 1), V(i + 2), V(i + 3), V(i + 4), V(i + 5), PRF, k, i
                    End If
                ElseIf eq(V(i + 4), V(i + 7)) Then
                    If Not (IsInArray(Z_lev, V(i + 5)) Or IsInArray(Z_lev, V(i + 8))) Then
                        PRF = V(i + 4) - V(i + 1)
                        connections PRP, V(i + 3), V(i + 4), V(i + 5), V(i + 6), V(i + 7), V(i + 8), PRF, k, i
                    End If
                ElseIf eq(V(i + 1), V(i + 7)) Then
                    If Not (IsInArray(Z_lev, V(i + 2)) Or IsInArray(Z_lev, V(i + 8))) Then
                        PRF = V(i + 1) - V(i + 4)
                        connections PRP, V(i + 6), V(i + 7), V(i + 8), V(i), V(i + 1), V(i + 2), PRF, k, i
                    End If
                End If
            Else
                '3 punti stesso y definiscono piano --> salvo y
                newItem Y_lev, V(i + 1)
            End If
        End If
    Next i
    '---------------- stampo solo segmenti --------------------------------------'
    Dim emptyPath As Boolean: emptyPath = True
    'dizionario facciette V
    Dim Vdict As Object: Set Vdict = CreateObject("Scripting.Dictionary")
    If Not (Not PRP) Then
        For i = 0 To UBound(PRP, 2)
            'faccia frontale
            If eq(PRP(1, i), Min(Y_lev)) Then
                geo.AddLineWithAttribute PRP(0, i), PRP(1, i), PRP(2, i), PRP(3, i), PRP(4, i), PRP(5, i), "PRF", -PRP(6, i)
                'aggiorno dizionario
                Vdict(Low(PRP(0, i), PRP(3, i)) & "_" & Low(PRP(1, i), PRP(4, i)) & "_" & Low(PRP(2, i), PRP(5, i)) & "_" & _
                            Up(PRP(0, i), PRP(3, i)) & "_" & Up(PRP(1, i), PRP(4, i)) & "_" & Up(PRP(2, i), PRP(5, i))) = PRP(7, i)
                emptyPath = False
            'faccia posteriore
            ElseIf eq(PRP(1, i), Max(Y_lev)) Then
                geo.AddLineWithAttribute PRP(0, i), PRP(1, i), PRP(2, i), PRP(3, i), PRP(4, i), PRP(5, i), "PRF", PRP(6, i)
                'aggiorno dizionario
                Vdict(Low(PRP(0, i), PRP(3, i)) & "_" & Low(PRP(1, i), PRP(4, i)) & "_" & Low(PRP(2, i), PRP(5, i)) & "_" & _
                            Up(PRP(0, i), PRP(3, i)) & "_" & Up(PRP(1, i), PRP(4, i)) & "_" & Up(PRP(2, i), PRP(5, i))) = PRP(7, i)
                emptyPath = False
            End If
        Next
    End If
    If Not emptyPath Then
        'correggo i segmenti in archi
        Dim pats As Paths
        Dim pat As path
        Dim elem As Element
        Set pats = geo.Finish
        'setto le profondità (unico caso fori --> profilo chiuso --> elements stessa profondità)
        For Each pat In pats
            If pat.Closed = True Then
                '----- cerco PRF max tra elem del path per limitare smerdature facets -------------'
                PRF = 0
                For Each elem In pat.Elements
                    If elem.Attribute("PRF") > PRF Then
                        PRF = elem.Attribute("PRF")
                    End If
                    'rimuovo punti usati da V --> leggo dizionario
                    RemoveUsed V, Vdict(Low(elem.StartXG, elem.EndXG) & "_" & Low(elem.StartYG, elem.EndYG) & "_" & Low(elem.StartZG, elem.EndZG) & "_" & _
                            Up(elem.StartXG, elem.EndXG) & "_" & Up(elem.StartYG, elem.EndYG) & "_" & Up(elem.StartZG, elem.EndZG))
                Next elem
                pat.FitLines INFO.linErr
                pat.FitArcs INFO.cordErr, INFO.cordRmax
                '---------- assegno profondità max ------------------------------------------------'
                pat.Attribute(Z_TOP) = 0#
                pat.Attribute(Z_BOTTOM) = -PRF
                'assegno subito proprietà [tipo] e [valore] = raggio --> ricerca facile dopo
                If pat.Elements.Count = 1 And pat.Elements(1).IsArc And eq(pat.Elements(1).IncludedAngle, 360) And isForo(Round(2 * pat.Elements(1).Radius, 0)) Then
                    pat.Attribute("tipo") = "CO"
                    '------------- setto layer FORO ------------------------------------------'
                    Set lyr = drw.CreateLayer("FORID" & CStr(Round(2 * pat.Elements(1).Radius, 0)))
                    pat.SetLayer lyr
                    pat.Attribute("used") = 0
                Else
                    pat.Attribute("tipo") = "PCL"
                    '---------- setto layer INCASTRO -----------------------------------------------'
                    Set lyr = drw.CreateLayer("INCASTRO")
                    pat.SetLayer lyr
                End If
                '--------- setto gruppo -----------------------------------------------------------'
                If pat.GetWorkPlane.Name = "FRONTALE" Then
                    pat.Group = 2
                Else
                    pat.Group = 3
                End If
            Else
                pat.Delete
            End If
        Next pat
    End If
End Function
'--------- estraggo facets perpendicolari a X -----------------------'
Public Function X_facets(ByRef V As Variant, ByRef drw As Drawing, ByRef X_lev As Variant, SOLID As SolidPart, ByRef INFO As infoFEATURES, Z_lev As Variant)
    Dim i, k As Long: k = 0
    Dim geo As GeoCad: Set geo = drw.CreateCadGeometry
    Dim PRF As Double
    '------------ definisco piani per geometrie ---------------------------------'
    Dim DESTRA As WorkPlane
    Set DESTRA = drw.CreateWorkPlane(SOLID.MaxX, SOLID.MinY, SOLID.maxZ, SOLID.MaxX, SOLID.maxY, SOLID.maxZ, SOLID.MaxX, SOLID.MinY, SOLID.maxZ + 1)
    DESTRA.Name = "DESTRA"
    Dim SINISTRA As WorkPlane
    Set SINISTRA = drw.CreateWorkPlane(SOLID.minX, SOLID.MinY, SOLID.maxZ, SOLID.minX, SOLID.MinY - 1, SOLID.maxZ, SOLID.minX, SOLID.MinY, SOLID.maxZ + 1)
    SINISTRA.Name = "SINISTRA"
    Dim lyr As Layer
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    '----------- proposte di connessioni ----------------------------------------'
    Dim PRP() As Variant
    For i = 0 To UBound(V) Step 9
        If Not IsNull(V(i)) Then
            '3 punti constesso X non servono (non salvo segmento)
            If Not (eq(V(i), V(i + 3)) And eq(V(i), V(i + 6))) Then
                If eq(V(i), V(i + 3)) Then
                    If Not (IsInArray(Z_lev, V(i + 2)) Or IsInArray(Z_lev, V(i + 5))) Then
                        PRF = V(i) - V(i + 6)
                        connections PRP, V(i), V(i + 1), V(i + 2), V(i + 3), V(i + 4), V(i + 5), PRF, k
                    End If
                ElseIf eq(V(i + 3), V(i + 6)) Then
                    If Not (IsInArray(Z_lev, V(i + 5)) Or IsInArray(Z_lev, V(i + 8))) Then
                        PRF = V(i + 3) - V(i)
                        connections PRP, V(i + 3), V(i + 4), V(i + 5), V(i + 6), V(i + 7), V(i + 8), PRF, k
                    End If
                ElseIf eq(V(i), V(i + 6)) Then
                    If Not (IsInArray(Z_lev, V(i + 2)) Or IsInArray(Z_lev, V(i + 8))) Then
                        PRF = V(i) - V(i + 3)
                        connections PRP, V(i + 6), V(i + 7), V(i + 8), V(i), V(i + 1), V(i + 2), PRF, k
                    End If
                End If
            Else
                '3 punti stesso X definiscono piano --> salvo X
                newItem X_lev, V(i)
            End If
        End If
    Next i
    '--------------- stampo solo segmenti ---------------------------------'
    Dim emptyPath As Boolean: emptyPath = True
    If Not Not (PRP) Then
        For i = 0 To UBound(PRP, 2)
            If eq(PRP(0, i), Min(X_lev)) Then
                geo.AddLineWithAttribute PRP(0, i), PRP(1, i), PRP(2, i), PRP(3, i), PRP(4, i), PRP(5, i), "PRF", -PRP(6, i)
                emptyPath = False
            ElseIf eq(PRP(0, i), Max(X_lev)) Then
                geo.AddLineWithAttribute PRP(0, i), PRP(1, i), PRP(2, i), PRP(3, i), PRP(4, i), PRP(5, i), "PRF", PRP(6, i)
                emptyPath = False
            End If
        Next
    End If
    'correggo i segmenti in archi
    If Not emptyPath Then
        Dim pats As Paths
        Dim pat As path
        Set pats = geo.Finish
        'setto le profondità (unico caso fori --> profilo chiuso --> elements stessa profondità)
        For Each pat In pats
            If pat.Closed Then
                '----- cerco PRF max tra elem del path per limitare smerdature facets -------------'
                PRF = 0
                For Each elem In pat.Elements
                    If elem.Attribute("PRF") > PRF Then
                        PRF = elem.Attribute("PRF")
                    End If
                Next elem
                pat.FitLines INFO.linErr
                pat.FitArcs INFO.cordErr, INFO.cordRmax
                '---------- assegno profondità max ------------------------------------------------'
                pat.Attribute(Z_TOP) = 0#
                pat.Attribute(Z_BOTTOM) = -PRF
                'assegno subito proprietà [tipo] e [valore] = raggio --> ricerca facile dopo
                If pat.Elements.Count = 1 And pat.Elements(1).IsArc And eq(pat.Elements(1).IncludedAngle, 360) And isForo(Round(2 * pat.Elements(1).Radius, 0)) Then
                    pat.Attribute("tipo") = "CO"
                    '---------- setto layer FORO ------------------------------------------'
                    Set lyr = drw.CreateLayer("FORID" & CStr(Round(2 * pat.Elements(1).Radius, 0)))
                    pat.SetLayer lyr
                    pat.Attribute("used") = 0
                Else
                    pat.Attribute("tipo") = "PCL"
                    Set lyr = drw.CreateLayer("INCASTRO")
                    pat.SetLayer lyr
                End If
                '--------------- setto gruppo ----------------------------------------------'
                If pat.GetWorkPlane.Name = "DESTRA" Then
                    pat.Group = 4
                Else
                    pat.Group = 5
                End If
            Else
                pat.Delete
            End If
        Next pat
    End If
End Function
'----------- creo profili esterni per svuotamento ----------------------'
Public Function svuotaEXT(ByRef drw As Drawing, ByRef pInt As Paths, ByRef EST As path, dict As Object, Z_lev As Variant, ByRef SOLID As SolidPart, ByRef INFO As infoFEATURES)
    '------- ridefinisco attibuti -----------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim p As path
    '------- copio il path perchè altro mi serve intero -------------'
    Dim pEst As path: Set pEst = EST.Copy
    '---- taglio EST dove tocca INT e metto in collezione path ------'
    pInt.Selected = True
    Dim ESTtmp As Paths: Set ESTtmp = drw.CreatePathCollection
    Dim cut As Paths: Set cut = pEst.BreakWithCuttingGeos
    ESTtmp.Append cut, 1, cut.Count
    ESTtmp.Add pEst
    '------ esplodo INT e metto in collezione -----------------------'
    Dim INTtmp As Paths: Set INTtmp = drw.CreatePathCollection
    Dim tmp As Paths 'lo uso come temp per esplodere
    For Each p In pInt
        Set tmp = p.Explode
        INTtmp.Append tmp, 1, tmp.Count
    Next p
    '-------- lookup table percorso INT -----------------------------'
    Dim nINT As Integer: nINT = INTtmp.Count
    ReDim lutINT(1 To nINT) As Boolean
    For i = 1 To nINT
      lutINT(i) = False
    Next
    '-------- lookup table percorso EST -----------------------------'
    Dim nEST As Integer: nEST = ESTtmp.Count
    ReDim lutEST(1 To nEST) As Boolean
    For i = 1 To nEST
      lutEST(i) = False
    Next
    '------- segno doppi in lookup table di EST e MAX ---------------'
    For i = 1 To nEST
        For j = 1 To nINT
            If samePath(ESTtmp(i), INTtmp(j)) Then
                lutEST(i) = True
                lutINT(j) = True
            End If
        Next j
    Next i
    '-------- costruisco geocad con i path singoli ------------------'
    Dim geo As GeoCad: Set geo = drw.CreateCadGeometry
    'aggiungo path residui di MAX
    For i = LBound(lutINT) To UBound(lutINT)
      If Not lutINT(i) Then
          stampGeo geo, INTtmp(i), "i"
      End If
    Next
    'aggiungo path residui di EST
    For i = LBound(lutEST) To UBound(lutEST)
        If Not lutEST(i) Then
            stampGeo geo, ESTtmp(i), "e"
        End If
    Next
    '---------- salvo tutto dentro paths ----------------------------'
    Dim tasca As Paths: Set tasca = geo.Finish
    '----- elimino percorsi non necessari (quelli che ho copiato) ---'
    INTtmp.Delete
    ESTtmp.Delete
    pInt.Delete
    pEst.Delete
    '---------- assegno profondità ----------------------------------'
    Dim key As String
    Dim PRF As Variant
    Dim pat As path
    If Not tasca Is Nothing Then
        For Each pat In tasca
          'leggo profondità dal dict
          PRF = pathPRF(pat, dict, SOLID)
          'correggo profondità su base Z_lev (aiuta con smerdature facets + sicurezza da rettangolo)
          correggiPRF PRF, Z_lev
          'assegno profondità
          pat.Attribute(Z_TOP) = 0#
          pat.Attribute(Z_BOTTOM) = -PRF
          pat.Attribute("tipo") = "PAE"
          '-------------- setto layer ---------------------------------------------------'
          Dim lyr As Layer: Set lyr = drw.CreateLayer("SVUOTA")
          pat.SetLayer lyr
          'cancello eventuali percorsi aperti o con aree piccolissime
          If Not pat.Closed Or pat.GetArea(acamBLUE) < INFO.Aerr Then
              pat.Delete
          End If
        Next pat
    End If
End Function
'------- aggiorno PROPOSAL di connessioni che poi verifico ----------------------'
Private Function connections(ByRef PROPOSAL As Variant, X1, y1, Z1, X2, y2, Z2, PRF As Variant, ByRef k As Long, Optional indx As Variant, Optional obliquo As Boolean = False, Optional corsa As Double = 0)
    'propongo delle connessioni (8: segmento in cima a una parete inclinata, 9: di quanto la parete rientra in pianta)
    ReDim Preserve PROPOSAL(9, k) As Variant
    PROPOSAL(0, k) = X1
    PROPOSAL(1, k) = y1
    PROPOSAL(2, k) = Z1
    PROPOSAL(3, k) = X2
    PROPOSAL(4, k) = y2
    PROPOSAL(5, k) = Z2
    PROPOSAL(6, k) = PRF
    PROPOSAL(7, k) = indx
    PROPOSAL(8, k) = obliquo
    PROPOSAL(9, k) = corsa
    k = k + 1
End Function
'------- confronto due path per verificare se uguali (x componente) -------------'
Public Function samePath(P1 As path, P2 As path) As Boolean
    'if + exit function --> più veloce mediamente
    samePath = True
    'se N_elem diverso sicuramente paths diversi
    If Not (P1.Elements.Count = P2.Elements.Count) Then
        samePath = False
        Exit Function
    End If
    Dim i As Long
    For i = 1 To P1.Elements.Count
        If Not P1.Elements(i).IsLine = P2.Elements(i).IsLine Then
            samePath = False
            Exit Function
        ElseIf Not P1.Elements(i).IsArc = P2.Elements(i).IsArc Then
            samePath = False
            Exit Function
        ElseIf Not (eq(P1.Elements(i).StartXG, P2.Elements(i).StartXG) Or eq(P1.Elements(i).StartXG, P2.Elements(i).EndXG)) Then
            samePath = False
            Exit Function
        ElseIf Not (eq(P1.Elements(i).EndXG, P2.Elements(i).EndXG) Or eq(P1.Elements(i).EndXG, P2.Elements(i).StartXG)) Then
            samePath = False
            Exit Function
        ElseIf Not (eq(P1.Elements(i).StartYG, P2.Elements(i).StartYG) Or eq(P1.Elements(i).StartYG, P2.Elements(i).EndYG)) Then
            samePath = False
            Exit Function
        ElseIf Not (eq(P1.Elements(i).EndYG, P2.Elements(i).EndYG) Or eq(P1.Elements(i).EndYG, P2.Elements(i).StartYG)) Then
            samePath = False
            Exit Function
        'per ora non serve controllo in Z (scommento se serve)
        'ElseIf Not (eq(P1.Elements(i).StartZG, P2.Elements(i).StartZG) Or eq(P1.Elements(i).StartZG, P2.Elements(i).EndZG)) Then
            'samePath = False
            'Exit Function
        'ElseIf Not (eq(P1.Elements(i).EndZG, P2.Elements(i).EndZG) Or eq(P1.Elements(i).EndZG, P2.Elements(i).StartZG)) Then
            'samePath = False
            'Exit Function
        End If
    Next
End Function
'------ leggo profondità nel dizionario dato un path ----------------------------'
Public Function pathPRF(pat As path, dict As Object, ByRef SOLID As SolidPart) As Variant
    Dim i As Integer
    Dim key As String
    'se non trovo niente ritorno 0 per sicurezza (non sfonda)
    pathPRF = 0
    For i = 1 To pat.Elements.Count
        'gli esterni costruiti a mano non li considero
        If pat.Elements(i).Attribute("pos") = "i" Then
            key = Low(pat.Elements(i).StartXG, pat.Elements(i).EndXG) & "_" & Low(pat.Elements(i).StartYG, pat.Elements(i).EndYG) _
                    & "_" & Up(pat.Elements(i).StartXG, pat.Elements(i).EndXG) & "_" & Up(pat.Elements(i).StartYG, pat.Elements(i).EndYG)
            'cerco PRF max filtro smerdature facets (triangolo rettangolo garantisce sicurezza) + no bottom
            If dict.exists(key) And Not eq(dict(key), SOLID.minZ) Then
                    pathPRF = dict(key)
                    Exit Function
            End If
        End If
    Next i
End Function
'----- controllo se la il triangolo della facet è rettangolo (per salvare PRF) -----'
Public Function checkPRF(X1, X2, y1, y2, x3, y3 As Variant) As Boolean
    checkPRF = False
    'P1 e P3 allineati
    If (eq(X1, x3) And eq(y1, y3)) Then
        checkPRF = True
        Exit Function
    End If
    'P2 e P3 allineati
    If (eq(X2, x3) And eq(y2, y3)) Then
        checkPRF = True
        Exit Function
    End If
End Function
'------- stampo la geometria (svuotamento EXT) ---------------------------------'
Public Function stampGeo(ByRef geo As GeoCad, p As path, tipo As String) As Variant
    Dim E As Element
    For Each E In p.Elements
        'linea
        If E.IsLine Then
            geo.AddLineWithAttribute E.StartXG, E.StartYG, E.StartZG, E.EndXG, E.EndYG, E.EndZG, "pos", tipo
        'arco
        ElseIf E.IsArc Then
            'arco orario (inverto assi)
            If E.CW Then
                geo.AddArcWithAttribute E.CenterXG, E.CenterYG, E.CenterZG, 0, 0, -1, E.StartXG, E.StartYG, E.StartZG, E.EndXG, E.EndYG, E.EndZG, "pos", tipo
                
            'arco antiorario (standard)
            Else
                geo.AddArcWithAttribute E.CenterXG, E.CenterYG, E.CenterZG, 0, 0, 1, E.StartXG, E.StartYG, E.StartZG, E.EndXG, E.EndYG, E.EndZG, "pos", tipo
            End If
        Else
            MsgBox ("problrma rilevamento line / archi")
        End If
    Next
End Function
'------- setto profondità a livello piu vicino (Z_levdeve essere ordinato) ----------'
Public Function correggiPRF(ByRef PRF As Variant, Z_lev As Variant)
    Dim tmp As Double: tmp = 0
    Dim i As Integer
    For i = LBound(Z_lev) To UBound(Z_lev)
        'mi fermo al livello inferiore piu vicino
        If -Z_lev(i) <= PRF Then
            'cerco ve piu vicino livello sopra o sotto e assegno a PRF
            If i <> LBound(Z_lev) Then
                If Abs(PRF + Z_lev(i - 1)) < Abs(PRF + Z_lev(i)) Then
                    tmp = -Z_lev(i - 1)
                Else
                    tmp = -Z_lev(i)
                End If
            End If
            PRF = tmp
            Exit Function
        End If
    Next i
End Function
'------------- controlla se cè punta per quel foro ----------'
Public Function isForo(D As Double) As Boolean
    isForo = False
    If eq(D, 4) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 5) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 7) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 8) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 10) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 14) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 15) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 20) Then
        isForo = True
        Exit Function
    End If
    If eq(D, 35) Then
        isForo = True
        Exit Function
    End If
End Function
'--------- stampo lato con ricerca in grafo (opt) ---------------------------------'
'buono con pochi nodi dopo esplode ma è figo
Private Function trovato(p As Variant, S As Variant, g As Variant, X As Variant, ByRef used As Variant, ByRef k As Long, ByRef coda As Variant, newCoda As Variant) As Integer
    Dim i, j As Long: j = 0
    Dim daG As Boolean: daG = False
    Dim toX As Boolean: toX = False
    Dim toS As Boolean: toS = False
    ReDim tmp(6, 0) As Variant
    For i = 0 To UBound(p, 2)
    If Not IsInArray(used, i) Then
        daG = (eq(p(0, i), g(0)) And eq(p(1, i), g(1)) And eq(p(2, i), g(2))) Or _
                (eq(p(3, i), g(0)) And eq(p(4, i), g(1)) And eq(p(5, i), g(2)))
        toS = (eq(p(0, i), S(0)) And eq(p(1, i), S(1)) And eq(p(2, i), S(2))) Or _
                (eq(p(3, i), S(0)) And eq(p(4, i), S(1)) And eq(p(5, i), S(2)))
        'trovo edges che non tornano a start
        If daG And Not toS Then
            ReDim Preserve tmp(6, j)
            ReDim Preserve used(k)
            used(k) = i
            tmp(0, j) = p(0, i)
            tmp(1, j) = p(1, i)
            tmp(2, j) = p(2, i)
            tmp(3, j) = p(3, i)
            tmp(4, j) = p(4, i)
            tmp(5, j) = p(5, i)
            tmp(6, j) = i
            j = j + 1
            'k incrementale per salvare tutti gli edge
            k = k + 1
        End If
    End If
    Next
    'se tmp è vuoto ritorno 0
    If j = 0 Then
        trovato = 0
        Exit Function
    End If
    'se tmp non è vuoto cergo X e ritorno 1 se trovo
    For i = 0 To UBound(tmp, 2)
        toX = (eq(tmp(0, i), X(0)) And eq(tmp(1, i), X(1)) And eq(tmp(2, i), X(2))) Or _
                (eq(tmp(3, i), X(0)) And eq(tmp(4, i), X(1)) And eq(tmp(5, i), X(2)))
        If toX Then
            trovato = 1
            ReDim coda(UBound(newCoda))
            For j = 0 To UBound(newCoda)
                coda(j) = newCoda(j)
            Next
            Exit Function
        End If
    Next
    'continuo a cercare ricorsivo
    For i = 0 To UBound(tmp, 2)
        ReDim newS(2) As Variant
        ReDim newG(2) As Variant
        If Not (IsInArray(newCoda, tmp(6, i)) Or IsInArray(coda, tmp(6, i))) Then
            Dim index As Long: index = UBound(newCoda) + 1
            ReDim Preserve newCoda(index) As Variant
            newCoda(index) = tmp(6, i)
        End If
        newS(0) = tmp(0, i)
        newS(1) = tmp(1, i)
        newS(2) = tmp(2, i)
        newG(0) = tmp(3, i)
        newG(1) = tmp(4, i)
        newG(2) = tmp(5, i)
        trovato = trovato + trovato(p, newS, newG, X, used, k, coda, newCoda)
    Next
End Function

'----- triangolo con lo spigolo orizzontale A-B in alto e il terzo vertice C sotto: la parete sotto lo spigolo -----'
' parete verticale: C sta sulla retta A-B vista dall'alto, la profondita' e' l'altezza della parete (come sempre);
' parete inclinata (svasatura, smusso): la profondita' e' quanto scende il triangolo, e la quota di C diventa una
' giunzione, perche' il fusto sotto un cono non ha una faccia orizzontale da cui prendere il livello
Private Sub spigolo(ByRef PRPint As Variant, ByRef k As Long, ByRef Z_giunti As Variant, xa, ya, za, xb, yb, zb, xc, yc, zc, i As Long, SOLID As SolidPart, tollObl As Double)
    Dim PRF As Double
    Dim corsa As Double: corsa = fuoriRetta(xa, ya, xb, yb, xc, yc)
    Dim obl As Boolean: obl = corsa > tollObl
    If obl Then
        PRF = za - zc
        newItem Z_giunti, zc
    ElseIf checkPRF(xa, xb, ya, yb, xc, yc) Then
        PRF = za - zc
    Else
        PRF = SOLID.maxZ - SOLID.minZ 'segnale di profondita ininfluente mesh rotta
    End If
    connections PRPint, xa, ya, za, xb, yb, zb, PRF, k, i, obl, IIf(obl, corsa, 0)
End Sub
'----- profilo chiuso che e' un cerchio fatto a pezzi: archi con lo stesso centro e raggio, o poligono di faccette ---'
'      (almeno 6 lati) con i vertici sul cerchio e i lati che se ne staccano meno di toll. Lo sostituisco col cerchio
'      vero, alla stessa quota. Un poligono vero (esagono, ottagono) si stacca molto di piu' e resta com'e'
Private Function cerchioDaFaccette(ByRef pat As path, ByRef drw As Drawing, toll As Double) As Boolean
    Dim e As Element, n As Long, nArc As Long
    Dim cx As Double, cy As Double, r As Double
    n = pat.Elements.Count
    If n < 2 Then Exit Function
    For Each e In pat.Elements
        If e.IsArc Then
            If nArc = 0 Then
                cx = e.CenterXG: cy = e.CenterYG: r = e.Radius
            End If
            nArc = nArc + 1
        End If
    Next e
    If nArc = 0 Then
        If n < 6 Then Exit Function
        For Each e In pat.Elements
            cx = cx + e.StartXG: cy = cy + e.StartYG
        Next e
        cx = cx / n: cy = cy / n
        For Each e In pat.Elements
            r = r + Sqr((e.StartXG - cx) ^ 2 + (e.StartYG - cy) ^ 2)
        Next e
        r = r / n
    End If
    If r <= toll Then Exit Function
    Dim giro As Double, s As Double
    For Each e In pat.Elements
        If Abs(Sqr((e.StartXG - cx) ^ 2 + (e.StartYG - cy) ^ 2) - r) > toll Then Exit Function
        If e.IsArc Then
            If Sqr((e.CenterXG - cx) ^ 2 + (e.CenterYG - cy) ^ 2) > toll Or Abs(e.Radius - r) > toll Then Exit Function
            giro = giro + Abs(e.IncludedAngle)
        Else
            'freccia: quanto il lato si stacca dal cerchio a meta'
            If r - Sqr(((e.StartXG + e.EndXG) / 2 - cx) ^ 2 + ((e.StartYG + e.EndYG) / 2 - cy) ^ 2) > toll Then Exit Function
            s = Sqr((e.EndXG - e.StartXG) ^ 2 + (e.EndYG - e.StartYG) ^ 2) / (2 * r)
            If s >= 1 Then Exit Function
            giro = giro + 2 * Atn(s / Sqr(1 - s * s)) * 180 / pi
        End If
    Next e
    'un giro solo, tutto intorno al centro
    If Abs(giro - 360) > 1 Then Exit Function
    pat.ReplaceElements drw.CreateCircle(2 * r, cx, cy)
    cerchioDaFaccette = True
End Function
'----- attributo PRF di un segmento in cima a una parete inclinata: PRF_OBL + corsa (al centesimo) * 1000 + PRF -----'
'      (PRF sotto 1000 mm, corsa sotto 1000 mm: i tre pezzi non si toccano)
Private Function codificaObl(PRF As Variant, corsa As Variant) As Double
    codificaObl = PRF_OBL + Round(corsa * 100, 0) * 1000 + PRF
End Function
Private Sub decodificaObl(ByVal valore As Double, ByRef PRF As Double, ByRef corsa As Double)
    Dim v As Double: v = valore - PRF_OBL
    Dim k As Double: k = Int(v / 1000 + 0.0000001)
    corsa = k / 100
    PRF = v - k * 1000
End Sub
'----- distanza del punto C dalla retta A-B, vista dall'alto ------------------------------------------------------'
Private Function fuoriRetta(xa, ya, xb, yb, xc, yc) As Double
    Dim L As Double: L = Sqr((xb - xa) ^ 2 + (yb - ya) ^ 2)
    If L < 0.000001 Then Exit Function
    fuoriRetta = Abs((xb - xa) * (yc - ya) - (yb - ya) * (xc - xa)) / L
End Function
'----- un profilo si lavora dall'alto se sta sulla faccia superiore, o sul fondo di un profilo che lo contiene ------'
'      e che a sua volta si lavora dall'alto (lamatura, fusto sotto una svasatura, tasca dentro una tasca)
'      zInizio: da dove si deve cominciare a togliere materiale. Sotto una parete inclinata che non si lavora
'      (svasatura, smusso: solo avviso) e' la cima della catena, perche' sopra il profilo il materiale c'e' ancora
Private Function raggiungibile(ByRef p As path, ByRef pats As Paths, maxZ As Double, livello As Integer, ByRef zInizio As Double) As Boolean
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    If eq(p.Attribute(Z_TOP), maxZ, 0.01) Then
        zInizio = p.Attribute(Z_TOP)
        raggiungibile = True
        Exit Function
    End If
    If livello > 10 Then Exit Function
    Dim q As path, zq As Double
    For Each q In pats
        If q.length > 0 Then
            If Not q.IsSame(p) Then
                If eq(q.Attribute(Z_BOTTOM), p.Attribute(Z_TOP), 0.01) Then
                    If p.TestInsidePath(q) = acamResultTRUE Then
                        If raggiungibile(q, pats, maxZ, livello + 1, zq) Then
                            If q.Attribute("obliquo") = 1 Then zInizio = zq Else zInizio = p.Attribute(Z_TOP)
                            raggiungibile = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next q
End Function
