'------------------- LAUNCHER DI OPERAZIONI ------------------------------'
Public Function assegna(ByRef drw As Drawing, ByRef SOLID As SolidPart, ByRef MyDir As String, ByRef INFO As INFORMAZIONI)
    '---------- dichiaro variabili --------------------------'
    Dim p As path
    Dim lyr As Layer
    Dim NOMUT As String
    Dim Pin As Integer: Pin = FreeFile()
    Dim utensili() As String
    Dim lancia As Boolean
    Dim MD As MillData
    Set MD = App.CreateMillData
    '------------- BAG --------------------------------------'
    Dim bag As Object: Set bag = CreateObject("Scripting.Dictionary")
    '------ leggo info su frese -----------------------------'
    Dim UTsource As String: UTsource = MyDir + "\utensili\UTENSILI.DAT"
    On Error Resume Next
    Open UTsource For Input As #Pin
    If err.Number <> 0 Then
        MsgBox "UTENSILI.DAT non leggibile: " & err.Description
        err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

        utensili = Split(Input$(LOF(Pin), #Pin), vbNewLine)
    Close #Pin
    '----------- divido in layer ------------------------'
    For Each lyr In drw.Layers
        '------ ESTERNO -----------------------------'
        If lyr.Name = "EST" Then
            For Each p In lyr.Geometries
                esterno drw, p, INFO.EST_info, bag
            Next p
        '------ INTERNO -----------------------------'
        ElseIf lyr.Name = "INT" Then
            For Each p In lyr.Geometries
                interno drw, p, INFO.INT_info, bag
            Next p
        '------ INCASTRO -----------------------------'
        ElseIf lyr.Name = "INCASTRO" Then
            
        '------ SVUOTA ------------------------------'
        ElseIf lyr.Name = "SVUOTA" Then
            'profili uno dentro l'altro: il genitore di un profilo e' il piu' piccolo che lo contiene.
            'I figli con lo stesso fondo del genitore sono isole (restano in piedi, tutte insieme);
            'i figli piu' profondi sono tasche a parte, svuotate nel loro giro (il genitore si svuota intero).
            'Prima elenco i profili: svuotare aggiunge geometrie al layer mentre lo scorro
            'in ordine dall'alto in basso: dentro un'operazione i percorsi vanno nell'ordine in cui li creo, e una tasca
            'sul fondo di un'altra deve venire dopo (le sue passate partono da quel fondo)
            Dim tasche As Paths: Set tasche = drw.CreatePathCollection
            Dim inOrdine() As path, nT As Long, jT As Long
            nT = 0
            For Each p In lyr.Geometries
                ReDim Preserve inOrdine(nT)
                jT = nT
                Do While jT > 0
                    If inOrdine(jT - 1).Attribute("LicomUKDMBGeoZLevelTop") >= p.Attribute("LicomUKDMBGeoZLevelTop") Then Exit Do
                    Set inOrdine(jT) = inOrdine(jT - 1)
                    jT = jT - 1
                Loop
                Set inOrdine(jT) = p
                nT = nT + 1
            Next p
            For jT = 0 To nT - 1
                tasche.Add inOrdine(jT)
            Next jT
            Dim padri As Object: Set padri = CreateObject("Scripting.Dictionary")
            For Each p In tasche
                setParent p, tasche, padri
            Next p
            Dim isole As Paths, q As path
            For Each p In tasche
                If Not isola(p, padri) Then
                    Set isole = drw.CreatePathCollection
                    For Each q In tasche
                        If padri.Exists(q.Name) Then
                            If padri(q.Name).IsSame(p) And isola(q, padri) Then isole.Add q
                        End If
                    Next q
                    svuotaConIsole drw, p, isole, INFO.SVUOTA_info, bag
                End If
            Next p
        '-------- SVASA: affondo al centro con la fresa a V, se l'angolo e' quello giusto e sotto c'e' il foro ------'
        ElseIf lyr.Name = "SVASA" Then
            Dim motivo As String
            For Each p In lyr.Geometries
                motivo = svasa(drw, p, INFO.SVASA_info, bag)
                If motivo <> "" Then
                    AVVISI = AVVISI & "SVASA D" & num(2 * p.Elements(1).Radius) & " in X" & num(p.Elements(1).CenterXG) & " Y" & num(p.Elements(1).CenterYG) & _
                             " profonda " & num(p.Attribute("LicomUKDMBGeoZLevelTop") - p.Attribute("LicomUKDMBGeoZLevelBottom")) & ": non lavorata (" & motivo & ")" & vbNewLine
                End If
            Next p
        '-------- SMUSSO: parete inclinata lungo un profilo qualunque, non la lavoro, lo dico ------'
        ElseIf lyr.Name = "SMUSSO" Then
            For Each p In lyr.Geometries
                AVVISI = AVVISI & "SMUSSO su un profilo di " & p.Elements.Count & " elementi che passa per X" & num(p.Elements(1).StartXG) & " Y" & num(p.Elements(1).StartYG) & _
                         ", profondo " & num(p.Attribute("LicomUKDMBGeoZLevelTop") - p.Attribute("LicomUKDMBGeoZLevelBottom")) & ": non lavorato (gli smussi lungo un profilo non si fanno da qui)" & vbNewLine
            Next p
        '-------- FORI ------------------------------'
        ElseIf InStr(lyr.Name, "FORID") Then
            Dim pts As Paths
            Dim ind, i As Integer
            Dim Gind, PRFind, Gi, PRFi As Double
            'divido in paths su base PRF e faccie
            For ind = 1 To lyr.Geometries.Count
                If lyr.Geometries(ind).Attribute("used") = 0 Then
                    Set pts = drw.CreatePathCollection
                    Gind = lyr.Geometries(ind).Group
                    PRFind = lyr.Geometries(ind).Attribute("LicomUKDMBGeoZLevelTop") - lyr.Geometries(ind).Attribute("LicomUKDMBGeoZLevelBottom")
                    For i = ind To lyr.Geometries.Count
                        Gi = lyr.Geometries(i).Group
                        PRFi = lyr.Geometries(i).Attribute("LicomUKDMBGeoZLevelTop") - lyr.Geometries(i).Attribute("LicomUKDMBGeoZLevelBottom")
                        If Gind = Gi And eq(PRFind, PRFi) Then
                            pts.Add lyr.Geometries(i)
                            lyr.Geometries(i).Attribute("used") = 1
                        End If
                    Next i
                    '--- ordino i fori (per gruppo) -------------'
                    OrderToNearest pts
                    '--------------------------------------------'
                    If Gind = 1 Then
                        If eq(pts(1).Attribute("LicomUKDMBGeoZLevelBottom"), SOLID.minZ) Then
                            lancia = True
                        Else
                            lancia = False
                        End If
                        FV drw, pts, lancia, utensili(), INFO.FORO_info, bag
                    Else
                        FO drw, pts, utensili(), INFO.FORO_info, bag
                    End If
                End If
            Next ind
         '-----------------------------------------'
        End If
    Next lyr

    'riordino operazioni per priorità
    If LSS.Riordina Then
        riordinaTutto drw
    End If
    
    'scelgo se fare squadratura
    If INFO.LAMA_info.OnOff Then
        Lama drw, SOLID, INFO.LAMA_info
    End If
    
End Function
'----------- profilo esterno ---------------------------------------------'
Public Function esterno(ByRef drw As Drawing, ByRef p As path, ByRef INFO As infoESTERNO, ByRef bag As Object)
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim ops As Operations
    Dim TPS As Paths
    '------------- seleziono il tool che voglio ---------------------------------'
    If Not INFO.Fprofilo_1 = "" Then
        Dim MD1 As MillData
        Set MD1 = App.CreateMillData
        MD1.Attribute("tipo") = "EST1"
        '---------- PRIMA PASSATA -------------------------------------------'
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo_1 + ".art"
        p.SetStartPoint p.MinXL, p.MaxYL
        p.CW = INFO.CW_profilo_1
        p.ToolInOut = acamOUTSIDE
        p.Selected = True
        '------------ setto parametri path selezionati ------------------------------'
        MD1.XYCorners = acamCornersSTRAIGHT
        MD1.SafeRapidLevel = 20
        MD1.RapidDownTo = 3
        MD1.Stock = INFO.offset_profilo_1
        MD1.FinalDepth = p.Attribute(Z_BOTTOM) - p.Attribute(Z_TOP) - INFO.sotto1
        If INFO.NP1 > 0 Then
            MD1.NumberOfCuts = INFO.NP1
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T11 = 0 Or INFO.T21 = 0 Or MD1.NumberOfCuts < 2) Then
            MD1.DepthsOfCutSpecified = True
            If MD1.NumberOfCuts = 2 Then
                MD1.ThicknessFirstCut = Abs(MD1.FinalDepth) - INFO.T21
                MD1.ThicknessLastCut = INFO.T21
            Else
                MD1.ThicknessFirstCut = INFO.T11
                MD1.ThicknessLastCut = INFO.T21
            End If
        End If
        '------------- salvo tutto in collezione path -------------------------------'
        MD1.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
        Set TPS = MD1.RoughFinish
        '------------- lead-in-out --------------------------------------------------'
        If Not TPS Is Nothing Then
            TPS(1).SetLeadInOutAuto acamLeadLINE, acamLeadLINE, 1.5, 1.5, 30, False, False, 0
        End If
        
        '---------------- SECONDA PASSATA -------------------------------------------'
        If Not INFO.Fprofilo_2 = "" And INFO.doppia Then
            Dim MD2 As MillData
            Set MD2 = App.CreateMillData
            MD2.Attribute("tipo") = "EST2"
            App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo_2 + ".art"
            p.CW = INFO.CW_profilo_2
            p.ToolInOut = acamOUTSIDE
            p.Selected = True
            '------------ setto parametri path selezionati ------------------------------'
            MD2.PocketUsePreviousMachining = True
            MD2.Stock = INFO.offset_profilo_2
            MD2.FinalDepth = p.Attribute(Z_BOTTOM) - p.Attribute(Z_TOP) - INFO.sotto2
            If INFO.NP2 > 0 Then
                MD2.NumberOfCuts = INFO.NP2
            End If
            '------- scelgo profondità prima e ultim passata ------------------------'
            If Not (INFO.T12 = 0 Or INFO.T22 = 0 Or MD2.NumberOfCuts < 2) Then
                MD2.DepthsOfCutSpecified = True
                If MD2.NumberOfCuts = 2 Then
                    MD2.ThicknessFirstCut = Abs(MD2.FinalDepth) - INFO.T22
                    MD2.ThicknessLastCut = INFO.T22
                Else
                    MD2.ThicknessFirstCut = INFO.T12
                    MD2.ThicknessLastCut = INFO.T22
                End If
            End If
            '------------- salvo tutto in collezione path -------------------------------'
            MD2.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            Set TPS = MD2.RoughFinish
            If Not TPS Is Nothing Then
                TPS(1).SetLeadInOutAuto acamLeadLINE, acamLeadLINE, 1.5, 1.5, 30, False, False, 0
            End If
        
            '---------------- TRIPLA PASSATA -------------------------------------------'
            If Not INFO.Fprofilo_3 = "" And INFO.tripla Then
                Dim MD3 As MillData
                Set MD3 = App.CreateMillData
                MD3.Attribute("tipo") = "EST3"
                App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo_3 + ".art"
                p.CW = INFO.CW_profilo_3
                p.ToolInOut = acamOUTSIDE
                p.Selected = True
                '------------ setto parametri path selezionati ------------------------------'
                MD3.PocketUsePreviousMachining = True
                MD3.Stock = INFO.offset_profilo_3
                MD3.FinalDepth = p.Attribute(Z_BOTTOM) - p.Attribute(Z_TOP) - INFO.sotto3
                If INFO.NP3 > 0 Then
                    MD3.NumberOfCuts = INFO.NP3
                End If
                '------- scelgo profondità prima e ultim passata ------------------------'
                If Not (INFO.T13 = 0 Or INFO.T23 = 0 Or MD3.NumberOfCuts < 2) Then
                    MD3.DepthsOfCutSpecified = True
                    If MD3.NumberOfCuts = 2 Then
                        MD3.ThicknessFirstCut = Abs(MD3.FinalDepth) - INFO.T23
                        MD3.ThicknessLastCut = INFO.T23
                    Else
                        MD3.ThicknessFirstCut = INFO.T13
                        MD3.ThicknessLastCut = INFO.T23
                    End If
                End If
                '------------- salvo tutto in collezione path -------------------------------'
                MD3.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
                Set TPS = MD3.RoughFinish
                If Not TPS Is Nothing Then
                    TPS(1).SetLeadInOutAuto acamLeadLINE, acamLeadLINE, 1.5, 1.5, 30, False, False, 0
                End If
            End If
        End If
    End If
End Function
'----------- profilo interno ---------------------------------------------'
Public Function interno(ByRef drw As Drawing, ByRef p As path, ByRef INFO As infoINTERNO, ByRef bag As Object)
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim TPS As Paths
    '------------- seleziono il tool che voglio ---------------------------------'
    If Not INFO.Fprofilo_1 = "" Then
        Dim MD1 As MillData
        Set MD1 = App.CreateMillData
        MD1.Attribute("tipo") = "INT1"
        '---------- PRIMA PASSATA -------------------------------------------'
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo_1 + ".art"
        p.CW = INFO.CW_profilo_1
        p.ToolInOut = acamINSIDE
        p.Selected = True
        '------------ setto parametri path selezionati ------------------------------'
        'MD1.XYCorners = acamCornersSTRAIGHT
        MD1.SafeRapidLevel = 20
        MD1.RapidDownTo = 3
        MD1.Stock = INFO.offset_profilo_1
        MD1.FinalDepth = p.Attribute(Z_BOTTOM) - INFO.sotto1
        If INFO.NP1 > 0 Then
            MD1.NumberOfCuts = INFO.NP1
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T11 = 0 Or INFO.T21 = 0 Or MD1.NumberOfCuts < 2) Then
            MD1.DepthsOfCutSpecified = True
            If MD1.NumberOfCuts = 2 Then
                MD1.ThicknessFirstCut = Abs(MD1.FinalDepth) - INFO.T21
                MD1.ThicknessLastCut = INFO.T21
            Else
                MD1.ThicknessFirstCut = INFO.T11
                MD1.ThicknessLastCut = INFO.T21
            End If
        End If
        '------------- salvo tutto in collezione path -------------------------------'
        MD1.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
        Set TPS = MD1.RoughFinish
        '------------- lead-in-out --------------------------------------------------'
        If Not TPS Is Nothing Then
            'TPS(1).SetLeadInOutAuto acamLeadLINE, acamLeadLINE, -1.5, -1.5, 30, False, False, 0
        End If
        '---------------- SECONDA PASSATA -------------------------------------------'
        If INFO.doppia Then
            Dim MD2 As MillData
            Set MD2 = App.CreateMillData
            MD2.Attribute("tipo") = "INT2"
            App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo_2 + ".art"
            p.CW = INFO.CW_profilo_2
            p.ToolInOut = acamINSIDE
            p.Selected = True
            '------------ setto parametri path selezionati ------------------------------'
            MD2.XYCorners = acamCornersSTRAIGHT
            MD2.SafeRapidLevel = 20
            MD2.RapidDownTo = 3
            MD2.Stock = INFO.offset_profilo_2
            MD2.FinalDepth = p.Attribute(Z_BOTTOM) - INFO.sotto2
            If INFO.NP2 > 0 Then
                MD2.NumberOfCuts = INFO.NP2
            End If
            '------- scelgo profondità prima e ultim passata ------------------------'
            If Not (INFO.T12 = 0 Or INFO.T22 = 0 Or MD2.NumberOfCuts < 2) Then
                MD2.DepthsOfCutSpecified = True
                If MD2.NumberOfCuts = 2 Then
                    MD2.ThicknessFirstCut = Abs(MD2.FinalDepth) - INFO.T22
                    MD2.ThicknessLastCut = INFO.T22
                Else
                    MD2.ThicknessFirstCut = INFO.T12
                    MD2.ThicknessLastCut = INFO.T22
                End If
            End If
            '------------- salvo tutto in collezione path -------------------------------'
            MD2.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            Set TPS = MD2.RoughFinish
        End If
    End If
End Function
'--------------------- svuotamento -----------------------------'
Public Function svuota(ByRef drw As Drawing, ByRef p As path, ByRef INFO As infoSVUOTA, ByRef bag As Object, Optional ByRef isole As Paths = Nothing)
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim BOTTOM As Variant: BOTTOM = p.Attribute(Z_BOTTOM) ' - p.Attribute(Z_TOP)
    'le passate di svuotamento partono dalla cima della tasca (sotto un'altra tasca e' il suo fondo, gia' vuoto):
    'stesso numero di passate, nessuna in aria. Profilo ed entrata partono da 0, perche' si fanno prima delle
    'svuotature e sopra la tasca il materiale c'e' ancora
    Dim CIMA As Double: CIMA = p.Attribute(Z_TOP)
    Dim svuotata As Boolean
    Dim ops As Operations
    Dim lyr As Layer
    Dim TPS As Paths
    Dim D As Variant
    '---------------- PROFILO INTERNO -------------------------------------------'
    If Not INFO.Fprofilo = "" Then
        Dim MDp As MillData
        Set MDp = App.CreateMillData
        MDp.Attribute("tipo") = "SVp"
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fprofilo + ".art"
        p.CW = INFO.CW_profilo
        p.ToolInOut = acamINSIDE
        p.Selected = True
        
        selezionaIsole isole, INFO.CW_profilo
        
        MDp.XYCorners = acamCornersSTRAIGHT
        MDp.SafeRapidLevel = 20
        MDp.RapidDownTo = 3
        MDp.FinalDepth = BOTTOM
        MDp.Stock = INFO.OFFP
        If INFO.NP_Profilo > 0 Then
            MDp.NumberOfCuts = INFO.NP_Profilo
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T1P = 0 Or INFO.T2P = 0 Or MDp.NumberOfCuts < 2) Then
            MDp.DepthsOfCutSpecified = True
            If MDp.NumberOfCuts = 2 Then
                MDp.ThicknessFirstCut = Abs(MDp.FinalDepth) - INFO.T2P
                MDp.ThicknessLastCut = INFO.T2P
            Else
                MDp.ThicknessFirstCut = INFO.T1P
                MDp.ThicknessLastCut = INFO.T2P
            End If
        End If
        MDp.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
        Set TPS = MDp.RoughFinish
    End If
    '------------- SVUOTAMENTO GROSSO -------------------------------------------'
    If Not INFO.Fsvuota_1 = "" Then
        Dim MD1 As MillData
        Set MD1 = App.CreateMillData
        MD1.Attribute("tipo") = "SV1"
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fsvuota_1 + ".art"
        p.CW = INFO.CW_svuota_1
        p.ToolInOut = acamINSIDE
        p.Selected = True
        
        selezionaIsole isole, INFO.CW_profilo
        
        MD1.MaterialTop = CIMA
        MD1.FinalDepth = BOTTOM
        MD1.PocketType = acamPocketCONTOUR
        MD1.Stock = INFO.OFF1
        If INFO.NP_svuota_1 > 0 Then
            MD1.NumberOfCuts = INFO.NP_svuota_1
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T1F1 = 0 Or INFO.T2F1 = 0 Or MD1.NumberOfCuts < 2) Then
            MD1.DepthsOfCutSpecified = True
            If MD1.NumberOfCuts = 2 Then
                MD1.ThicknessFirstCut = CIMA - BOTTOM - INFO.T2F1
                MD1.ThicknessLastCut = INFO.T2F1
            Else
                MD1.ThicknessFirstCut = INFO.T1F1
                MD1.ThicknessLastCut = INFO.T2F1
            End If
        End If
        'diametro che devo scavare da prima
        D = App.GetCurrentTool.Diameter
        'passo = D / 2 fresa
        MD1.WidthOfCut = D / 2
        MD1.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
        Set TPS = MD1.Pocket
        If haPercorsi(TPS) Then svuotata = True
    End If
    '------------- eventuale SVUOTAMENTO 2 ------------------------------------------'
    If Not INFO.Fsvuota_2 = "" Then
        Dim MD2 As MillData
        Set MD2 = App.CreateMillData
        MD2.Attribute("tipo") = "SV2"
        MD2.PocketUsePreviousMachining = True
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fsvuota_2 + ".art"
        p.CW = INFO.CW_svuota_2
        p.ToolInOut = acamINSIDE
        p.Selected = True
        
        selezionaIsole isole, INFO.CW_profilo
        
        MD2.MaterialTop = CIMA
        MD2.FinalDepth = BOTTOM
        MD2.Stock = INFO.OFF2
        If INFO.NP_svuota_2 > 0 Then
            MD2.NumberOfCuts = INFO.NP_svuota_2
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T1F2 = 0 Or INFO.T2F2 = 0 Or MD2.NumberOfCuts < 2) Then
            MD2.DepthsOfCutSpecified = True
            If MD2.NumberOfCuts = 2 Then
                MD2.ThicknessFirstCut = CIMA - BOTTOM - INFO.T2F2
                MD2.ThicknessLastCut = INFO.T2F2
            Else
                MD2.ThicknessFirstCut = INFO.T1F2
                MD2.ThicknessLastCut = INFO.T2F2
            End If
        End If
        
        If INFO.Fsvuota_1 = "" Then
            D = App.GetCurrentTool.Diameter
            MD2.WidthOfCut = D / 2
            MD2.Stock = 1
            MD2.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            Set TPS = MD2.Pocket
            If haPercorsi(TPS) Then svuotata = True
        Else
            MD2.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            If haPercorsi(MD2.Pocket) Then svuotata = True
        End If
        
    End If
    '------------- eventuale SVUOTAMENTO 3 ------------------------------------------'
    If Not INFO.Fsvuota_3 = "" Then
        Dim MD3 As MillData
        Set MD3 = App.CreateMillData
        MD3.Attribute("tipo") = "SV3"
        MD3.PocketUsePreviousMachining = True
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fsvuota_3 + ".art"
        p.CW = INFO.CW_svuota_3
        p.ToolInOut = acamINSIDE
        p.Selected = True
        
        selezionaIsole isole, INFO.CW_profilo
        
        MD3.MaterialTop = CIMA
        MD3.FinalDepth = BOTTOM
        MD3.Stock = INFO.OFF3
        If INFO.NP_svuota_3 > 0 Then
            MD3.NumberOfCuts = INFO.NP_svuota_3
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T1F3 = 0 Or INFO.T2F3 = 0 Or MD3.NumberOfCuts < 2) Then
            MD3.DepthsOfCutSpecified = True
            If MD3.NumberOfCuts = 2 Then
                MD3.ThicknessFirstCut = CIMA - BOTTOM - INFO.T2F3
                MD3.ThicknessLastCut = INFO.T2F3
            Else
                MD3.ThicknessFirstCut = INFO.T1F3
                MD3.ThicknessLastCut = INFO.T2F3
            End If
        End If
        If INFO.Fsvuota_1 = "" And INFO.Fsvuota_2 = "" Then
            O1 = MD3.OpNo
            D = App.GetCurrentTool.Diameter
            MD3.WidthOfCut = D / 2
            MD3.Stock = 1
            MD3.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            Set TPS = MD3.Pocket
            If haPercorsi(TPS) Then svuotata = True
        Else
            MD3.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
            If haPercorsi(MD3.Pocket) Then svuotata = True
        End If
    End If
    'nessuna svuotatura ha fatto percorsi: di solito le frese sono piu' grandi della tasca. Senza avviso la tasca
    'resterebbe da fare in silenzio (se la prima fresa non entra e la seconda si', va bene)
    If Not svuotata Then
        AVVISI = AVVISI & "SVUOTA " & IIf(p.Elements.Count = 1 And p.Elements(1).IsArc, "D" & num(2 * p.Elements(1).Radius) & " in X" & num(p.Elements(1).CenterXG) & " Y" & num(p.Elements(1).CenterYG), _
                 "che passa per X" & num(p.Elements(1).StartXG) & " Y" & num(p.Elements(1).StartYG)) & " profonda " & num(p.Attribute(Z_TOP) - p.Attribute(Z_BOTTOM)) & _
                 IIf(INFO.Fsvuota_1 = "" And INFO.Fsvuota_2 = "" And INFO.Fsvuota_3 = "", ": non svuotata (nessuna fresa di svuotatura nella tecnologia)", _
                 ": nessun percorso (frese troppo grandi?)") & vbNewLine
    End If
    '-------------- PREPARO ENTRATA FRESA ---------------------------------------'
    If Not INFO.Fentrata = "" Then
        Dim MDe As MillData
        Set MDe = App.CreateMillData
        MDe.Attribute("tipo") = "SVe"
        Dim entrata As path
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + INFO.Fentrata + ".art"
        MDe.WidthOfCut = App.GetCurrentTool.Diameter / 2
        MDe.FinalDepth = BOTTOM
        MDe.Stock = INFO.OFFE
        If INFO.NP_Entrata > 0 Then
            MDe.NumberOfCuts = INFO.NP_Entrata
        End If
        '------- scelgo profondità prima e ultim passata ------------------------'
        If Not (INFO.T1E = 0 Or INFO.T2E = 0 Or MDe.NumberOfCuts < 2) Then
            MDe.DepthsOfCutSpecified = True
            If MDe.NumberOfCuts = 2 Then
                MDe.ThicknessFirstCut = Abs(MDe.FinalDepth) - INFO.T2E
                MDe.ThicknessLastCut = INFO.T2E
            Else
                MDe.ThicknessFirstCut = INFO.T1E
                MDe.ThicknessLastCut = INFO.T2E
            End If
        End If
        'se può svuotare salvo i percorsi
        If Not TPS Is Nothing Then
            Set lyr = drw.CreateLayer("SVUOTA")
            For i = 1 To TPS.Count
                Set entrata = drw.CreateCircle(D, TPS(i).Elements(1).EndXG, TPS(i).Elements(1).EndYG)
                entrata.SetLayer lyr
                entrata.CW = INFO.CW_entrata
                entrata.ToolInOut = acamINSIDE
                entrata.Selected = True
                MDe.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p.Group = 1))
                MDe.Pocket
            Next
        End If
    End If
End Function
'---- vero se una lavorazione ha fatto almeno un percorso (Pocket ritorna Nothing o una raccolta vuota) ----'
Private Function haPercorsi(ByVal tps As Object) As Boolean
    If tps Is Nothing Then Exit Function
    haPercorsi = tps.Count > 0
End Function
'---- frese per i menu del form: quelle di UTENSILI.DAT che hanno il file .art, in ordine alfabetico ----'
Public Function elencoFrese(ByVal MyDir As String) As Variant
    Dim Pin As Integer: Pin = FreeFile()
    On Error Resume Next
    Open MyDir + "\utensili\UTENSILI.DAT" For Input As #Pin
    If err.Number <> 0 Then
        err.Clear
        Exit Function
    End If
    On Error GoTo 0
    Dim righe() As String: righe = Split(Input$(LOF(Pin), #Pin), vbNewLine)
    Close #Pin
    Dim cartella As String: cartella = App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\"
    Dim nomi() As String, n As Long, k As Long, j As Long, nome As String
    For k = 0 To UBound(righe)
        If InStr(righe(k), "NOME=") > 0 Then
            nome = extractBetween(righe(k), "NOME=" + Chr(34), Chr(34))
            If nome <> "" And Dir(cartella & nome & ".art") <> "" Then
                ReDim Preserve nomi(n)
                'inserimento in ordine
                j = n
                Do While j > 0
                    If StrComp(nomi(j - 1), nome, vbTextCompare) <= 0 Then Exit Do
                    nomi(j) = nomi(j - 1)
                    j = j - 1
                Loop
                nomi(j) = nome
                n = n + 1
            End If
        End If
    Next k
    If n > 0 Then elencoFrese = nomi
End Function
'----------------- svasature ------------------------------------------------------------------------------'
' Fresa per svasature: punta a V (viva, o con un piatto in fondo) seguita da un fianco dritto. Dal profilo
' dell'utensile ricavo r0 (raggio del piatto in punta, 0 se viva), tanA (rientro del fianco per mm di altezza)
' e rMax (raggio massimo del fianco). Ritorna "" se va bene, altrimenti perche' no
Public Function svasatore(ByVal nome As String, ByRef r0 As Double, ByRef tanA As Double, ByRef rMax As Double) As String
    Dim f As String: f = App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" & nome & ".art"
    If Dir(f) = "" Then
        svasatore = "fresa " & nome & " non trovata"
        Exit Function
    End If
    App.SelectTool f
    Dim pr As path: Set pr = Nothing
    On Error Resume Next
    Set pr = App.GetCurrentTool.GetProfile
    On Error GoTo 0
    If pr Is Nothing Then
        svasatore = nome & " non ha la punta a V"
        Exit Function
    End If
    'il primo elemento parte dall'asse in punta: o e' gia' il fianco, o e' il piatto e il fianco viene dopo
    Dim e As Element, fianco As Element: Set fianco = Nothing
    Set e = pr.Elements(1)
    If Abs(e.StartXL) < 0.001 And Not e.IsArc Then
        If e.EndXL > e.StartXL + 0.001 And e.EndYL > e.StartYL + 0.001 Then
            Set fianco = e
        ElseIf Abs(e.EndYL - e.StartYL) < 0.001 And pr.Elements.Count > 1 Then
            If Not pr.Elements(2).IsArc Then
                If pr.Elements(2).EndXL > pr.Elements(2).StartXL + 0.001 And pr.Elements(2).EndYL > pr.Elements(2).StartYL + 0.001 Then Set fianco = pr.Elements(2)
            End If
        End If
    End If
    If fianco Is Nothing Then
        svasatore = nome & " non ha la punta a V"
    Else
        r0 = fianco.StartXL
        rMax = fianco.EndXL
        tanA = (fianco.EndXL - fianco.StartXL) / (fianco.EndYL - fianco.StartYL)
    End If
    pr.Delete
End Function
' Testo per il form: com'e' la fresa scelta per le svasature
Public Function descriviSvasatore(ByVal nome As String) As String
    If nome = "" Then
        descriviSvasatore = "nessuna fresa: le svasature non si lavorano, EST lo segnala"
        Exit Function
    End If
    Dim r0 As Double, tanA As Double, rMax As Double
    Dim perche As String: perche = svasatore(nome, r0, tanA, rMax)
    If perche <> "" Then
        descriviSvasatore = "non adatta: " & perche
    Else
        descriviSvasatore = "punta a V di " & num(2 * Atn(tanA) * 180 / pi) & " gradi" & IIf(r0 > 0, " con piatto D" & num(2 * r0), "") & _
                            ", svasature fino a D" & num(2 * rMax)
    End If
End Function
' Svasatura (cerchio sul layer SVASA, cono dalla cima Z_TOP per PRF con corsa in pianta "corsa"): affondo al
' centro con la fresa a V fino a dove il fianco passa per il bordo in cima. La punta scende sotto il fondo del
' cono: lo faccio solo se li' sotto c'e' un foro largo e profondo abbastanza. Ritorna "" se lavorata, se no perche'
Public Function svasa(ByRef drw As Drawing, ByRef p As path, ByRef INFO As infoSVASA, ByRef bag As Object) As String
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    If INFO.Fsvasa = "" Then
        svasa = "nessuna fresa scelta per le svasature: impostazioni, pagina SVASA"
        Exit Function
    End If
    Dim r0 As Double, tanA As Double, rMax As Double
    svasa = svasatore(INFO.Fsvasa, r0, tanA, rMax)
    If svasa <> "" Then Exit Function
    Dim R As Double: R = p.Elements(1).Radius
    Dim cx As Double: cx = p.Elements(1).CenterXG
    Dim cy As Double: cy = p.Elements(1).CenterYG
    Dim zT As Double: zT = p.Attribute(Z_TOP)
    Dim zB As Double: zB = p.Attribute(Z_BOTTOM)
    Dim gradiPezzo As Double: gradiPezzo = 2 * Atn(p.Attribute("corsa") / (zT - zB)) * 180 / pi
    Dim gradiFresa As Double: gradiFresa = 2 * Atn(tanA) * 180 / pi
    If Abs(gradiPezzo - gradiFresa) > 4 Then
        svasa = "cono di " & num(gradiPezzo) & " gradi, la fresa " & INFO.Fsvasa & " e' di " & num(gradiFresa)
        Exit Function
    End If
    If R > rMax Then
        svasa = "piu' larga della fresa " & INFO.Fsvasa
        Exit Function
    End If
    If R < r0 Then
        svasa = "piu' stretta della punta della fresa " & INFO.Fsvasa
        Exit Function
    End If
    'quota della punta: il fianco passa per il bordo in cima
    Dim zPunta As Double: zPunta = zT - (R - r0) / tanA
    If zPunta < zB - 0.01 Then
        'sotto il cono la fresa e' larga quanto al fondo del cono, poi si stringe: serve un foro almeno cosi'
        Dim rServe As Double: rServe = r0 + (zB - zPunta) * tanA
        Dim q As path, trovato As Boolean
        For Each q In drw.Geometries
            If Not q.IsSame(p) And q.Elements.Count = 1 Then
                If q.Elements(1).IsArc And q.GetLayer.Name <> "SVASA" And q.GetLayer.Name <> "EST" Then
                    If Sqr((q.Elements(1).CenterXG - cx) ^ 2 + (q.Elements(1).CenterYG - cy) ^ 2) <= 0.05 And q.Elements(1).Radius >= rServe - 0.05 And _
                       q.Attribute(Z_TOP) >= zB - 0.01 And q.Attribute(Z_BOTTOM) <= zPunta + 0.01 Then trovato = True
                End If
            End If
        Next q
        If Not trovato Then
            svasa = "sotto non c'e' un foro D" & num(2 * rServe) & " profondo fino a " & num(zPunta) & " per la punta della fresa"
            Exit Function
        End If
    End If
    '---- affondo come una foratura, con la profondita' alla punta ----'
    Dim g As path
    For Each g In drw.Geometries
        g.Selected = False
    Next g
    App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" & INFO.Fsvasa & ".art"
    p.Selected = True
    Dim MD As MillData: Set MD = App.CreateMillData
    MD.Attribute("tipo") = "SVASA"
    MD.DrillType = acamDRILL
    MD.HoleDepthIsShoulder = False
    MD.SafeRapidLevel = 30
    MD.FeedDownDistance = 3
    MD.BottomOfHole = zPunta
    MD.OpNo = setOpNum(bag, App.GetCurrentTool.Name + "SVASA")
    If MD.DrillTap Is Nothing Then svasa = "Alphacam non ha fatto il percorso con " & INFO.Fsvasa
    p.Selected = False
End Function
'----------------- fori orizzontali ---------------------------------------------'
Public Function FO(ByRef drw As Drawing, ByRef p As Paths, utensili() As String, ByRef INFO As infoFORO, ByRef bag As Object)
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim MD As MillData
    Set MD = App.CreateMillData
    MD.Attribute("tipo") = "FO"
    Dim BOTTOM As Double: BOTTOM = p(1).Attribute("LicomUKDMBGeoZLevelBottom")
    '---- seleziono il tool che voglio (punta o fresa) --------------------------'
    Dim D As Variant: D = Round(p(1).Elements(1).Radius * 2, 1)
    Dim NOMUT As String: NOMUT = LUT_fori(D, "PO", utensili, False)
    '------------ se non trovo punta non lo faccio ------------------------------'
    If Not NOMUT = "" Then
        '------ non ho punte orizzontali da 4-5 --> segno con la 8 1.5mm --------'
        If NOMUT = "5" Or NOMUT = "5LANCIA" Or NOMUT = "4" Or NOMUT = "4LANCIA" Then
            NOMUT = "8"
            BOTTOM = -1.5
        End If
        '------------- seleziono il tool che voglio -----------------------------'
        App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\Punte a forare\" + NOMUT + ".art"
        p.Selected = True
        '---------- setto parametri foro ----------------------------------------'
        MD.DrillType = acamDRILL
        MD.HoleDepthIsShoulder = False
        MD.SafeRapidLevel = 30
        MD.FeedDownDistance = 3
        MD.BottomOfHole = BOTTOM
        MD.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p(1).Group = 1))
        MD.DrillTap
    Else
        MsgBox ("nessuna punta per foro orizzontale da con D = " + CStr(D))
    End If
End Function
'----------------- fori verticali -----------------------------------------------'
Public Function FV(ByRef drw As Drawing, ByRef p As Paths, lancia As Boolean, utensili() As String, ByRef INFO As infoFORO, ByRef bag As Object)
    '-------------- rinomino attributi ------------------------------------------'
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim tipo As String: tipo = "PV"
    Dim MD As MillData
    Set MD = App.CreateMillData
    MD.Attribute("tipo") = "FV"
    Dim BOTTOM As Double
    '---- seleziono il tool che voglio (punta o fresa) --------------------------'
    Dim D As Variant: D = Round(p(1).Elements(1).Radius * 2, 1)
    If lancia Then
        BOTTOM = p(1).Attribute(Z_BOTTOM) - 6
    Else
        BOTTOM = p(1).Attribute(Z_BOTTOM)
    End If
    
    '----------------------------------------------------------------------------'
    Dim NOMUT As String: NOMUT = LUT_fori(D, tipo, utensili, lancia)
    If Not NOMUT = "" Then
        If tipo = "PV" Then
            App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\Punte a forare\" + NOMUT + ".art"
        ElseIf tipo = "FRV" Then
            App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + NOMUT + ".art"
        End If
        p.Selected = True
        '---------- setto parametri foro -----------------------------------------'
        MD.DrillType = acamDRILL
        MD.HoleDepthIsShoulder = False
        MD.SafeRapidLevel = 30
        MD.FeedDownDistance = 3
        MD.BottomOfHole = BOTTOM
        MD.OpNo = setOpNum(bag, App.GetCurrentTool.Name + CStr(p(1).Group = 1))
        MD.DrillTap
    End If
End Function
'------------ squadratura lama ----------------------------------------------------'
Public Function Lama(ByRef drw As Drawing, ByRef SOLID As SolidPart, INFO As infoLAMA)
  '---------------seleziono utensile = Lama ------------------------'
  App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\LAMA-160.art"
  '-------------- dichiaro variabili -------------------------------'
  Dim MD As MillData
  Set MD = App.CreateMillData
  Set lyr = drw.CreateLayer("LAMA")
  Dim PS As Paths
  Dim pts As Paths: Set pts = drw.CreatePathCollection
  Dim p As path
  '-------------- creo geometrie -----------------------------------'
  If INFO.Pretaglio Then
    'lato 3
    pts.Add drw.Create2DLine(SOLID.minX - 10, SOLID.MinY - INFO.Offset, SOLID.MaxX + 60, SOLID.MinY - INFO.Offset)
    pts.Add drw.Create2DLine(SOLID.MaxX + 60, SOLID.MinY - INFO.Offset, SOLID.minX - 10, SOLID.MinY - INFO.Offset)
    'lato 1
    pts.Add drw.Create2DLine(SOLID.minX - 10, SOLID.maxY + INFO.Offset, SOLID.MaxX + 60, SOLID.maxY + INFO.Offset)
    pts.Add drw.Create2DLine(SOLID.MaxX + 60, SOLID.maxY + INFO.Offset, SOLID.minX - 10, SOLID.maxY + INFO.Offset)
    'lato 2
    pts.Add drw.Create2DLine(SOLID.MaxX + INFO.Offset, SOLID.maxY + 60, SOLID.MaxX + INFO.Offset, SOLID.MinY - 60)
    pts.Add drw.Create2DLine(SOLID.MaxX + INFO.Offset, SOLID.MinY - 60, SOLID.MaxX + INFO.Offset, SOLID.maxY + 60)
    'lato 4
    pts.Add drw.Create2DLine(SOLID.minX - INFO.Offset, SOLID.maxY + 60, SOLID.minX - INFO.Offset, SOLID.MinY - 60)
    pts.Add drw.Create2DLine(SOLID.minX - INFO.Offset, SOLID.MinY - 60, SOLID.minX - INFO.Offset, SOLID.maxY + 60)
  Else
    'lato 3
    pts.Add drw.Create2DLine(SOLID.minX - 10, SOLID.MinY - INFO.Offset, SOLID.MaxX + 60, SOLID.MinY - INFO.Offset)
    'lato 1
    pts.Add drw.Create2DLine(SOLID.minX - 10, SOLID.maxY + INFO.Offset, SOLID.MaxX + 60, SOLID.maxY + INFO.Offset)
    'lato 2
    pts.Add drw.Create2DLine(SOLID.MaxX + INFO.Offset, SOLID.maxY + 60, SOLID.MaxX + INFO.Offset, SOLID.MinY - 60)
    'lato 4
    pts.Add drw.Create2DLine(SOLID.minX - INFO.Offset, SOLID.maxY + 60, SOLID.minX - INFO.Offset, SOLID.MinY - 60)
  End If
  '----------- LUT per posizione lama ------------------------------'
  Dim LUT_Saw() As Variant
  If INFO.Pretaglio Then
    ReDim LUT_Saw(1 To 8)
    LUT_Saw(1) = acamSawHeadLEFT
    LUT_Saw(2) = acamSawHeadRIGHT
    LUT_Saw(3) = acamSawHeadRIGHT
    LUT_Saw(4) = acamSawHeadLEFT
    LUT_Saw(5) = acamSawHeadRIGHT
    LUT_Saw(6) = acamSawHeadLEFT
    LUT_Saw(7) = acamSawHeadLEFT
    LUT_Saw(8) = acamSawHeadRIGHT
  Else
    ReDim LUT_Saw(1 To 4)
    LUT_Saw(1) = acamSawHeadLEFT
    LUT_Saw(2) = acamSawHeadRIGHT
    LUT_Saw(3) = acamSawHeadRIGHT
    LUT_Saw(4) = acamSawHeadLEFT
  End If
  '------------------- setto MillData ------------------------------'
  Dim i As Integer: i = 1
  While i <= pts.Count
    'normale
    pts(i).SetLayer lyr
    pts(i).ToolInOut = acamOUTSIDE
    pts(i).Selected = True
    MD.SawOpenEnds = acamSawCUT_ON
    MD.SawHeadPosition = LUT_Saw(i)
    MD.FinalDepth = SOLID.minZ - 3
    MD.NumberOfCuts = 1
    MD.OpNo = 0
    MD.OpGroup = 1
    Set PS = MD.Saw
    pts(i).Selected = False
    i = i + 1
    'pretaglio
    If INFO.Pretaglio Then
        pts(i).SetLayer lyr
        pts(i).ToolInOut = acamOUTSIDE
        pts(i).Selected = True
        MD.SawOpenEnds = acamSawCUT_ON
        MD.SawHeadPosition = LUT_Saw(i)
        MD.FinalDepth = SOLID.minZ / 2
        MD.NumberOfCuts = 1
        MD.OpNo = 0
        MD.OpGroup = 1
        Set PS = MD.Saw
        pts(i).Selected = False
        i = i + 1
    End If
  Wend
End Function
'------------- lookup table PUNTE -----------------------------------------------'
Public Function LUT_fori(D As Variant, ByRef tipo As String, utensili() As String, lancia As Boolean, Optional ByRef FtoS As Boolean) As String
    Dim tmp As String
    '----------- tipi ----------------------------------------------'
    'PV = punta verticale
    'PO = punta orizzontale
    'FRV=fresa verticale (non ho frese orizzontali)
    '------------------- punte a forare ----------------------------'
    If tipo = "PV" Or tipo = "PO" Then
        Select Case D
            Case 4
                tmp = "4LANCIA"
            Case 5
                If lancia Then
                    tmp = "5LANCIA"
                Else
                    tmp = "5"
                End If
            Case 7
                If lancia Then
                    tmp = "7LANCIA"
                Else
                    tmp = "7"
                End If
            Case 8
                If lancia Then
                    tmp = "8LANCIA"
                Else
                    tmp = "8"
                End If
            Case 10
                If lancia Then
                    tmp = "10LANCIA"
                Else
                    tmp = "10"
                End If
            Case 14
                tmp = "14"
            Case 15
                tmp = "15"
            Case 20
                tmp = "20"
            Case 35
                tmp = "35"
        End Select
        'se non trovo nessuna punta provo con le frese solo se era PV
        If IsEmpty(tmp) Or tmp = "" Then
            If tipo = "PV" Then
                tipo = "FRV"
            Else
                LUT_fori = ""
            End If
        Else
            LUT_fori = tmp
        End If
    End If
    '---------------------------- fresa a forare ---------------------------'
    If tipo = "FRV" Then
        Dim trovato As Boolean: trovato = True
        tmp = infoD(utensili, D, trovato)
        'se non trovo niente metto altra condizione
        If trovato Then
            LUT_fori = tmp
            FtoS = False
        ElseIf Not (IsEmpty(tmp) Or tmp = "") Then
            LUT_fori = tmp
            FtoS = True
        Else
            LUT_fori = ""
            FtoS = False
            MsgBox ("nessuna punta o fresa con D = " + CStr(D) + "  -->  svuotamento")
        End If
    End If
End Function
'---- fresa per un foro: quella col diametro uguale, altrimenti la piu' grande che ci sta; mai la lama ----'
'     (UTENSILI.DAT: TIPO=0 frese, TIPO=1 lama). Vuoto se non c'e' niente di adatto
Public Function infoD(utensili() As String, D As Variant, Optional ByRef trovato As Boolean) As String
    Dim DIA As Variant, i As Long
    Dim migliore As Double: migliore = 0
    Dim pos As Long: pos = -1
    trovato = False
    For i = 0 To UBound(utensili()) - 10
        If utensili(i) = "PPANT" Then
            If InStr(utensili(i + 3), "TIPO=0") > 0 Then
                DIA = str2dou(extractAfter(utensili(i + 2), "D=")) / 10000
                If eq(DIA, D) Then
                    infoD = extractBetween(utensili(i + 7), "NOME=" + Chr(34), Chr(34))
                    trovato = True
                    Exit Function
                ElseIf DIA < D And DIA > migliore Then
                    migliore = DIA
                    pos = i
                End If
            End If
        End If
    Next i
    If pos >= 0 Then infoD = extractBetween(utensili(pos + 7), "NOME=" + Chr(34), Chr(34))
End Function
'genitore di pat: il profilo piu' piccolo che lo contiene (padri: nome del figlio -> genitore)
Public Function setParent(ByRef pat As path, ByRef pats As Paths, ByRef padri As Object)
    Dim p As path
    Dim Acurr As Double
    Dim Amin As Double: Amin = 1E+30
    Dim parent As path: Set parent = Nothing
    For Each p In pats
        If Not p.IsSame(pat) Then
            If pat.TestInsidePath(p) = acamResultTRUE Then
                Acurr = p.GetArea(acamWHITE)
                If Acurr <= Amin Then
                    Amin = Acurr
                    Set parent = p
                End If
            End If
        End If
    Next p
    If Not parent Is Nothing Then Set padri(pat.Name) = parent
End Function
'seleziono le isole insieme alla tasca: lavorate dall'esterno, restano in piedi
Public Sub selezionaIsole(ByRef isole As Paths, cw As Variant)
    If isole Is Nothing Then Exit Sub
    Dim q As path
    For Each q In isole
        q.CW = cw
        q.ToolInOut = acamOUTSIDE
        q.Selected = True
    Next q
End Sub
'un figlio con lo stesso fondo del genitore e' un'isola: materiale che resta in piedi dentro la tasca
Public Function isola(ByRef p As path, ByRef padri As Object) As Boolean
    If Not padri.Exists(p.Name) Then Exit Function
    isola = eq(padri(p.Name).Attribute("LicomUKDMBGeoZLevelBottom"), p.Attribute("LicomUKDMBGeoZLevelBottom"), 0.01)
End Function
'svuoto p lasciando in piedi le isole. Un'isola piu' bassa della cima di p non c'e' nella fascia sopra di lei:
'svuoto a fasce, dall'alto, ognuna con le sole isole che la attraversano tutta
Public Function svuotaConIsole(ByRef drw As Drawing, ByRef p As path, ByRef isole As Paths, ByRef INFO As infoSVUOTA, ByRef bag As Object)
    Const Z_TOP As String = "LicomUKDMBGeoZLevelTop"
    Const Z_BOTTOM As String = "LicomUKDMBGeoZLevelBottom"
    Dim cima As Double: cima = p.Attribute(Z_TOP)
    Dim fondo As Double: fondo = p.Attribute(Z_BOTTOM)
    Dim livelli() As Variant, q As path, k As Long
    For Each q In isole
        If q.Attribute(Z_TOP) < cima - 0.01 Then newItem livelli, q.Attribute(Z_TOP)
    Next q
    newItem livelli, fondo
    Quicksort livelli, LBound(livelli), UBound(livelli)
    Dim sopra As Double: sopra = cima
    Dim banda As Paths
    For k = UBound(livelli) To LBound(livelli) Step -1
        Set banda = drw.CreatePathCollection
        For Each q In isole
            If q.Attribute(Z_TOP) >= sopra - 0.01 Then banda.Add q
        Next q
        p.Attribute(Z_TOP) = sopra
        p.Attribute(Z_BOTTOM) = livelli(k)
        If banda.Count > 0 Then
            svuota drw, p, INFO, bag, banda
        Else
            svuota drw, p, INFO, bag
        End If
        sopra = livelli(k)
    Next k
    p.Attribute(Z_TOP) = cima
    p.Attribute(Z_BOTTOM) = fondo
End Function
'------------ leggo settaggi generali -----------------------------'
Public Function getSettings(MyDir As String, ByRef LSS As savedSettings)
    Dim Pin As Integer: Pin = FreeFile()
    On Error Resume Next
    Open MyDir + "\\DATA" For Input As #Pin
    If err.Number <> 0 Then
        MsgBox "DATA non leggibile: " & err.Description
        err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

        Dim A() As String: A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
    Close #Pin
    Dim i As Long
    For i = 0 To UBound(A)
        If InStr(A(i), "TIPO") <> 0 Then
            LSS.tipo = extractAfter(A(i), "TIPO = ")
        ElseIf InStr(A(i), "RIORDINA") <> 0 Then
            LSS.Riordina = CBool(extractAfter(A(i), "RIORDINA = "))
        End If
    Next
End Function
'----------------- aggiorno database con informazioni cambiate ------'
Public Function setSettings(ByRef LSS As savedSettings)
    Dim i As Integer
    Dim DATABASE() As String
    ReDim Preserve DATABASE(0)
    DATABASE(0) = "TIPO = " + LSS.tipo
    ReDim Preserve DATABASE(1)
    DATABASE(1) = "RIORDINA = " + CStr(CInt(LSS.Riordina))
    '------salvo i valori nel database--------------------'
    esporta LSS.MyDir + "\DATA", DATABASE()
 End Function
'-----apro database e setto valori---------------------------------'
Public Function readINFO(MyDir As String, tipo As String, ByRef INFO As INFORMAZIONI)
    Dim Pin As Integer: Pin = FreeFile()
    On Error Resume Next
    Open MyDir + "\" + tipo For Input As #Pin
    If err.Number <> 0 Then
        MsgBox "File " & tipo & " non leggibile: " & err.Description
        err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    Dim A() As String: A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
    Close #Pin
    'un file di tecnologia di prima delle svasature non ha la chiave: uso la fresa a V a 90 gradi
    INFO.SVASA_info.Fsvasa = "FRE-INCI"
    Dim i As Long
    For i = 0 To UBound(A)
        '----------- ESTERNO ------------------------------------------'
        If InStr(A(i), "EST_DOPPIA") <> 0 Then
            INFO.EST_info.doppia = CBool(extractAfter(A(i), "EST_DOPPIA = "))
        ElseIf InStr(A(i), "EST_CW1") <> 0 Then
            INFO.EST_info.CW_profilo_1 = CBool(extractAfter(A(i), "EST_CW1 = "))
        ElseIf InStr(A(i), "EST_OFFSET1") <> 0 Then
            INFO.EST_info.offset_profilo_1 = str2dou(extractAfter(A(i), "EST_OFFSET1 = "))
        ElseIf InStr(A(i), "EST_FRESA1") <> 0 Then
            INFO.EST_info.Fprofilo_1 = extractAfter(A(i), "EST_FRESA1 = ")
        ElseIf InStr(A(i), "EST_SOTTO1") <> 0 Then
            INFO.EST_info.sotto1 = CInt(Replace(extractAfter(A(i), "EST_SOTTO1 = "), ".", ","))
        ElseIf InStr(A(i), "EST_NP1") <> 0 Then
            INFO.EST_info.NP1 = CInt(Replace(extractAfter(A(i), "EST_NP1 = "), ".", ","))
        ElseIf InStr(A(i), "EST_T11") <> 0 Then
            INFO.EST_info.T11 = str2dou(extractAfter(A(i), "EST_T11 = "))
        ElseIf InStr(A(i), "EST_T21") <> 0 Then
            INFO.EST_info.T21 = str2dou(extractAfter(A(i), "EST_T21 = "))
        ElseIf InStr(A(i), "EST_CW2") <> 0 Then
            INFO.EST_info.CW_profilo_2 = CBool(extractAfter(A(i), "EST_CW2 = "))
        ElseIf InStr(A(i), "EST_OFFSET2") <> 0 Then
            INFO.EST_info.offset_profilo_2 = str2dou(extractAfter(A(i), "EST_OFFSET2 = "))
        ElseIf InStr(A(i), "EST_FRESA2") <> 0 Then
            INFO.EST_info.Fprofilo_2 = extractAfter(A(i), "EST_FRESA2 = ")
        ElseIf InStr(A(i), "EST_SOTTO2") <> 0 Then
            INFO.EST_info.sotto2 = CInt(Replace(extractAfter(A(i), "EST_SOTTO2 = "), ".", ","))
        ElseIf InStr(A(i), "EST_NP2") <> 0 Then
            INFO.EST_info.NP2 = CInt(Replace(extractAfter(A(i), "EST_NP2 = "), ".", ","))
        ElseIf InStr(A(i), "EST_T12") <> 0 Then
            INFO.EST_info.T12 = str2dou(extractAfter(A(i), "EST_T12 = "))
        ElseIf InStr(A(i), "EST_T22") <> 0 Then
            INFO.EST_info.T22 = str2dou(extractAfter(A(i), "EST_T22 = "))
            
        
        ElseIf InStr(A(i), "EST_TRIPLA") <> 0 Then
            INFO.EST_info.tripla = CBool(extractAfter(A(i), "EST_TRIPLA = "))
        ElseIf InStr(A(i), "EST_CW3") <> 0 Then
            INFO.EST_info.CW_profilo_3 = CBool(extractAfter(A(i), "EST_CW3 = "))
        ElseIf InStr(A(i), "EST_OFFSET3") <> 0 Then
            INFO.EST_info.offset_profilo_3 = str2dou(extractAfter(A(i), "EST_OFFSET3 = "))
        ElseIf InStr(A(i), "EST_FRESA3") <> 0 Then
            INFO.EST_info.Fprofilo_3 = extractAfter(A(i), "EST_FRESA3 = ")
        ElseIf InStr(A(i), "EST_SOTTO3") <> 0 Then
            INFO.EST_info.sotto3 = CInt(Replace(extractAfter(A(i), "EST_SOTTO3 = "), ".", ","))
        ElseIf InStr(A(i), "EST_NP3") <> 0 Then
            INFO.EST_info.NP3 = CInt(Replace(extractAfter(A(i), "EST_NP3 = "), ".", ","))
        ElseIf InStr(A(i), "EST_T13") <> 0 Then
            INFO.EST_info.T13 = str2dou(extractAfter(A(i), "EST_T13 = "))
        ElseIf InStr(A(i), "EST_T23") <> 0 Then
            INFO.EST_info.T23 = str2dou(extractAfter(A(i), "EST_T23 = "))
            
        '----------- INTERNO ------------------------------------------'
        ElseIf InStr(A(i), "INT_CW1") <> 0 Then
            INFO.INT_info.CW_profilo_1 = CBool(extractAfter(A(i), "INT_CW1 = "))
        ElseIf InStr(A(i), "INT_OFFSET1") <> 0 Then
            INFO.INT_info.offset_profilo_1 = str2dou(extractAfter(A(i), "INT_OFFSET1 = "))
        ElseIf InStr(A(i), "INT_FRESA1") <> 0 Then
            INFO.INT_info.Fprofilo_1 = extractAfter(A(i), "INT_FRESA1 = ")
        ElseIf InStr(A(i), "INT_SOTTO1") <> 0 Then
            INFO.INT_info.sotto1 = str2dou(extractAfter(A(i), "INT_SOTTO1 = "))
        ElseIf InStr(A(i), "INT_NP1") <> 0 Then
            INFO.INT_info.NP1 = CInt(Replace(extractAfter(A(i), "INT_NP1 = "), ".", ","))
        ElseIf InStr(A(i), "INT_T11") <> 0 Then
            INFO.INT_info.T11 = str2dou(extractAfter(A(i), "INT_T11 = "))
        ElseIf InStr(A(i), "INT_T21") <> 0 Then
            INFO.INT_info.T21 = str2dou(extractAfter(A(i), "INT_T21 = "))
        ElseIf InStr(A(i), "INT_DOPPIA") <> 0 Then
            INFO.INT_info.doppia = CBool(extractAfter(A(i), "INT_DOPPIA = "))
        ElseIf InStr(A(i), "INT_CW2") <> 0 Then
            INFO.INT_info.CW_profilo_2 = CBool(extractAfter(A(i), "INT_CW2 = "))
        ElseIf InStr(A(i), "INT_OFFSET2") <> 0 Then
            INFO.INT_info.offset_profilo_2 = str2dou(extractAfter(A(i), "INT_OFFSET2 = "))
        ElseIf InStr(A(i), "INT_FRESA2") <> 0 Then
            INFO.INT_info.Fprofilo_2 = extractAfter(A(i), "INT_FRESA2 = ")
        ElseIf InStr(A(i), "INT_SOTTO2") <> 0 Then
            INFO.INT_info.sotto2 = str2dou(extractAfter(A(i), "INT_SOTTO2 = "))
        ElseIf InStr(A(i), "INT_NP2") <> 0 Then
            INFO.INT_info.NP2 = CInt(Replace(extractAfter(A(i), "INT_NP2 = "), ".", ","))
        ElseIf InStr(A(i), "INT_T12") <> 0 Then
            INFO.INT_info.T12 = str2dou(extractAfter(A(i), "INT_T12 = "))
        ElseIf InStr(A(i), "INT_T22") <> 0 Then
            INFO.INT_info.T22 = str2dou(extractAfter(A(i), "INT_T22 = "))
        '----------- SVUOTA ------------------------------------------'
        ElseIf InStr(A(i), "SVUOTA_CW_PROFILO") <> 0 Then
            INFO.SVUOTA_info.CW_profilo = CBool(extractAfter(A(i), "SVUOTA_CW_PROFILO = "))
        ElseIf InStr(A(i), "SVUOTA_FRESA_PROFILO") <> 0 Then
            INFO.SVUOTA_info.Fprofilo = extractAfter(A(i), "SVUOTA_FRESA_PROFILO = ")
        ElseIf InStr(A(i), "SVUOTA_NP_PROFILO") <> 0 Then
            INFO.SVUOTA_info.NP_Profilo = CInt(extractAfter(A(i), "SVUOTA_NP_PROFILO = "))
        ElseIf InStr(A(i), "SVUOTA_T1P") <> 0 Then
            INFO.SVUOTA_info.T1P = str2dou(extractAfter(A(i), "SVUOTA_T1P = "))
        ElseIf InStr(A(i), "SVUOTA_T2P") <> 0 Then
            INFO.SVUOTA_info.T2P = str2dou(extractAfter(A(i), "SVUOTA_T2P = "))
        ElseIf InStr(A(i), "SVUOTA_OFFP") <> 0 Then
            INFO.SVUOTA_info.OFFP = str2dou(extractAfter(A(i), "SVUOTA_OFFP = "))
        ElseIf InStr(A(i), "SVUOTA_CW_ENTRATA") <> 0 Then
            INFO.SVUOTA_info.CW_entrata = CBool(extractAfter(A(i), "SVUOTA_CW_ENTRATA = "))
        ElseIf InStr(A(i), "SVUOTA_FRESA_ENTRATA") <> 0 Then
            INFO.SVUOTA_info.Fentrata = extractAfter(A(i), "SVUOTA_FRESA_ENTRATA = ")
        ElseIf InStr(A(i), "SVUOTA_NP_ENTRATA") <> 0 Then
            INFO.SVUOTA_info.NP_Entrata = CInt(extractAfter(A(i), "SVUOTA_NP_ENTRATA = "))
        ElseIf InStr(A(i), "SVUOTA_T1E") <> 0 Then
            INFO.SVUOTA_info.T1E = str2dou(extractAfter(A(i), "SVUOTA_T1E = "))
        ElseIf InStr(A(i), "SVUOTA_T2E") <> 0 Then
            INFO.SVUOTA_info.T2E = str2dou(extractAfter(A(i), "SVUOTA_T2E = "))
        ElseIf InStr(A(i), "SVUOTA_OFFE") <> 0 Then
            INFO.SVUOTA_info.OFFE = str2dou(extractAfter(A(i), "SVUOTA_OFFE = "))
        ElseIf InStr(A(i), "SVUOTA_CW1") <> 0 Then
            INFO.SVUOTA_info.CW_svuota_1 = CBool(extractAfter(A(i), "SVUOTA_CW1 = "))
        ElseIf InStr(A(i), "SVUOTA_FRESA1") <> 0 Then
            INFO.SVUOTA_info.Fsvuota_1 = extractAfter(A(i), "SVUOTA_FRESA1 = ")
        ElseIf InStr(A(i), "SVUOTA_NP1") <> 0 Then
            INFO.SVUOTA_info.NP_svuota_1 = CInt(extractAfter(A(i), "SVUOTA_NP1 = "))
        ElseIf InStr(A(i), "SVUOTA_T1F1") <> 0 Then
            INFO.SVUOTA_info.T1F1 = str2dou(extractAfter(A(i), "SVUOTA_T1F1 = "))
        ElseIf InStr(A(i), "SVUOTA_T2F1") <> 0 Then
            INFO.SVUOTA_info.T2F1 = str2dou(extractAfter(A(i), "SVUOTA_T2F1 = "))
        ElseIf InStr(A(i), "SVUOTA_OFF1") <> 0 Then
            INFO.SVUOTA_info.OFF1 = str2dou(extractAfter(A(i), "SVUOTA_OFF1 = "))
        ElseIf InStr(A(i), "SVUOTA_CW2") <> 0 Then
            INFO.SVUOTA_info.CW_svuota_2 = CBool(extractAfter(A(i), "SVUOTA_CW2 = "))
        ElseIf InStr(A(i), "SVUOTA_FRESA2") <> 0 Then
            INFO.SVUOTA_info.Fsvuota_2 = extractAfter(A(i), "SVUOTA_FRESA2 = ")
        ElseIf InStr(A(i), "SVUOTA_NP2") <> 0 Then
            INFO.SVUOTA_info.NP_svuota_2 = CInt(extractAfter(A(i), "SVUOTA_NP2 = "))
        ElseIf InStr(A(i), "SVUOTA_T1F2") <> 0 Then
            INFO.SVUOTA_info.T1F2 = str2dou(extractAfter(A(i), "SVUOTA_T1F2 = "))
        ElseIf InStr(A(i), "SVUOTA_T2F2") <> 0 Then
            INFO.SVUOTA_info.T2F2 = str2dou(extractAfter(A(i), "SVUOTA_T2F2 = "))
        ElseIf InStr(A(i), "SVUOTA_OFF2") <> 0 Then
            INFO.SVUOTA_info.OFF2 = str2dou(extractAfter(A(i), "SVUOTA_OFF2 = "))
        ElseIf InStr(A(i), "SVUOTA_CW3") <> 0 Then
            INFO.SVUOTA_info.CW_svuota_3 = CBool(extractAfter(A(i), "SVUOTA_CW3 = "))
        ElseIf InStr(A(i), "SVUOTA_FRESA3") <> 0 Then
            INFO.SVUOTA_info.Fsvuota_3 = extractAfter(A(i), "SVUOTA_FRESA3 = ")
        ElseIf InStr(A(i), "SVUOTA_NP3") <> 0 Then
            INFO.SVUOTA_info.NP_svuota_3 = CInt(extractAfter(A(i), "SVUOTA_NP3 = "))
        ElseIf InStr(A(i), "SVUOTA_T1F3") <> 0 Then
            INFO.SVUOTA_info.T1F3 = str2dou(extractAfter(A(i), "SVUOTA_T1F3 = "))
        ElseIf InStr(A(i), "SVUOTA_T13") <> 0 Then
            'nome sbagliato che writeINFO scriveva prima del 13/12/2026
            INFO.SVUOTA_info.T1F3 = str2dou(extractAfter(A(i), "SVUOTA_T13 = "))
        ElseIf InStr(A(i), "SVUOTA_T2F3") <> 0 Then
            INFO.SVUOTA_info.T2F3 = str2dou(extractAfter(A(i), "SVUOTA_T2F3 = "))
        ElseIf InStr(A(i), "SVUOTA_OFF3") <> 0 Then
            INFO.SVUOTA_info.OFF3 = str2dou(extractAfter(A(i), "SVUOTA_OFF3 = "))
        '-------------- FORI ------------------------------------------'
        ElseIf InStr(A(i), "FORO_FRESA") <> 0 Then
            INFO.FORO_info.Fforo = extractAfter(A(i), "FORO_FRESA = ")
        ElseIf InStr(A(i), "FORO_PUNTA") <> 0 Then
            INFO.FORO_info.Pforo = extractAfter(A(i), "FORO_PUNTA = ")
        '-------------- SVASATURE -------------------------------------'
        ElseIf InStr(A(i), "SVASA_FRESA") <> 0 Then
            INFO.SVASA_info.Fsvasa = Trim$(extractAfter(A(i), "SVASA_FRESA ="))
            
        '------------- LAMA -------------------------------------------'
        ElseIf InStr(A(i), "SQUADRATURA_ONOFF") <> 0 Then
            INFO.LAMA_info.OnOff = CBool(extractAfter(A(i), "SQUADRATURA_ONOFF = "))
        ElseIf InStr(A(i), "SQUADRATURA_PRETAGLIO") <> 0 Then
            INFO.LAMA_info.Pretaglio = CBool(extractAfter(A(i), "SQUADRATURA_PRETAGLIO = "))
        ElseIf InStr(A(i), "SQUADRATURA_OFF") <> 0 Then
            INFO.LAMA_info.Offset = str2dou(extractAfter(A(i), "SQUADRATURA_OFF = "))
            
        '----------- FEATURES -----------------------------------------'
        ElseIf InStr(A(i), "CORD_ERR") <> 0 Then
            INFO.FEATURE_info.cordErr = str2dou(extractAfter(A(i), "CORD_ERR = "))
        ElseIf InStr(A(i), "CORD_R") <> 0 Then
            INFO.FEATURE_info.cordRmax = str2dou(extractAfter(A(i), "CORD_R = "))
        ElseIf InStr(A(i), "LIN_ERR") <> 0 Then
            INFO.FEATURE_info.linErr = str2dou(extractAfter(A(i), "LIN_ERR = "))
        ElseIf InStr(A(i), "FACET_ERR") <> 0 Then
            INFO.FEATURE_info.facetErr = str2dou(extractAfter(A(i), "FACET_ERR = "))
        ElseIf InStr(A(i), "A_ERR") <> 0 Then
            INFO.FEATURE_info.Aerr = str2dou(extractAfter(A(i), "A_ERR = "))
        End If
    Next
End Function
'----------------- aggiorno database con informazioni cambiate ------'
Public Function writeINFO(MyDir As String, tipo As String, ByRef INFO As INFORMAZIONI)
    Dim DATABASE() As String
    '------------ ESTERNO ------------------------------------------'
    ReDim Preserve DATABASE(0)
    DATABASE(0) = "------------- ESTERNO ------------------"
    ReDim Preserve DATABASE(1)
    DATABASE(1) = "EST_DOPPIA = " + CStr(CDbl(INFO.EST_info.doppia))
    ReDim Preserve DATABASE(2)
    DATABASE(2) = "EST_CW1 = " + CStr(CDbl(INFO.EST_info.CW_profilo_1))
    ReDim Preserve DATABASE(3)
    DATABASE(3) = "EST_OFFSET1 = " + CStr(INFO.EST_info.offset_profilo_1)
    ReDim Preserve DATABASE(4)
    DATABASE(4) = "EST_FRESA1 = " + INFO.EST_info.Fprofilo_1
    ReDim Preserve DATABASE(5)
    DATABASE(5) = "EST_SOTTO1 = " + CStr(INFO.EST_info.sotto1)
    ReDim Preserve DATABASE(6)
    DATABASE(6) = "EST_NP1 = " + CStr(INFO.EST_info.NP1)
    ReDim Preserve DATABASE(7)
    DATABASE(7) = "EST_T11 = " + CStr(INFO.EST_info.T11)
    ReDim Preserve DATABASE(8)
    DATABASE(8) = "EST_T21 = " + CStr(INFO.EST_info.T21)
    ReDim Preserve DATABASE(9)
    DATABASE(9) = "EST_CW2 = " + CStr(CDbl(INFO.EST_info.CW_profilo_2))
    ReDim Preserve DATABASE(10)
    DATABASE(10) = "EST_OFFSET2 = " + CStr(INFO.EST_info.offset_profilo_2)
    ReDim Preserve DATABASE(11)
    DATABASE(11) = "EST_FRESA2 = " + INFO.EST_info.Fprofilo_2
    ReDim Preserve DATABASE(12)
    DATABASE(12) = "EST_SOTTO2 = " + CStr(INFO.EST_info.sotto2)
    ReDim Preserve DATABASE(14)
    DATABASE(14) = "EST_NP2 = " + CStr(INFO.EST_info.NP2)
    ReDim Preserve DATABASE(15)
    DATABASE(15) = "EST_T12 = " + CStr(INFO.EST_info.T12)
    ReDim Preserve DATABASE(16)
    DATABASE(16) = "EST_T22 = " + CStr(INFO.EST_info.T22)
    
    
    ReDim Preserve DATABASE(17)
    DATABASE(17) = "EST_TRIPLA = " + CStr(CDbl(INFO.EST_info.tripla))
    ReDim Preserve DATABASE(18)
    DATABASE(18) = "EST_CW3 = " + CStr(CDbl(INFO.EST_info.CW_profilo_3))
    ReDim Preserve DATABASE(19)
    DATABASE(19) = "EST_OFFSET3 = " + CStr(INFO.EST_info.offset_profilo_3)
    ReDim Preserve DATABASE(20)
    DATABASE(20) = "EST_FRESA3 = " + INFO.EST_info.Fprofilo_3
    ReDim Preserve DATABASE(21)
    DATABASE(21) = "EST_SOTTO3 = " + CStr(INFO.EST_info.sotto3)
    ReDim Preserve DATABASE(23)
    DATABASE(23) = "EST_NP3 = " + CStr(INFO.EST_info.NP3)
    ReDim Preserve DATABASE(24)
    DATABASE(24) = "EST_T13 = " + CStr(INFO.EST_info.T13)
    ReDim Preserve DATABASE(25)
    DATABASE(25) = "EST_T23 = " + CStr(INFO.EST_info.T23)
    
    
    
    '------------ INTERNO ------------------------------------------'
    ReDim Preserve DATABASE(26)
    DATABASE(26) = "------------- INTERNO ------------------"
    ReDim Preserve DATABASE(27)
    DATABASE(27) = "INT_DOPPIA = " + CStr(CDbl(INFO.INT_info.doppia))
    ReDim Preserve DATABASE(28)
    DATABASE(28) = "INT_CW1 = " + CStr(CDbl(INFO.INT_info.CW_profilo_1))
    ReDim Preserve DATABASE(29)
    DATABASE(29) = "INT_OFFSET1 = " + CStr(INFO.INT_info.offset_profilo_1)
    ReDim Preserve DATABASE(30)
    DATABASE(30) = "INT_FRESA1 = " + INFO.INT_info.Fprofilo_1
    ReDim Preserve DATABASE(31)
    DATABASE(31) = "INT_SOTTO1 = " + CStr(INFO.INT_info.sotto1)
    ReDim Preserve DATABASE(32)
    DATABASE(32) = "INT_NP1 = " + CStr(INFO.INT_info.NP1)
    ReDim Preserve DATABASE(33)
    DATABASE(33) = "INT_T11 = " + CStr(INFO.INT_info.T11)
    ReDim Preserve DATABASE(34)
    DATABASE(34) = "INT_T21 = " + CStr(INFO.INT_info.T21)
    ReDim Preserve DATABASE(35)
    DATABASE(35) = "INT_CW2 = " + CStr(CDbl(INFO.INT_info.CW_profilo_2))
    ReDim Preserve DATABASE(36)
    DATABASE(36) = "INT_OFFSET2 = " + CStr(INFO.INT_info.offset_profilo_2)
    ReDim Preserve DATABASE(37)
    DATABASE(37) = "INT_FRESA2 = " + INFO.INT_info.Fprofilo_2
    ReDim Preserve DATABASE(38)
    DATABASE(38) = "INT_SOTTO2 = " + CStr(INFO.INT_info.sotto2)
    ReDim Preserve DATABASE(39)
    DATABASE(39) = "INT_NP2 = " + CStr(INFO.INT_info.NP2)
    ReDim Preserve DATABASE(40)
    DATABASE(40) = "INT_T12 = " + CStr(INFO.INT_info.T12)
    ReDim Preserve DATABASE(41)
    DATABASE(41) = "INT_T22 = " + CStr(INFO.INT_info.T22)
    '------------ SVUOTA ------------------------------------------'
    ReDim Preserve DATABASE(42)
    DATABASE(42) = "-------------- SVUOTA ------------------"
    ReDim Preserve DATABASE(43)
    DATABASE(43) = "SVUOTA_CW_PROFILO = " + CStr(CDbl(INFO.SVUOTA_info.CW_profilo))
    ReDim Preserve DATABASE(44)
    DATABASE(44) = "SVUOTA_FRESA_PROFILO = " + INFO.SVUOTA_info.Fprofilo
    ReDim Preserve DATABASE(45)
    DATABASE(45) = "SVUOTA_NP_PROFILO = " + CStr(INFO.SVUOTA_info.NP_Profilo)
    ReDim Preserve DATABASE(46)
    DATABASE(46) = "SVUOTA_T1P = " + CStr(INFO.SVUOTA_info.T1P)
    ReDim Preserve DATABASE(47)
    DATABASE(47) = "SVUOTA_T2P = " + CStr(INFO.SVUOTA_info.T2P)
    ReDim Preserve DATABASE(48)
    DATABASE(48) = "SVUOTA_OFFP = " + CStr(INFO.SVUOTA_info.OFFP)
    ReDim Preserve DATABASE(49)
    DATABASE(49) = "SVUOTA_CW_ENTRATA = " + CStr(CDbl(INFO.SVUOTA_info.CW_entrata))
    ReDim Preserve DATABASE(50)
    DATABASE(50) = "SVUOTA_FRESA_ENTRATA = " + INFO.SVUOTA_info.Fentrata
    ReDim Preserve DATABASE(51)
    DATABASE(51) = "SVUOTA_NP_ENTRATA = " + CStr(INFO.SVUOTA_info.NP_Entrata)
    ReDim Preserve DATABASE(52)
    DATABASE(52) = "SVUOTA_T1E = " + CStr(INFO.SVUOTA_info.T1E)
    ReDim Preserve DATABASE(53)
    DATABASE(53) = "SVUOTA_T2E = " + CStr(INFO.SVUOTA_info.T2E)
    ReDim Preserve DATABASE(54)
    DATABASE(54) = "SVUOTA_OFFE = " + CStr(INFO.SVUOTA_info.OFFE)
    ReDim Preserve DATABASE(55)
    DATABASE(55) = "SVUOTA_CW1 = " + CStr(CDbl(INFO.SVUOTA_info.CW_svuota_1))
    ReDim Preserve DATABASE(56)
    DATABASE(56) = "SVUOTA_FRESA1 = " + INFO.SVUOTA_info.Fsvuota_1
    ReDim Preserve DATABASE(57)
    DATABASE(57) = "SVUOTA_NP1 = " + CStr(INFO.SVUOTA_info.NP_svuota_1)
    ReDim Preserve DATABASE(58)
    DATABASE(58) = "SVUOTA_T1F1 = " + CStr(INFO.SVUOTA_info.T1F1)
    ReDim Preserve DATABASE(59)
    DATABASE(59) = "SVUOTA_T2F1 = " + CStr(INFO.SVUOTA_info.T2F1)
    ReDim Preserve DATABASE(60)
    DATABASE(60) = "SVUOTA_OFF1 = " + CStr(INFO.SVUOTA_info.OFF1)
    ReDim Preserve DATABASE(61)
    DATABASE(61) = "SVUOTA_CW2 = " + CStr(CDbl(INFO.SVUOTA_info.CW_svuota_2))
    ReDim Preserve DATABASE(62)
    DATABASE(62) = "SVUOTA_FRESA2 = " + INFO.SVUOTA_info.Fsvuota_2
    ReDim Preserve DATABASE(63)
    DATABASE(63) = "SVUOTA_NP2 = " + CStr(INFO.SVUOTA_info.NP_svuota_2)
    ReDim Preserve DATABASE(64)
    DATABASE(64) = "SVUOTA_T1F2 = " + CStr(INFO.SVUOTA_info.T1F2)
    ReDim Preserve DATABASE(65)
    DATABASE(65) = "SVUOTA_T2F2 = " + CStr(INFO.SVUOTA_info.T2F2)
    ReDim Preserve DATABASE(66)
    DATABASE(66) = "SVUOTA_OFF2 = " + CStr(INFO.SVUOTA_info.OFF2)
    ReDim Preserve DATABASE(67)
    DATABASE(67) = "SVUOTA_CW3 = " + CStr(CDbl(INFO.SVUOTA_info.CW_svuota_3))
    ReDim Preserve DATABASE(68)
    DATABASE(68) = "SVUOTA_FRESA3 = " + INFO.SVUOTA_info.Fsvuota_3
    ReDim Preserve DATABASE(69)
    DATABASE(69) = "SVUOTA_NP3 = " + CStr(INFO.SVUOTA_info.NP_svuota_3)
    ReDim Preserve DATABASE(70)
    DATABASE(70) = "SVUOTA_T1F3 = " + CStr(INFO.SVUOTA_info.T1F3)
    ReDim Preserve DATABASE(71)
    DATABASE(71) = "SVUOTA_T2F3 = " + CStr(INFO.SVUOTA_info.T2F3)
    ReDim Preserve DATABASE(72)
    DATABASE(72) = "SVUOTA_OFF3 = " + CStr(INFO.SVUOTA_info.OFF3)
    '------------- FORI ------------------------------------------'
    ReDim Preserve DATABASE(73)
    DATABASE(73) = "FORO_FRESA = " + INFO.FORO_info.Fforo
    ReDim Preserve DATABASE(74)
    DATABASE(74) = "FORO_PUNTA = " + INFO.FORO_info.Pforo
    
    '------------- LAMA -------------------------------------------'
    ReDim Preserve DATABASE(75)
    DATABASE(75) = "-------------- LAMA --------------------"
    ReDim Preserve DATABASE(76)
    DATABASE(76) = "SQUADRATURA_ONOFF = " + CStr(CDbl(INFO.LAMA_info.OnOff))
    ReDim Preserve DATABASE(77)
    DATABASE(77) = "SQUADRATURA_PRETAGLIO = " + CStr(CDbl(INFO.LAMA_info.Pretaglio))
    ReDim Preserve DATABASE(78)
    DATABASE(78) = "SQUADRATURA_OFF = " + CStr(INFO.LAMA_info.Offset)
    
    '----------- FEATURES -----------------------------------------'
    ReDim Preserve DATABASE(79)
    DATABASE(79) = "-------------- FEATURES ----------------"
    ReDim Preserve DATABASE(80)
    DATABASE(80) = "CORD_ERR = " + CStr(INFO.FEATURE_info.cordErr)
    ReDim Preserve DATABASE(81)
    DATABASE(81) = "CORD_R = " + CStr(INFO.FEATURE_info.cordRmax)
    ReDim Preserve DATABASE(82)
    DATABASE(82) = "LIN_ERR = " + CStr(INFO.FEATURE_info.linErr)
    ReDim Preserve DATABASE(83)
    DATABASE(83) = "FACET_ERR = " + CStr(INFO.FEATURE_info.facetErr)
    ReDim Preserve DATABASE(84)
    DATABASE(84) = "A_ERR = " + CStr(INFO.FEATURE_info.Aerr)
    '----------- SVASATURE ----------------------------------------'
    ReDim Preserve DATABASE(85)
    DATABASE(85) = "-------------- SVASATURE ---------------"
    ReDim Preserve DATABASE(86)
    DATABASE(86) = "SVASA_FRESA = " + INFO.SVASA_info.Fsvasa
    '------salvo i valori nel database--------------------'
    esporta MyDir + "\" + tipo, DATABASE()
End Function
'------- stampo matrice di stringhe su file  --------------------------------'
Public Function esporta(apri As String, B() As String)
    Dim Pout As Integer: Pout = FreeFile()
    On Error Resume Next
    Open apri For Output As #Pout
    If err.Number <> 0 Then
        MsgBox "Non posso scrivere " & apri & ": " & err.Description
        err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    For i = 0 To UBound(B)
        Print #Pout, B(i)
    Next
    Close #Pout
End Function
'------ ordino in base al più vicino non ottimo ma buono: SOLO FORI ------'
Public Function OrderToNearest(ByRef pts As Paths)
    Dim newPTS As Paths: Set newPTS = App.ActiveDrawing.CreatePathCollection
    Dim TOT As Integer: TOT = 1
    Dim C As Integer
    Dim NXT As Integer
    Dim Dmin As Integer: Dmin = vbNull
    ReDim used(1 To pts.Count) As Boolean
    Dim minX As Double: minX = vbEmpty
    Dim maxY As Double: maxY = vbEmpty
    Dim i As Integer
    Dim j As Integer
    Dim p As path
    '------------ cerco il punto in alto a sinistra vicino Oxyz -----------'
    For i = 1 To pts.Count
        used(i) = False
        If (pts(i).Elements(1).CenterXG < minX) Or (minX = Empty) Then
            minX = pts(i).Elements(1).CenterXG
        End If
    Next i
    For i = 1 To pts.Count
        If eq(pts(i).Elements(1).CenterXG, minX) And (pts(i).Elements(1).CenterYG > maxY Or maxY = Empty) Then
            maxY = pts(i).Elements(1).CenterYG
            C = i
        End If
    Next i
    NXT = C
    used(C) = True
    'aggiungo punto di partenza
    newPTS.Add pts(C).Copy
    '-------- ordino fori successivi su distanza assoluta dal prededente ---------'
    While TOT <= pts.Count
        Dmin = Empty
        For j = 1 To pts.Count
            If Not used(j) Then
                Dj = Abs(Sqr((pts(C).Elements(1).CenterXG - pts(j).Elements(1).CenterXG) ^ 2 + (pts(C).Elements(1).CenterYG - pts(j).Elements(1).CenterYG) ^ 2))
                If Dj < Dmin Or (Dmin = Empty) Then
                    Dmin = Dj
                    NXT = j
                End If
            End If
        Next j
        If Not used(NXT) Then
            newPTS.Add pts(NXT).Copy
            used(NXT) = True
            Dmin = vbEmpty
            C = NXT
        End If
        TOT = TOT + 1
    Wend
    For i = 1 To pts.Count
        pts(i).ReplaceElements newPTS(i)
    Next i
End Function
'----------- riordino gruppi operazioni per priorità ----'
Public Function riordinaTutto(ByRef drw As Drawing)
    Dim tmp As Integer
    Dim j As Integer: j = 1
    Dim op As Operation
    Dim sop As SubOperation
    '------ definisco LUT per priorità operazioni -------'
    Dim LUT(1, 10) As Variant
    LUT(0, 1) = "EST1"
    LUT(1, 1) = 1
    LUT(0, 2) = "EST2"
    LUT(1, 2) = 2
    LUT(0, 3) = "EST3"
    LUT(1, 3) = 3
    LUT(0, 4) = "SVe"
    LUT(1, 4) = 4
    LUT(0, 5) = "SVp"
    LUT(1, 5) = 5
    LUT(0, 6) = "SV1"
    LUT(1, 6) = 6
    LUT(0, 7) = "SV2"
    LUT(1, 7) = 7
    LUT(0, 8) = "SV3"
    LUT(1, 8) = 8
    LUT(0, 9) = "INT1"
    LUT(1, 9) = 9
    LUT(0, 10) = "INT2"
    LUT(1, 10) = 10
    '---- rinumero gruppi di operazioni su base priorità ---'
    For Each op In drw.Operations
        tmp = vbEmpty
        For Each sop In op.SubOperations
            For i = 0 To UBound(LUT, 2)
                If sop.GetMillData.Attribute("tipo") = LUT(0, i) Then
                    If tmp Then
                        tmp = Low(j, tmp, LUT(1, i))
                    Else
                        tmp = Low(j, LUT(1, i))
                    End If
                    Exit For
                End If
            Next i
        Next sop
        If tmp Then
            drw.Operations.Renumber op.Number, tmp, acamOpINSERT_IN_FRONT
            j = j + 1
        End If
    Next op
End Function
'------------- setto numero operazione open loop per raggruppare ---------'
Public Function setOpNum(ByRef bag As Object, key As String, Optional pos As Integer) As Integer
    If bag.exists(key) Then
        setOpNum = bag(key)
    Else
        setOpNum = bag.Count + 1
        bag(key) = setOpNum
    End If
End Function
