' Riassunto del disegno dopo EST: geometrie (layer, forma, quote, centro), operazioni (utensile, tipo, fondo, cima)
' e lunghezza dei percorsi. Lo usa banco.ps1
Function Main()
    Dim drw As Drawing: Set drw = App.ActiveDrawing
    Dim g As Path, forma As String
    For Each g In drw.Geometries
        If g.Elements.Count = 1 And g.Elements(1).IsArc Then
            forma = "cerchio D" & Format(2 * g.Elements(1).Radius, "0.0")
        Else
            forma = g.Elements.Count & " el. " & Format(g.MaxXL - g.MinXL, "0.0") & "x" & Format(g.MaxYL - g.MinYL, "0.0")
        End If
        Dim e As Element, x0 As Double, x1 As Double, y0 As Double, y1 As Double
        x0 = 1E+30: x1 = -1E+30: y0 = 1E+30: y1 = -1E+30
        For Each e In g.Elements
            If e.StartXG < x0 Then x0 = e.StartXG
            If e.StartXG > x1 Then x1 = e.StartXG
            If e.StartYG < y0 Then y0 = e.StartYG
            If e.StartYG > y1 Then y1 = e.StartYG
            If e.IsArc Then
                If e.CenterXG - e.Radius < x0 Then x0 = e.CenterXG - e.Radius
                If e.CenterXG + e.Radius > x1 Then x1 = e.CenterXG + e.Radius
                If e.CenterYG - e.Radius < y0 Then y0 = e.CenterYG - e.Radius
                If e.CenterYG + e.Radius > y1 Then y1 = e.CenterYG + e.Radius
            End If
        Next e
        P "  geo", g.GetLayer.Name, forma, "Z", Format(g.Attribute("LicomUKDMBGeoZLevelTop"), "0.0"), ">", Format(g.Attribute("LicomUKDMBGeoZLevelBottom"), "0.0"), "centro", Format((x0 + x1) / 2, "0.0"), Format((y0 + y1) / 2, "0.0")
    Next g
    Dim o As Operation, s As SubOperation, md As MillData
    For Each o In drw.Operations
        For Each s In o.SubOperations
            Set md = s.GetMillData
            P "  op", o.Number, o.Tool.Name, md.Attribute("tipo"), "fondo", Format(md.FinalDepth, "0.0"), "foro", Format(md.BottomOfHole, "0.0"), "cima", Format(md.MaterialTop, "0.0"), "geometrie", s.Geometries.Count
        Next s
    Next o
    'lunghezza dei percorsi: in lavoro e in rapido (gli elementi non portano l'avanzamento, i minuti non si ricavano)
    Dim tp As Path, el As Element, lf As Double, lr As Double
    For Each tp In drw.ToolPaths
        For Each el In tp.Elements
            If el.IsRapid Then lr = lr + el.Length Else lf = lf + el.Length
        Next el
    Next tp
    P "  percorsi lavoro_mm", Format(lf, "0"), "rapidi_mm", Format(lr, "0")
End Function
