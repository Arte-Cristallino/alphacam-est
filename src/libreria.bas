'------------------- extractBetween --------------------------------------------------'
Public Function extractBetween(ByVal strMain As String, str1 As String, str2 As String, Optional reverse As Boolean) As String
    Dim i As Integer, j As Integer, Temp As Variant
    On Error GoTo errhandler:
    If reverse = True Then
        i = InStrRev(strMain, str1)
        j = InStrRev(strMain, str2)
        If Abs(j - i) < Len(str1) Then j = InStrRev(strMain, str2, i)
            If i = j Then
            j = InStrRev(strMain, str2, i - 1)
        End If
    Else
        i = InStr(1, strMain, str1)
        j = InStr(1, strMain, str2)
        If Abs(j - i) < Len(str1) Then j = InStr(i + Len(str1), strMain, str2)
        If i = j Then
            j = InStr(i + 1, strMain, str2)
        End If
    End If
    If i = 0 And j = 0 Then GoTo errhandler:
    If j = 0 Then j = Len(strMain) + Len(str2)
    If i = 0 Then i = Len(strMain) + Len(str1)
    If i > j And j <> 0 Then
        Temp = j
        j = i
        i = Temp
        Temp = str2
        str2 = str1
        str1 = Temp
    End If
    i = i + Len(str1)
    extractBetween = Mid(strMain, i, j - i)
    Exit Function
errhandler:
    MsgBox "errore"
    extractBetween = ""
    Exit Function
End Function
'------------------- extractAfter ----------------------------------------------------'
Public Function extractAfter(ByVal strMain As String, str As String) As String
    Dim i As Integer, j As Integer, Temp As Variant
    On Error GoTo errhandler:
    i = InStr(1, strMain, str)
    If i = 0 Then GoTo errhandler:
        i = i + Len(str) - 1
        extractAfter = Right(strMain, Len(strMain) - i)
        Exit Function
errhandler:
        extractAfter = ""
    Exit Function
End Function
'----------------------- str2dou -------------------------------------------------------'
Public Function num(ByVal x As Double) As String
    ' numero da scrivere in un messaggio: al decimo, senza zeri o separatore in coda
    num = CStr(Round(x, 1))
End Function
Public Function str2dou(ByVal num As String) As Double
    ' numero scritto con la virgola o con il punto, qualunque siano le impostazioni di Windows
    str2dou = Val(Replace(Trim$(num), ",", "."))
End Function
'-------------- pi ---------------------------------------------------------------------'
Public Function pi() As Double
    pi = 4 * Atn(1)
End Function
'------------- max in variant array -------------------------------'
Public Function Max(arr As Variant) As Variant
    Dim i As Long
    Max = arr(0)
    For i = 0 To UBound(arr)
        If arr(i) > Max Then Max = arr(i)
    Next
End Function
'------------ min in variant array ---------------------------------'
Public Function Min(arr As Variant) As Variant
    Dim i As Long
    Min = arr(0)
    For i = 0 To UBound(arr)
        If arr(i) < Min Then Min = arr(i)
    Next
End Function
'----------- Max tra parametri variabili -----------------------'
Public Function Up(ParamArray var() As Variant) As Variant
    Dim i As Long
    Up = var(LBound(var))
    For i = LBound(var) To UBound(var)
        If Up < var(i) Then
            Up = var(i)
        End If
    Next
End Function
'----------- Min tra parametri variabili -----------------------'
Public Function Low(ParamArray var() As Variant) As Variant
    Dim i As Long
    Low = var(LBound(var))
    For i = LBound(var) To UBound(var)
        If Low > var(i) Then
            Low = var(i)
        End If
    Next
End Function
'---------- aggiungo elemento a array -------------------------------'
Public Function newItem(ByRef arr As Variant, item As Variant)
    If Not IsInArray(arr, item) Then
        Dim index As Long
        On Error GoTo errorhandler
        GoTo isok
errorhandler:
        index = 0
        GoTo goon
isok:
        index = UBound(arr) + 1
goon:
        ReDim Preserve arr(index)
        arr(index) = item
    End If
End Function
'------- ugualianza con errrore (standard eps = 0.0001) ------------------'
Public Function eq(X1, X2 As Variant, Optional err As Double = 0.001) As Boolean
    eq = False
    If Abs(X1 - X2) <= err Then
        eq = True
    End If
End Function
'---------- quicksort array monodimensionale --------------------------'
Sub Quicksort(vArray As Variant, arrLbound As Long, arrUbound As Long)

    Dim pivotVal As Variant
    Dim vSwap    As Variant
    Dim tmpLow   As Long
    Dim tmpHi    As Long
     
    tmpLow = arrLbound
    tmpHi = arrUbound
    pivotVal = vArray((arrLbound + arrUbound) \ 2)
     
    While (tmpLow <= tmpHi)
       While (vArray(tmpLow) < pivotVal And tmpLow < arrUbound)
          tmpLow = tmpLow + 1
       Wend
      
       While (pivotVal < vArray(tmpHi) And tmpHi > arrLbound)
          tmpHi = tmpHi - 1
       Wend
     
       If (tmpLow <= tmpHi) Then
          vSwap = vArray(tmpLow)
          vArray(tmpLow) = vArray(tmpHi)
          vArray(tmpHi) = vSwap
          tmpLow = tmpLow + 1
          tmpHi = tmpHi - 1
       End If
    Wend
      If (arrLbound < tmpHi) Then Quicksort vArray, arrLbound, tmpHi
      If (tmpLow < arrUbound) Then Quicksort vArray, tmpLow, arrUbound
End Sub
'---------- check se valore in array 1D ---------------------------------'
Public Function IsInArray(arr As Variant, val As Variant, Optional err As Double = 0.01) As Boolean
    IsInArray = False
    On Error GoTo fine
    Dim i As Long
    For i = 0 To UBound(arr)
        If Abs(arr(i) - val) <= err Then
            IsInArray = True
            Exit Function
        End If
    Next
fine:
End Function
'---- cerchi spezzati (DXF/DWG che hanno un cerchio in due o piu' archi): gli archi dello stesso cerchio, sullo ----'
'     stesso layer, che insieme fanno il giro intero senza sovrapporsi diventano un cerchio solo. Lavorato, un
'     cerchio solo ha una sola entrata invece di una per pezzo. Solo geometrie sul piano base, e solo se il disegno
'     non ha ancora percorsi (non tocco geometrie gia' lavorate). Ritorna quanti cerchi ha rifatto.
Public Function unisciCerchi(ByRef drw As Drawing) As Long
    'centro e raggio uguali entro TOLL; fra un arco e il successivo al massimo BUCO (DXF arrotondati da altri CAD:
    'Alphacam all'importazione unisce solo fino a 0,01 mm, quello che resta aperto arriva qui)
    Const TOLL As Double = 0.05
    Const BUCO As Double = 0.1
    If drw.ToolPaths.Count > 0 Then Exit Function
    'gruppi: un elenco di pezzi per ogni cerchio (layer, centro e raggio confrontati con la tolleranza)
    Dim gruppi As New Collection, ng As Long, q As Long
    Dim gx() As Double, gy() As Double, gr() As Double, gl() As String
    Dim g As Path, e As Element, buono As Boolean, i As Long
    Dim cx As Double, cy As Double, r As Double
    For Each g In drw.Geometries
        buono = False
        If g.GetWorkPlane Is Nothing And g.Elements.Count > 0 Then
            If g.Elements(1).IsArc And Not (g.Elements.Count = 1 And g.Closed) Then
                cx = g.Elements(1).CenterXG: cy = g.Elements(1).CenterYG: r = g.Elements(1).Radius
                buono = True
                For Each e In g.Elements
                    If Not e.IsArc Then
                        buono = False
                    ElseIf Abs(e.CenterXG - cx) > TOLL Or Abs(e.CenterYG - cy) > TOLL Or Abs(e.Radius - r) > TOLL Then
                        buono = False
                    End If
                Next e
            End If
        End If
        If buono Then
            q = 0
            For i = 1 To ng
                If gl(i) = nomeLayer(g) And Abs(gx(i) - cx) <= TOLL And Abs(gy(i) - cy) <= TOLL And Abs(gr(i) - r) <= TOLL Then
                    q = i
                    Exit For
                End If
            Next i
            If q = 0 Then
                ng = ng + 1: q = ng
                ReDim Preserve gx(1 To ng), gy(1 To ng), gr(1 To ng), gl(1 To ng)
                gx(q) = cx: gy(q) = cy: gr(q) = r: gl(q) = nomeLayer(g)
                gruppi.Add New Collection
            End If
            gruppi(q).Add g
        End If
    Next g
    Dim pezzi As Collection, n As Long, j As Long, ok As Boolean
    Dim tollA As Double, tot As Double, t As Double, scarto As Double, nuovo As Path
    For q = 1 To ng
        Set pezzi = gruppi(q)
        Set e = pezzi(1).Elements(1)
        cx = e.CenterXG: cy = e.CenterYG: r = e.Radius
        n = 0
        For Each g In pezzi
            n = n + g.Elements.Count
        Next g
        'ogni arco e' un tratto di angolo percorso in senso antiorario: inizio e ampiezza (gradi)
        ReDim da(1 To n) As Double, amp(1 To n) As Double
        i = 0: tot = 0
        For Each g In pezzi
            For Each e In g.Elements
                i = i + 1
                If e.CW Then
                    da(i) = angoloDi(e.EndXG - cx, e.EndYG - cy)
                Else
                    da(i) = angoloDi(e.StartXG - cx, e.StartYG - cy)
                End If
                amp(i) = Abs(e.IncludedAngle)
                tot = tot + amp(i)
            Next e
        Next g
        'in ordine di inizio
        For i = 2 To n
            For j = i To 2 Step -1
                If da(j) >= da(j - 1) Then Exit For
                t = da(j): da(j) = da(j - 1): da(j - 1) = t
                t = amp(j): amp(j) = amp(j - 1): amp(j - 1) = t
            Next j
        Next i
        'giro intero e ogni tratto finisce dove comincia il successivo
        tollA = BUCO / r * 180 / pi
        ok = Abs(tot - 360) <= tollA * n
        For i = 1 To n
            If Not ok Then Exit For
            j = i + 1: If j > n Then j = 1
            scarto = da(i) + amp(i) - da(j)
            scarto = scarto - 360 * Int(scarto / 360 + 0.5)
            ok = Abs(scarto) <= tollA
        Next i
        If ok Then
            Set nuovo = drw.CreateCircle(2 * r, cx, cy)
            If Not pezzi(1).GetLayer Is Nothing Then nuovo.SetLayer pezzi(1).GetLayer
            nuovo.Color = pezzi(1).Color
            For Each g In pezzi
                g.Delete
            Next g
            unisciCerchi = unisciCerchi + 1
        End If
    Next q
End Function
'angolo in gradi da 0 a 360 del vettore (x, y)
Private Function angoloDi(ByVal x As Double, ByVal y As Double) As Double
    If Abs(x) < 0.000000001 Then
        angoloDi = IIf(y >= 0, 90, 270)
    Else
        angoloDi = Atn(y / x) * 180 / pi
        If x < 0 Then angoloDi = angoloDi + 180
        If angoloDi < 0 Then angoloDi = angoloDi + 360
    End If
End Function
Private Function nomeLayer(ByRef g As Path) As String
    If Not g.GetLayer Is Nothing Then nomeLayer = g.GetLayer.Name
End Function
