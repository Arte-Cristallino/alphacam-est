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
'--------------------- num2str (cos cifre fisse dopo virgola) -------------------------'
Public Function num2str(num As Double, dec As Integer) As String
    num2str = Replace(CStr(Round(num, dec)), ",", ".")
    Dim tmp As Integer: tmp = Len(Split(num2str & ".", ".")(1))
    While tmp < dec
        If tmp = 0 Then
            num2str = num2str + ".0"
        Else
            num2str = num2str + "0"
        End If
        tmp = tmp + 1
    Wend
End Function
'----------------------- str2dou -------------------------------------------------------'
Public Function str2dou(num As String) As Double
    str2dou = CDbl(Replace(num, ".", ","))
End Function
'----------------------- str2int -------------------------------------------------------'
Public Function str2int(num As String) As Integer
    str2int = CInt(Replace(num, ".", ","))
End Function
'--------------- isnum(check se numero e sostituisce virgola) --------------------------'
Public Function isnum(X As String) As Boolean
    isnum = IsNumeric(Replace(X, ",", "."))
End Function
'--------- acos() ----------------------------------------------------------------------'
Public Function acos(X As Double) As Double
    If X > 1 Or X < -1 Then
        MsgBox "errore angolo"
    ElseIf X = 1 Then
        acos = 0
    ElseIf X = -1 Then
        acos = 4 * Atn(1)
    Else
        acos = Atn(-X / Sqr(-X * X + 1)) + 2 * Atn(1)
    End If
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
'---- trasposta: [j,i] --> [i,j] ------------------------------------'
Private Function transpose(tmp() As Variant) As Variant()
    ReDim tmpT(UBound(tmp, 2), UBound(tmp, 1))
    Dim i, j As Long
    For i = 0 To UBound(tmp, 2)
        For j = 0 To UBound(tmp, 1)
            tmpT(i, j) = tmp(j, i)
        Next
    Next
    transpose = tmpT
End Function
'---------- funzione per unificare punti ------------------------------'
Public Function unique(points() As Variant) As Variant()
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim i As Long
    'creo dict conchiavi unite da ";"
    For i = LBound(points, 2) To UBound(points, 2)
        dict(points(0, i) & "_" & points(1, i) & "_" & points(2, i) & "_" & points(3, i) & "_" & points(4, i) & "_" & points(5, i)) = i
    Next
    'riporto da dict a array
    ReDim tmp(5, 0) As Variant
    Dim curr() As String
    Dim key As Variant
    i = 0
    For Each key In dict.Keys()
        ReDim Preserve tmp(5, i)
        curr = Split(key, "_")
        tmp(0, i) = CDbl(curr(0))
        tmp(1, i) = CDbl(curr(1))
        tmp(2, i) = CDbl(curr(2))
        tmp(3, i) = CDbl(curr(3))
        tmp(4, i) = CDbl(curr(4))
        tmp(5, i) = CDbl(curr(5))
        i = i + 1
    Next key
    unique = tmp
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
'---------- quick sort di array multidimensionale -------------------------'
Public Sub QuickSortArray(ByRef SortArray As Variant, Optional lngMin As Long = -1, Optional lngMax As Long = -1, Optional lngColumn As Long = 0)
    On Error Resume Next
    Dim i As Long
    Dim j As Long
    Dim varMid As Variant
    Dim arrRowTemp As Variant
    Dim lngColTemp As Long

    If IsEmpty(SortArray) Then
        Exit Sub
    End If
    If InStr(TypeName(SortArray), "()") < 1 Then
        Exit Sub
    End If
    If lngMin = -1 Then
        lngMin = LBound(SortArray, 1)
    End If
    If lngMax = -1 Then
        lngMax = UBound(SortArray, 1)
    End If
    If lngMin >= lngMax Then
        Exit Sub
    End If

    i = lngMin
    j = lngMax

    varMid = Empty
    varMid = SortArray((lngMin + lngMax) \ 2, lngColumn)

    If IsObject(varMid) Then
        i = lngMax
        j = lngMin
    ElseIf IsEmpty(varMid) Then
        i = lngMax
        j = lngMin
    ElseIf IsNull(varMid) Then
        i = lngMax
        j = lngMin
    ElseIf varMid = "" Then
        i = lngMax
        j = lngMin
    ElseIf VarType(varMid) = vbError Then
        i = lngMax
        j = lngMin
    ElseIf VarType(varMid) > 17 Then
        i = lngMax
        j = lngMin
    End If

    While i <= j
        While SortArray(i, lngColumn) < varMid And i < lngMax
            i = i + 1
        Wend
        While varMid < SortArray(j, lngColumn) And j > lngMin
            j = j - 1
        Wend

        If i <= j Then
            ReDim arrRowTemp(LBound(SortArray, 2) To UBound(SortArray, 2))
            For lngColTemp = LBound(SortArray, 2) To UBound(SortArray, 2)
                arrRowTemp(lngColTemp) = SortArray(i, lngColTemp)
                SortArray(i, lngColTemp) = SortArray(j, lngColTemp)
                SortArray(j, lngColTemp) = arrRowTemp(lngColTemp)
            Next lngColTemp
            Erase arrRowTemp

            i = i + 1
            j = j - 1
        End If
    Wend
    If (lngMin < j) Then Call QuickSortArray(SortArray, lngMin, j, lngColumn)
    If (i < lngMax) Then Call QuickSortArray(SortArray, i, lngMax, lngColumn)
End Sub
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
'------- estraggo colonna da matrice --------------------------------'
Public Function getDim(facet As Variant, col As Long) As Variant()
    ReDim sel((UBound(facet) + 1) / 3 - 1)
    Dim i As Long
    For i = 0 To ((UBound(facet, 1) + 1) / 3 - 1)
        sel(i) = facet(3 * i + col)
    Next
    getDim = sel
End Function
