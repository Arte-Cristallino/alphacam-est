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
