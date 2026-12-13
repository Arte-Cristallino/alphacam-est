Option Explicit

#If VBA7 Then
    Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias _
    "RtlMoveMemory" (Destination As Any, Source As Any, _
    ByVal length As Long)
#Else
    Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias _
    "RtlMoveMemory" (Destination As Any, Source As Any, _
    ByVal length As Long)
#End If

Private Const VT_BY_REF = &H4000&


Public Sub Run()
  '-----percorso cartella in StartUp (cambia) -----------------------'
  Dim MyDir As String: MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\EST"
  
  '--------------INIZIO PROGRAMMA------------------------------------'
  Dim drw As Drawing
  Set drw = App.ActiveDrawing
  
  If drw.Geometries.Count > 0 Then
    MsgBox ("elimino geometrie presenti")
    drw.Geometries.Delete
  End If
  
  '----------- LEGGO DA DATABASE ------------------------------------'
  getSettings MyDir, LSS
  readINFO MyDir + "/tecnologie", LSS.tipo, INFO
  
  '----------- ESTRAZIONE FEATURES ----------------------------------'
  'drw.ScreenUpdating = False
  Dim SOLID As SolidPart: Set SOLID = drw.SolidParts(1)

  'features.getFeatures SOLID, drw, INFO.FEATURE_info
  
  '------- ASSEGNAZIONE OPERAZIONI ----------------------------------'
  'operazioni.assegna drw, SOLID, MyDir, INFO
  features.CopyFacetsToPolylines SOLID.facets(0.1)
  '------- MESSAGGIO ERRORE -----------------------------------------'
  
  drw.ScreenUpdating = True
  drw.Refresh

End Sub
