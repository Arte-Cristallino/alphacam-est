Option Explicit

'---------- impostazioni come variabili globali --------------------'
Public LSS As savedSettings
Public INFO As INFORMAZIONI
Public doFEATURES As Boolean
Public doOPERAZIONI As Boolean
Public CLEAN As Boolean
' avvisi per l'operatore raccolti durante l'assegnazione (per esempio svasature non lavorate)
Public AVVISI As String
'-----------------------------------------------------------'

Public Sub Run()
  '-----percorso cartella in StartUp (cambia) -----------------------'
  Dim MyDir As String: MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\EST"
  
  '--------------INIZIO PROGRAMMA------------------------------------'
  Dim drw As Drawing
  Set drw = App.ActiveDrawing
  '---------- controllo se ce un solido -----------------------------'
  If drw.SolidParts.Count = 0 Then
    MsgBox ("Inserisci un solido")
    Exit Sub
  End If
  '--------- controllo su geometrie residue -------------------------'
  If drw.Geometries.Count > 0 Then
    Pulisci.Show
    If CLEAN Then
        drw.Clear True, False, True, True, True, False, False, False
    Else
        MsgBox ("impossibile procedere con elementi residui")
        Exit Sub
    End If
  End If
  '----------- LEGGO DA DATABASE ------------------------------------'
  getSettings MyDir, LSS
  LSS.MyDir = MyDir
  readINFO MyDir + "/tecnologie", LSS.tipo, INFO
  On Error GoTo error_handler
  
  '--------- APRO FORM ----------------------------------------------'
  doFEATURES = False
  doOPERAZIONI = False
  If LSS.tipo = "laminato" Then
    impostazioni.LAMINATO.Value = True
  ElseIf LSS.tipo = "nobilitato" Then
    impostazioni.NOBILITATO.Value = True
  ElseIf LSS.tipo = "massello" Then
    impostazioni.MASSELLO.Value = True
  End If
  impostazioni.Vai.SetFocus
  impostazioni.Show
  On Error GoTo error_handler
  
  '----------- ESTRAZIONE FEATURES ----------------------------------'
  drw.ScreenUpdating = False
  Dim SOLID As SolidPart: Set SOLID = drw.SolidParts(1)
  AVVISI = ""
  'con piu' solidi EST lavora solo il primo: lo dico
  If drw.SolidParts.Count > 1 Then AVVISI = "il disegno ha " & drw.SolidParts.Count & " solidi: EST lavora solo il primo" & vbNewLine
  If doFEATURES Then
    features.getFeatures SOLID, drw, INFO.FEATURE_info
  End If
  On Error GoTo error_handler
  
  '------- ASSEGNAZIONE OPERAZIONI ----------------------------------'
  If doOPERAZIONI Then
    operazioni.assegna drw, SOLID, MyDir, INFO
  End If
  On Error GoTo error_handler
  GoTo fine
  
  '------- MESSAGGIO ERRORE -----------------------------------------'
error_handler:
  MsgBox ("errore, basta far casino!")
  
  '-------------------- FINE ----------------------------------------'
fine:
  drw.ScreenUpdating = True
  drw.Refresh
  If AVVISI <> "" Then MsgBox AVVISI, vbExclamation, "EST"

End Sub
