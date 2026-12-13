Option Explicit

Private Sub inizializzaFrese(ByRef cbox As ComboBox)
    With cbox
        .AddItem "ANTE-R10"
        .AddItem "ANTE-S10"
        .AddItem "CODA-15"
        .AddItem "CODA-GIM"
        .AddItem "DOPPIOR6"
        .AddItem "F-LAM150"
        .AddItem "F12SXNEG"
        .AddItem "FINIT-18"
        .AddItem "FINIT-20"
        .AddItem "FRE-12SX"
        .AddItem "FRE-16"
        .AddItem "FRE-16CO"
        .AddItem "FRE-16SX"
        .AddItem "FRE-18"
        .AddItem "FRE-3ALL"
        .AddItem "FRE-3NEG"
        .AddItem "FRE-3POS"
        .AddItem "FRE-4"
        .AddItem "FRE-5ALL"
        .AddItem "FRE-5NEG"
        .AddItem "FRE-6"
        .AddItem "FRE-6-SX"
        .AddItem "FRE-6LAS"
        .AddItem "FRE-8-DX"
        .AddItem "FRE-INC"
        .AddItem "FRE-INCA"
        .AddItem "FRE-INCI"
        .AddItem "FRE-R10"
        .AddItem "FRE-SAG"
        .AddItem "FRE-SGR"
        .AddItem "FRE-TR5"
        .AddItem "FRE-TR6"
        .AddItem "FRE-TR8"
        .AddItem "FRESGR12"
        .AddItem "G-R6.35"
        .AddItem "G-R9.5"
        .AddItem "GU-RA-R6"
        .AddItem "INCA-3"
        .AddItem "LAMA-160"
        .AddItem "R-12.7"
        .AddItem "R-6.35"
        .AddItem "SMUSSO45"
        .AddItem "SOFF-DX"
        .AddItem "SOFF-SX"
        .AddItem "SVUOTAM"
        .AddItem "FR45D38"
        .AddItem "F-8DXNEG"
        .AddItem "FR-12PND"
        .AddItem "FR-16PND"
    End With
End Sub


'------------ inizializzo form -----------------------------'
Private Sub UserForm_Activate()
    '-------- GENERALI --------------------------'
    Riordina.Value = LSS.Riordina
    '-------- ESTERNO ---------------------------'
    'passata1
    inizializzaFrese Esterno_Fresa1
    Esterno_Fresa1.Value = INFO.EST_info.Fprofilo_1
    Esterno_CW1.Value = INFO.EST_info.CW_profilo_1
    Esterno_Offset1.Value = str(INFO.EST_info.offset_profilo_1)
    Esterno_Sotto1.Value = INFO.EST_info.sotto1
    NP_Esterno1.Value = INFO.EST_info.NP1
    T1E1.Value = INFO.EST_info.T11
    T2E1.Value = INFO.EST_info.T21
    
    'passata2
    Esterno_Doppio.Value = INFO.EST_info.doppia
    inizializzaFrese Esterno_Fresa2
    Esterno_Fresa2.Value = INFO.EST_info.Fprofilo_2
    Esterno_CW2.Value = INFO.EST_info.CW_profilo_2
    Esterno_Offset2.Value = str(INFO.EST_info.offset_profilo_2)
    Esterno_Sotto2.Value = INFO.EST_info.sotto2
    NP_Esterno2.Value = INFO.EST_info.NP2
    T1E2.Value = INFO.EST_info.T12
    T2E2.Value = INFO.EST_info.T22
    
    'passata3
    Esterno_Triplo.Value = INFO.EST_info.tripla
    inizializzaFrese Esterno_Fresa3
    Esterno_Fresa3.Value = INFO.EST_info.Fprofilo_3
    Esterno_CW3.Value = INFO.EST_info.CW_profilo_3
    Esterno_Offset3.Value = str(INFO.EST_info.offset_profilo_3)
    Esterno_Sotto3.Value = INFO.EST_info.sotto3
    NP_Esterno3.Value = INFO.EST_info.NP3
    T1E3.Value = INFO.EST_info.T13
    T2E3.Value = INFO.EST_info.T23
    
    '-------- INTERNO ---------------------------
    'passata1
    inizializzaFrese Interno_Fresa1
    Interno_Fresa1.Value = INFO.INT_info.Fprofilo_1
    Interno_CW1.Value = INFO.INT_info.CW_profilo_1
    Interno_Offset1.Value = str(INFO.INT_info.offset_profilo_1)
    Interno_Sotto1.Value = INFO.INT_info.sotto1
    NP_Interno1.Value = str(INFO.INT_info.NP1)
    T1I1.Value = str(INFO.INT_info.T11)
    T2I1.Value = str(INFO.INT_info.T21)
    'passata2
    inizializzaFrese Interno_Fresa2
    Interno_Doppio.Value = INFO.INT_info.doppia
    Interno_Fresa2.Value = INFO.INT_info.Fprofilo_2
    Interno_CW2.Value = INFO.INT_info.CW_profilo_2
    Interno_Offset2.Value = str(INFO.INT_info.offset_profilo_2)
    Interno_Sotto2.Value = INFO.INT_info.sotto2
    NP_Interno2.Value = str(INFO.INT_info.NP2)
    T1I2.Value = str(INFO.INT_info.T12)
    T2I2.Value = str(INFO.INT_info.T22)
    '-------- SVUOTA ----------------------------
    inizializzaFrese Svuota_Profilo
    Svuota_Profilo.Value = INFO.SVUOTA_info.Fprofilo
    Svuota_CW_Profilo.Value = INFO.SVUOTA_info.CW_profilo
    NP_Profilo.Value = INFO.SVUOTA_info.NP_Profilo
    T1P.Value = INFO.SVUOTA_info.T1P
    T2P.Value = INFO.SVUOTA_info.T2P
    OFFP.Value = INFO.SVUOTA_info.OFFP
    inizializzaFrese Svuota_Entrata
    Svuota_Entrata.Value = INFO.SVUOTA_info.Fentrata
    Svuota_Entrata_CW.Value = INFO.SVUOTA_info.CW_entrata
    NP_Entrata.Value = INFO.SVUOTA_info.NP_Entrata
    T1E.Value = INFO.SVUOTA_info.T1E
    T2E.Value = INFO.SVUOTA_info.T2E
    OFFE.Value = INFO.SVUOTA_info.OFFE
    inizializzaFrese Svuota1
    Svuota1.Value = INFO.SVUOTA_info.Fsvuota_1
    Svuota1_CW.Value = INFO.SVUOTA_info.CW_svuota_1
    NP1.Value = INFO.SVUOTA_info.NP_svuota_1
    T1F1.Value = INFO.SVUOTA_info.T1F1
    T2F1.Value = INFO.SVUOTA_info.T2F1
    OFF1.Value = INFO.SVUOTA_info.OFF1
    inizializzaFrese Svuota2
    Svuota2.Value = INFO.SVUOTA_info.Fsvuota_2
    Svuota2_CW.Value = INFO.SVUOTA_info.CW_svuota_2
    NP2.Value = INFO.SVUOTA_info.NP_svuota_2
    T1F2.Value = INFO.SVUOTA_info.T1F2
    T2F2.Value = INFO.SVUOTA_info.T2F2
    OFF2.Value = INFO.SVUOTA_info.OFF2
    inizializzaFrese Svuota3
    Svuota3.Value = INFO.SVUOTA_info.Fsvuota_3
    Svuota3_CW.Value = INFO.SVUOTA_info.CW_svuota_3
    NP3.Value = INFO.SVUOTA_info.NP_svuota_3
    T1F3.Value = INFO.SVUOTA_info.T1F3
    T2F3.Value = INFO.SVUOTA_info.T2F3
    OFF3.Value = INFO.SVUOTA_info.OFF3
    '----------- FRESA --------------------------
    Squadra.Value = INFO.LAMA_info.OnOff
    Squadra_Pretaglio.Value = INFO.LAMA_info.Pretaglio
    Squadra_Offset.Value = INFO.LAMA_info.Offset
    '----------- FEATURES -----------------------
    Errore_Cordale.Value = INFO.FEATURE_info.cordErr
    Rmax.Value = INFO.FEATURE_info.cordRmax
    Errore_Linea.Value = INFO.FEATURE_info.linErr
    Errore_Facet.Value = INFO.FEATURE_info.facetErr
    Errore_Area.Value = INFO.FEATURE_info.Aerr
End Sub

'----------- features + operazioni ----------------------------'
Private Sub Vai_Click()
    doFEATURES = True
    doOPERAZIONI = True
    Me.Hide
End Sub
'----------- confermo estrazione features ------------------'
Private Sub Estrai_Features_Click()
    doFEATURES = True
    Me.Hide
End Sub
'---------- salvo impostazioni -----------------------------'
Private Sub Salva_Impostazioni_Click()
    setSettings LSS
    writeINFO LSS.MyDir + "/tecnologie", LSS.tipo, INFO
End Sub
'------------ seleziono laminato ---------------------------'
Private Sub LAMINATO_Click()
    LSS.tipo = "laminato"
    readINFO LSS.MyDir + "/tecnologie", "laminato", INFO
    LAMINATO.Value = True
    UserForm_Activate
End Sub
'------------ seleziono nobilitato -------------------------'
Private Sub NOBILITATO_Click()
    LSS.tipo = "nobilitato"
    readINFO LSS.MyDir + "/tecnologie", "nobilitato", INFO
    NOBILITATO.Value = True
    UserForm_Activate
End Sub
'------------ seleziono massello ---------------------------'
Private Sub MASSELLO_Click()
    LSS.tipo = "massello"
    readINFO LSS.MyDir + "/tecnologie", "massello", INFO
    MASSELLO.Value = True
    UserForm_Activate
End Sub
'---------------------- ESTERNO --------------------------------------------------'
'------ esterno fresa1 salvo valore se cambio a mano --------'
Private Sub Esterno_Fresa1_AfterUpdate()
    INFO.EST_info.Fprofilo_1 = Esterno_Fresa1.Value
End Sub
'--------- aggiorno offset esterno fresa 1 ---------------'
Private Sub Esterno_Offset1_AfterUpdate()
    INFO.EST_info.offset_profilo_1 = val(Replace(Esterno_Offset1.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub Esterno_CW1_AfterUpdate()
    INFO.EST_info.CW_profilo_1 = Esterno_CW1.Value
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub Esterno_Sotto1_Change()
    INFO.EST_info.sotto1 = val(Replace(Esterno_Sotto1.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub NP_Esterno1_AfterUpdate()
    INFO.EST_info.NP1 = NP_Esterno1.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T1E1_AfterUpdate()
    INFO.EST_info.T11 = T1E1.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T2E1_AfterUpdate()
    INFO.EST_info.T21 = T2E1.Value
End Sub
'---------- aggiorno esterno doppio ------------------------'
Private Sub Esterno_Doppio_AfterUpdate()
    INFO.EST_info.doppia = Esterno_Doppio.Value
End Sub
'------ esterno fresa2 salvo valore se cambio a mano -------'
Private Sub Esterno_Fresa2_AfterUpdate()
    INFO.EST_info.Fprofilo_2 = Esterno_Fresa2.Value
End Sub
'--------- aggiorno offset esterno fresa 2 ---------------'
Private Sub Esterno_Offset2_AfterUpdate()
    INFO.EST_info.offset_profilo_2 = val(Replace(Esterno_Offset2.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 2 ----------'
Private Sub Esterno_CW2_AfterUpdate()
    INFO.EST_info.CW_profilo_2 = Esterno_CW2.Value
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub Esterno_Sotto2_Change()
    INFO.EST_info.sotto2 = val(Replace(Esterno_Sotto2.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub NP_Esterno2_AfterUpdate()
    INFO.EST_info.NP2 = NP_Esterno2.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T1E2_AfterUpdate()
    INFO.EST_info.T12 = T1E2.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T2E2_AfterUpdate()
    INFO.EST_info.T22 = T2E2.Value
End Sub




'---------- aggiorno esterno doppio ------------------------'
Private Sub Esterno_Triplo_AfterUpdate()
    INFO.EST_info.tripla = Esterno_Triplo.Value
End Sub
'------ esterno fresa2 salvo valore se cambio a mano -------'
Private Sub Esterno_Fresa3_AfterUpdate()
    INFO.EST_info.Fprofilo_3 = Esterno_Fresa3.Value
End Sub
'--------- aggiorno offset esterno fresa 2 ---------------'
Private Sub Esterno_Offset3_AfterUpdate()
    INFO.EST_info.offset_profilo_3 = val(Replace(Esterno_Offset3.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 2 ----------'
Private Sub Esterno_CW3_AfterUpdate()
    INFO.EST_info.CW_profilo_3 = Esterno_CW3.Value
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub Esterno_Sotto3_Change()
    INFO.EST_info.sotto3 = val(Replace(Esterno_Sotto3.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub NP_Esterno3_AfterUpdate()
    INFO.EST_info.NP3 = NP_Esterno3.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T1E3_AfterUpdate()
    INFO.EST_info.T13 = T1E3.Value
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub T2E3_AfterUpdate()
    INFO.EST_info.T23 = T2E3.Value
End Sub





'---------------------- INTERNO --------------------------------------------------'
'------ esterno fresa1 salvo valore se cambio a mano --------'
Private Sub Interno_Fresa1_AfterUpdate()
    INFO.INT_info.Fprofilo_1 = Interno_Fresa1.Value
End Sub
'--------- aggiorno offset esterno fresa 1 ---------------'
Private Sub Interno_Offset1_AfterUpdate()
    INFO.INT_info.offset_profilo_1 = val(Replace(Interno_Offset1.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub Interno_CW1_AfterUpdate()
    INFO.INT_info.CW_profilo_1 = Interno_CW1.Value
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub Interno_Sotto1_AfterUpdate()
    INFO.INT_info.sotto1 = val(Replace(Interno_Sotto1.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub NP_Interno1_AfterUpdate()
    INFO.INT_info.NP1 = val(Replace(NP_Interno1.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub T1I1_AfterUpdate()
    INFO.INT_info.T11 = val(Replace(T1I1.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub T2I1_AfterUpdate()
    INFO.INT_info.T21 = val(Replace(T2I1.Value, ",", "."))
End Sub
'---------- aggiorno esterno doppio ------------------------'
Private Sub Interno_Doppio_AfterUpdate()
    INFO.INT_info.doppia = Interno_Doppio.Value
End Sub
'------ esterno fresa1 salvo valore se cambio a mano --------'
Private Sub Interno_Fresa2_AfterUpdate()
    INFO.INT_info.Fprofilo_2 = Interno_Fresa2.Value
End Sub
'--------- aggiorno offset esterno fresa 1 ---------------'
Private Sub Interno_Offset2_AfterUpdate()
    INFO.INT_info.offset_profilo_2 = val(Replace(Interno_Offset2.Value, ",", "."))
End Sub
'----------- aggiorno esterno clockwise profilo 1 ----------'
Private Sub Interno_CW2_AfterUpdate()
    INFO.INT_info.CW_profilo_2 = Interno_CW2.Value
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub Interno_Sotto2_AfterUpdate()
    INFO.INT_info.sotto2 = val(Replace(Interno_Sotto2.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub NP_Interno2_AfterUpdate()
    INFO.INT_info.NP2 = val(Replace(NP_Interno2.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub T1I2_AfterUpdate()
    INFO.INT_info.T12 = val(Replace(T1I2.Value, ",", "."))
End Sub
'--------------- quanto vado sotto lo Z max su esterno -----'
Private Sub T2I2_AfterUpdate()
    INFO.INT_info.T22 = val(Replace(T2I2.Value, ",", "."))
End Sub

'------------------- SVUOTAMENTO ---------------------------------------------------------------------'
'------ svuota profilo salvo valore se cambio a mano -------'
Private Sub Svuota_Profilo_AfterUpdate()
    INFO.SVUOTA_info.Fprofilo = Svuota_Profilo.Value
End Sub
'--------- svuotamento profilo CW -----------------------------'
Private Sub Svuota_CW_Profilo_AfterUpdate()
    INFO.SVUOTA_info.CW_profilo = Svuota_CW_Profilo.Value
End Sub
'------ svuota entrata salvo valore se cambio a mano -------'
Private Sub Svuota_Entrata_AfterUpdate()
    INFO.SVUOTA_info.Fentrata = Svuota_Entrata.Value
End Sub
'--------- svuotamento profilo CW -----------------------------'
Private Sub Svuota_Entrata_CW_AfterUpdate()
    INFO.SVUOTA_info.CW_entrata = Svuota_Entrata_CW.Value
End Sub
'--------- svuota1 salvo valore se cambio a mano --------------'
Private Sub Svuota1_AfterUpdate()
    INFO.SVUOTA_info.Fsvuota_1 = Svuota1.Value
End Sub
'--------- svuotamento profilo CW -----------------------------'
Private Sub Svuota1_CW_AfterUpdate()
    INFO.SVUOTA_info.CW_svuota_1 = Svuota1_CW.Value
End Sub
'--------- svuota2 salvo valore se cambio a mano --------------'
Private Sub Svuota2_AfterUpdate()
    INFO.SVUOTA_info.Fsvuota_2 = Svuota2.Value
End Sub
'--------- svuotamento profilo CW -----------------------------'
Private Sub Svuota2_CW_AfterUpdate()
    INFO.SVUOTA_info.CW_svuota_2 = Svuota2_CW.Value
End Sub
'--------- svuota3 salvo valore se cambio a mano --------------'
Private Sub Svuota3_AfterUpdate()
    INFO.SVUOTA_info.Fsvuota_3 = Svuota3.Value
End Sub
'--------- svuotamento profilo CW -----------------------------'
Private Sub Svuota3_CW_AfterUpdate()
    INFO.SVUOTA_info.CW_svuota_3 = Svuota3_CW.Value
End Sub
'-------------- FEATURES ---------------------------------------------------------------------------'
'----------- aggiorno errore area ---------------------------'
Private Sub Errore_Area_AfterUpdate()
    If Errore_Area.Value <> "" Then
        INFO.FEATURE_info.Aerr = CDbl(Replace(Errore_Area.Value, ".", ","))
    Else
        INFO.FEATURE_info.Aerr = Empty
    End If
End Sub
'----------- aggiorno errore cordale --------------------------'
Private Sub Errore_Cordale_AfterUpdate()
    If Errore_Cordale.Value <> "" Then
        INFO.FEATURE_info.cordErr = CDbl(Replace(Errore_Cordale.Value, ".", ","))
    Else
        INFO.FEATURE_info.cordErr = Empty
    End If
End Sub
'----------- aggiorno errore facets ---------------------------'
Private Sub Errore_Facet_AfterUpdate()
    If Errore_Facet.Value <> "" Then
        INFO.FEATURE_info.facetErr = CDbl(Replace(Errore_Facet.Value, ".", ","))
    Else
        INFO.FEATURE_info.facetErr = Empty
    End If
End Sub
'----------- aggiorno errore lineare --------------------------'
Private Sub Errore_Linea_AfterUpdate()
    If Errore_Linea.Value <> "" Then
        INFO.FEATURE_info.linErr = CDbl(Replace(Errore_Linea.Value, ".", ","))
    Else
        INFO.FEATURE_info.linErr = Empty
    End If
End Sub
'----------- aggiorno Rmax raccordo ---------------------------'
Private Sub Rmax_AfterUpdate()
    If Rmax.Value <> "" Then
        INFO.FEATURE_info.cordRmax = CDbl(Replace(Rmax.Value, ".", ","))
    Else
        INFO.FEATURE_info.cordRmax = Empty
    End If
End Sub
'------ aggiorno NP_Entrata ----------------------------------'
Private Sub NP_Entrata_AfterUpdate()
    If NP_Entrata.Value <> "" Then
        INFO.SVUOTA_info.NP_Entrata = CInt(Replace(NP_Entrata.Value, ".", ","))
    Else
        INFO.SVUOTA_info.NP_Entrata = Empty
    End If
End Sub
'------ aggiorno NP_Profilo ----------------------------------'
Private Sub NP_Profilo_AfterUpdate()
    If NP_Profilo.Value <> "" Then
        INFO.SVUOTA_info.NP_Profilo = CInt(Replace(NP_Profilo.Value, ".", ","))
    Else
        INFO.SVUOTA_info.NP_Profilo = Empty
    End If
End Sub
'------------ aggiorno NP_1 ----------------------------------'
Private Sub NP1_AfterUpdate()
    If NP1.Value <> "" Then
        INFO.SVUOTA_info.NP_svuota_1 = CInt(Replace(NP1.Value, ".", ","))
    Else
        INFO.SVUOTA_info.NP_svuota_1 = Empty
    End If
End Sub
'------------ aggiorno NP_2 ----------------------------------'
Private Sub NP2_AfterUpdate()
    If NP2.Value <> "" Then
        INFO.SVUOTA_info.NP_svuota_2 = CInt(Replace(NP2.Value, ".", ","))
    Else
        INFO.SVUOTA_info.NP_svuota_2 = Empty
    End If
End Sub
'------------ aggiorno NP_3 ----------------------------------'
Private Sub NP3_AfterUpdate()
    If NP3.Value <> "" Then
        INFO.SVUOTA_info.NP_svuota_3 = CInt(Replace(NP3.Value, ".", ","))
    Else
        INFO.SVUOTA_info.NP_svuota_3 = Empty
    End If
End Sub
'----------- T1P ---------------------------------------------'
Private Sub T1P_AfterUpdate()
    If T1P.Value <> "" Then
        INFO.SVUOTA_info.T1P = CDbl(Replace(T1P.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T1P = Empty
    End If
End Sub
'----------- T2P ---------------------------------------------'
Private Sub T2P_AfterUpdate()
    If T2P.Value <> "" Then
        INFO.SVUOTA_info.T2P = CDbl(Replace(T2P.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T2P = Empty
    End If
End Sub
'----------- T1E ---------------------------------------------'
Private Sub T1E_AfterUpdate()
    If T1E.Value <> "" Then
        INFO.SVUOTA_info.T1E = CDbl(Replace(T1E.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T1E = Empty
    End If
End Sub
'----------- T2E ---------------------------------------------'
Private Sub T2E_AfterUpdate()
    If T2E.Value <> "" Then
        INFO.SVUOTA_info.T2E = CDbl(Replace(T2E.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T2E = Empty
    End If
End Sub
'----------- T1F1 ---------------------------------------------'
Private Sub T1F1_AfterUpdate()
    If T1F1.Value <> "" Then
        INFO.SVUOTA_info.T1F1 = CDbl(Replace(T1F1.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T1F1 = Empty
    End If
End Sub
'----------- T2F1 ---------------------------------------------'
Private Sub T2F1_AfterUpdate()
    If T2F1.Value <> "" Then
        INFO.SVUOTA_info.T2F1 = CDbl(Replace(T2F1.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T2F1 = Empty
    End If
End Sub
'----------- T1F2 ---------------------------------------------'
Private Sub T1F2_AfterUpdate()
    If T1F2.Value <> "" Then
        INFO.SVUOTA_info.T1F2 = CDbl(Replace(T1F2.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T1F2 = Empty
    End If
End Sub
'----------- T2F2 ---------------------------------------------'
Private Sub T2F2_AfterUpdate()
    If T2F2.Value <> "" Then
        INFO.SVUOTA_info.T2F2 = CDbl(Replace(T2F2.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T2F2 = Empty
    End If
End Sub
'----------- T1F3 ---------------------------------------------'
Private Sub T1F3_AfterUpdate()
    If T1F3.Value <> "" Then
        INFO.SVUOTA_info.T1F3 = CDbl(Replace(T1F3.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T1F3 = Empty
    End If
End Sub
'----------- T2F3 ---------------------------------------------'
Private Sub T2F3_AfterUpdate()
    If T2F3.Value <> "" Then
        INFO.SVUOTA_info.T2F3 = CDbl(Replace(T2F3.Value, ".", ","))
    Else
        INFO.SVUOTA_info.T2F3 = Empty
    End If
End Sub
'----------- OFFP ---------------------------------------------'
Private Sub OFFP_AfterUpdate()
    If OFFP.Value <> "" Then
        INFO.SVUOTA_info.OFFP = CDbl(Replace(OFFP.Value, ".", ","))
    Else
        INFO.SVUOTA_info.OFFP = Empty
    End If
End Sub
'----------- OFFE ---------------------------------------------'
Private Sub OFFE_AfterUpdate()
    If OFFE.Value <> "" Then
        INFO.SVUOTA_info.OFFE = CDbl(Replace(OFFE.Value, ".", ","))
    Else
        INFO.SVUOTA_info.OFFE = Empty
    End If
End Sub
'----------- OFF1 ---------------------------------------------'
Private Sub OFF1_AfterUpdate()
    If OFF1.Value <> "" Then
        INFO.SVUOTA_info.OFF1 = CDbl(Replace(OFF1.Value, ".", ","))
    Else
        INFO.SVUOTA_info.OFF1 = Empty
    End If
End Sub
'----------- OFF2 ---------------------------------------------'
Private Sub OFF2_AfterUpdate()
    If OFF2.Value <> "" Then
        INFO.SVUOTA_info.OFF2 = CDbl(Replace(OFF2.Value, ".", ","))
    Else
        INFO.SVUOTA_info.OFF2 = Empty
    End If
End Sub
'----------- OFF3 ---------------------------------------------'
Private Sub OFF3_AfterUpdate()
    If OFF3.Value <> "" Then
        INFO.SVUOTA_info.OFF3 = CDbl(Replace(OFF3.Value, ".", ","))
    Else
        INFO.SVUOTA_info.OFF3 = Empty
    End If
End Sub
'------------ LAMA --------------------------------------------'
'--------------------------------------------------------------'
Private Sub Squadra_AfterUpdate()
    INFO.LAMA_info.OnOff = Squadra.Value
End Sub
'--------------------------------------------------------------'
Private Sub Squadra_Pretaglio_AfterUpdate()
    INFO.LAMA_info.Pretaglio = Squadra_Pretaglio.Value
End Sub
'--------------------------------------------------------------'
Private Sub Squadra_Offset_AfterUpdate()
    INFO.LAMA_info.Offset = CDbl(Replace(Squadra_Offset.Value, ".", ","))
End Sub
'------------ GENERALI ----------------------------------------'
Private Sub Riordina_AfterUpdate()
    LSS.Riordina = Riordina.Value
End Sub
