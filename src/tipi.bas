'------------- informazioni svuotamento ----------------------'
Public Type infoSVUOTA
    CW_profilo As Boolean
    Fprofilo As String
    NP_Profilo As Integer
    CW_entrata As Boolean
    Fentrata As String
    NP_Entrata As Integer
    CW_svuota_1 As Boolean
    Fsvuota_1 As String
    NP_svuota_1 As Integer
    CW_svuota_2 As Boolean
    Fsvuota_2 As String
    NP_svuota_2 As Integer
    CW_svuota_3 As Boolean
    Fsvuota_3 As String
    NP_svuota_3 As Integer
    F2S As Boolean
    T1P As Double
    T2P As Double
    T1E As Double
    T2E As Double
    T1F1 As Double
    T2F1 As Double
    T1F2 As Double
    T2F2 As Double
    T1F3 As Double
    T2F3 As Double
    OFFP As Double
    OFFE As Double
    OFF1 As Double
    OFF2 As Double
    OFF3 As Double
End Type

'---------- informazioni per esterno ---------------------'
Public Type infoESTERNO
    doppia As Boolean
    CW_profilo_1 As Boolean
    offset_profilo_1 As Double
    Fprofilo_1 As String
    sotto1 As Double
    NP1 As Integer
    T11 As Double
    T21 As Integer
    CW_profilo_2 As Boolean
    offset_profilo_2 As Double
    Fprofilo_2 As String
    sotto2 As Double
    NP2 As Integer
    T12 As Double
    T22 As Integer
    
    tripla As Boolean
    CW_profilo_3 As Boolean
    offset_profilo_3 As Double
    Fprofilo_3 As String
    sotto3 As Double
    NP3 As Integer
    T13 As Double
    T23 As Integer
End Type

'---------- informazioni per interno ---------------------'
Public Type infoINTERNO
    doppia As Boolean
    CW_profilo_1 As Boolean
    offset_profilo_1 As Double
    Fprofilo_1 As String
    sotto1 As Double
    NP1 As Integer
    T11 As Double
    T21 As Double
    CW_profilo_2 As Boolean
    offset_profilo_2 As Double
    Fprofilo_2 As String
    sotto2 As Double
    NP2 As Integer
    T12 As Double
    T22 As Double
End Type

'---------------- informazioni fori --------------------------'
Public Type infoFORO
    Fforo As String
    Pforo As String
End Type

'---------------- informazioni fori --------------------------'
Public Type infoLAMA
    OnOff As Boolean
    Offset As Double
    Pretaglio As Boolean
End Type

'---------------- informazioni svasature --------------------------'
Public Type infoSVASA
    Fsvasa As String   'fresa a punta (V) per le svasature; vuoto = non lavorarle, solo avviso
End Type
'---------------- informazioni features --------------------------'
Public Type infoFEATURES
    cordErr As Double
    cordRmax As Double
    linErr As Double
    facetErr As Double
    Aerr As Double
End Type

'---------------- informazioni totali ------------------------'
Public Type INFORMAZIONI
    EST_info As infoESTERNO
    INT_info As infoINTERNO
    SVUOTA_info As infoSVUOTA
    FORO_info As infoFORO
    LAMA_info As infoLAMA
    FEATURE_info As infoFEATURES
    SVASA_info As infoSVASA
End Type

'----------------- impostazioni generali ---------------------'
Public Type savedSettings
    MyDir As String
    tipo As String
    Riordina As Boolean
End Type
