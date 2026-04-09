VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRegimeCommissioneVenditore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long
Private mCodice As String
Private mDescrizione As String
Private mPercentualeVenditore As Double
Private mManuale As Boolean

'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property

'========================================================
' CAMPI
'========================================================
Public Property Get codice() As String: codice = mCodice: End Property
Public Property Let codice(ByVal Value As String): mCodice = UCase(Trim$(Value)): End Property

Public Property Get Descrizione() As String: Descrizione = mDescrizione: End Property
Public Property Let Descrizione(ByVal Value As String): mDescrizione = UCase(Trim$(Value)): End Property

Public Property Get PercentualeVenditore() As Double: PercentualeVenditore = mPercentualeVenditore: End Property
Public Property Let PercentualeVenditore(ByVal Value As Double): mPercentualeVenditore = Value: End Property

Public Property Get Manuale() As Boolean: Manuale = mManuale: End Property
Public Property Let Manuale(ByVal Value As Boolean): mManuale = Value: End Property
