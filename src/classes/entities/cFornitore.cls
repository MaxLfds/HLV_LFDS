VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cFornitore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long
Private mDenominazione As String
Private mDefaultCommission As Currency

'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
'========================================================
' CAMPI
'========================================================
Public Property Get Denominazione() As String: Denominazione = mDenominazione: End Property
Public Property Let Denominazione(ByVal Value As String): mDenominazione = UCase(Trim$(Value)): End Property

Public Property Get DefaultCommission() As Currency: DefaultCommission = mDefaultCommission: End Property
Public Property Let DefaultCommission(ByVal Value As Currency): mDefaultCommission = Value: End Property
