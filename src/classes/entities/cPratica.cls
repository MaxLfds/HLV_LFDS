VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPratica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long

Private mIdIntestatario As Long
Private mNumeroPreventivo As String
Private mNumeroPratica As String
Private mDataPartenza As Variant
Private mDestinazione As String
Private mTotalePratica As Currency
Private mCommissioniHlv As Currency
Private mCommissioniLfds As Currency
Private mDolphin As String
Private mPreventivo As Boolean
Private mNotePratica As String

Private mApertaDaUtente As String
Private mCompletata As Boolean
'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
'========================================================
' CAMPI
'========================================================
Public Property Get idIntestatario() As Long: idIntestatario = mIdIntestatario: End Property
Public Property Let idIntestatario(ByVal Value As Long): mIdIntestatario = Value: End Property

Public Property Get NumeroPreventivo() As String: NumeroPreventivo = mNumeroPreventivo: End Property
Public Property Let NumeroPreventivo(ByVal Value As String): mNumeroPreventivo = Value: End Property

Public Property Get NumeroPratica() As String: NumeroPratica = mNumeroPratica: End Property
Public Property Let NumeroPratica(ByVal Value As String): mNumeroPratica = Value: End Property

Public Property Get DataPartenza() As Variant: DataPartenza = mDataPartenza: End Property
Public Property Let DataPartenza(ByVal Value As Variant): mDataPartenza = Value: End Property

Public Property Get Destinazione() As String: Destinazione = mDestinazione: End Property
Public Property Let Destinazione(ByVal Value As String)
 mDestinazione = UCase$(Trim$(Nz(Value, "")))
End Property

Public Property Get TotalePratica() As Currency: TotalePratica = mTotalePratica: End Property
Public Property Let TotalePratica(ByVal Value As Currency): mTotalePratica = Value: End Property

Public Property Get CommissioniHlv() As Currency: CommissioniHlv = mCommissioniHlv: End Property
Public Property Let CommissioniHlv(ByVal Value As Currency): mCommissioniHlv = Value: End Property

Public Property Get CommissioniLfds() As Currency: CommissioniLfds = mCommissioniLfds: End Property
Public Property Let CommissioniLfds(ByVal Value As Currency): mCommissioniLfds = Value: End Property

Public Property Get Dolphin() As String: Dolphin = mDolphin: End Property
Public Property Let Dolphin(ByVal Value As String)
 mDolphin = UCase$(Trim$(Nz(Value, "")))
End Property

Public Property Get Preventivo() As Boolean: Preventivo = mPreventivo: End Property
Public Property Let Preventivo(ByVal Value As Boolean): mPreventivo = Value: End Property

Public Property Get NotePratica() As String: NotePratica = mNotePratica: End Property
Public Property Let NotePratica(ByVal Value As String): mNotePratica = Trim$(Nz(Value, "")): End Property

Public Property Get ApertaDaUtente() As String: ApertaDaUtente = mApertaDaUtente: End Property
Public Property Let ApertaDaUtente(ByVal Value As String): mApertaDaUtente = Value: End Property

Public Property Get Completata() As Boolean: Completata = mCompletata: End Property
Public Property Let Completata(ByVal Value As Boolean): mCompletata = Value: End Property
