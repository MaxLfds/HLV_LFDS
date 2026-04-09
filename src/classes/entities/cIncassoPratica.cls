VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIncassoPratica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long
Private mIdPratica As Long
Private mDataIncasso As Variant
Private mImporto As Currency
Private mIdMetodoPagamento As Long
Private mIdVersamento As Long
Private mNote As String

'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property

'========================================================
' CAMPI
'========================================================
Public Property Get IdPratica() As Long: IdPratica = mIdPratica: End Property
Public Property Let IdPratica(ByVal Value As Long): mIdPratica = Value: End Property

Public Property Get DataIncasso() As Variant: DataIncasso = mDataIncasso: End Property
Public Property Let DataIncasso(ByVal Value As Variant): mDataIncasso = Value: End Property

Public Property Get Importo() As Currency: Importo = mImporto: End Property
Public Property Let Importo(ByVal Value As Currency): mImporto = Value: End Property

Public Property Get IdMetodoPagamento() As Long: IdMetodoPagamento = mIdMetodoPagamento: End Property
Public Property Let IdMetodoPagamento(ByVal Value As Long): mIdMetodoPagamento = Value: End Property

Public Property Get idVersamento() As Long: idVersamento = mIdVersamento: End Property
Public Property Let idVersamento(ByVal Value As Long): mIdVersamento = Value: End Property

Public Property Get Note() As String: Note = mNote: End Property
Public Property Let Note(ByVal Value As String): mNote = Trim$(Value): End Property

Public Property Get Versato() As Boolean
 Versato = (mIdVersamento > 0)
End Property
