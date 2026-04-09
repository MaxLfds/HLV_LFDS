VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIntestatario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long

Private mDenominazione As String
Private mCognome As String
Private mNome As String

Private mVia As String
Private mCap As String
Private mLocalita As String
Private mProvincia As String
Private mCodiceFiscale_PartitaIva As String

Private mPrivato As Boolean
'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
'========================================================
' CAMPI
'========================================================
Public Property Get Privato() As Boolean: Privato = mPrivato: End Property
Public Property Let Privato(ByVal Value As Boolean)
 mPrivato = Value
 NormalizzaDenominazione
End Property

Public Property Get Denominazione() As String: Denominazione = mDenominazione: End Property
Public Property Let Denominazione(ByVal Value As String)
 mDenominazione = UCase$(Trim$(Nz(Value, "")))
 NormalizzaDenominazione
End Property

Public Property Get Cognome() As String: Cognome = mCognome: End Property
Public Property Let Cognome(ByVal Value As String)
 mCognome = UCase$(Trim$(Nz(Value, "")))
 NormalizzaDenominazione
End Property

Public Property Get Nome() As String: Nome = mNome: End Property
Public Property Let Nome(ByVal Value As String)
 mNome = UCase$(Trim$(Nz(Value, "")))
 NormalizzaDenominazione
End Property

Public Property Get Via() As String: Via = mVia: End Property
Public Property Let Via(ByVal Value As String): mVia = UCase$(Trim$(Nz(Value, ""))): End Property
Public Property Get Cap() As String: Cap = mCap: End Property
Public Property Let Cap(ByVal Value As String): mCap = UCase$(Trim$(Nz(Value, ""))): End Property
Public Property Get Localita() As String: Localita = mLocalita: End Property
Public Property Let Localita(ByVal Value As String): mLocalita = UCase$(Trim$(Nz(Value, ""))): End Property
Public Property Get Provincia() As String: Provincia = mProvincia: End Property
Public Property Let Provincia(ByVal Value As String): mProvincia = UCase$(Trim$(Nz(Value, ""))): End Property
Public Property Get CodiceFiscale_PartitaIva() As String: CodiceFiscale_PartitaIva = mCodiceFiscale_PartitaIva: End Property
Public Property Let CodiceFiscale_PartitaIva(ByVal Value As String): mCodiceFiscale_PartitaIva = UCase$(Trim$(Nz(Value, ""))): End Property
'========================================================
' NORMALIZZAZIONE:
' SE PRIVATO CREA DENOMINAZIONE DA COGNOME E NOME
'========================================================
Private Sub NormalizzaDenominazione()
 If mPrivato Then
  If Len(mCognome) > 0 Or Len(mNome) > 0 Then
   mDenominazione = Trim$(mCognome & " " & mNome)
  End If
 End If
End Sub
