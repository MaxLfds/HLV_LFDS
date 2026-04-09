VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPartecipante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long
Private mIdIntestatario As Long
Private mCognome As String
Private mNome As String
Private mNomeCompleto As String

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

Public Property Get Cognome() As String: Cognome = mCognome: End Property
Public Property Let Cognome(ByVal Value As String)
 mCognome = UCase$(Trim$(Nz(Value, "")))
 NormalizzaNomeCompleto
End Property

Public Property Get Nome() As String: Nome = mNome: End Property
Public Property Let Nome(ByVal Value As String)
 mNome = UCase(Trim$(Value))
 NormalizzaNomeCompleto
End Property
Public Property Get NomeCompleto() As String: NomeCompleto = mNomeCompleto: End Property

'========================================================
' NORMALIZZAZIONE:
' CREA NOME COMPLETO
'========================================================
Private Sub NormalizzaNomeCompleto()
 If Len(mCognome) > 0 Or Len(mNome) > 0 Then
  mNomeCompleto = Trim$(mCognome & " " & mNome)
 End If
End Sub
