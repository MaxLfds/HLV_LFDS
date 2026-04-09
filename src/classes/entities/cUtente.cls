VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cUtente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long
Private mCognome As String
Private mNome As String
Private mUserName As String
Private mPassword As String
Private mLivello As Long
Private mAttivo As Boolean

'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
'========================================================
' CAMPI
'========================================================
Public Property Get Cognome() As String: Cognome = mCognome: End Property
Public Property Let Cognome(ByVal Value As String): mCognome = UCase(Trim$(Value)): End Property

Public Property Get Nome() As String: Nome = mNome: End Property
Public Property Let Nome(ByVal Value As String): mNome = UCase(Trim$(Value)): End Property

Public Property Get userName() As String: userName = mUserName: End Property
Public Property Let userName(ByVal Value As String): mUserName = UCase(Trim$(Value)): End Property

Public Property Get password() As String: password = mPassword: End Property
Public Property Let password(ByVal Value As String): mPassword = Trim$(Nz(Value, "")): End Property

Public Property Get Livello() As Long: Livello = mLivello: End Property
Public Property Let Livello(ByVal Value As Long): mLivello = Value: End Property

Public Property Get Attivo() As Boolean: Attivo = mAttivo: End Property
Public Property Let Attivo(ByVal Value As Boolean): mAttivo = Value: End Property
