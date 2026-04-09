VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPraticaTotali"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mTotAcquisto As Currency
Private mTotVendita As Currency
Private mTotMargine As Currency
Private mTotCommVend As Currency
Private mTotCommAz As Currency
Private mTotIncassi As Currency
Private mResiduo As Currency

Public Property Get TotAcquisto() As Currency: TotAcquisto = mTotAcquisto: End Property
Public Property Let TotAcquisto(ByVal Value As Currency): mTotAcquisto = Value: End Property

Public Property Get TotVendita() As Currency: TotVendita = mTotVendita: End Property
Public Property Let TotVendita(ByVal Value As Currency): mTotVendita = Value: End Property

Public Property Get TotMargine() As Currency: TotMargine = mTotMargine: End Property
Public Property Let TotMargine(ByVal Value As Currency): mTotMargine = Value: End Property

Public Property Get TotCommVend() As Currency: TotCommVend = mTotCommVend: End Property
Public Property Let TotCommVend(ByVal Value As Currency): mTotCommVend = Value: End Property

Public Property Get TotCommAz() As Currency: TotCommAz = mTotCommAz: End Property
Public Property Let TotCommAz(ByVal Value As Currency): mTotCommAz = Value: End Property

Public Property Get TotIncassi() As Currency: TotIncassi = mTotIncassi: End Property
Public Property Let TotIncassi(ByVal Value As Currency): mTotIncassi = Value: End Property

Public Property Get Residuo() As Currency: Residuo = mResiduo: End Property
Public Property Let Residuo(ByVal Value As Currency): mResiduo = Value: End Property
