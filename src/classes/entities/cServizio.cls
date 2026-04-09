VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cServizio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long

Private mIdPratica As Long
Private mIdFornitore As Long
Private mIdTipoServizio As Long

Private mDescrizioneServizio As String
Private mDataInizio As Variant
Private mDataFine As Variant
Private mNoteServizio As String

Private mPrezzoAcquisto As Currency
Private mPercentualeRicaricoApplicata As Double
Private mPrezzoVendita As Currency
Private mMargine As Currency

Private mIdRegimeCommissionaleVenditore As Long
Private mPercentualeCommissioneVenditore As Double
Private mCommissioneVenditore As Currency
Private mCommissioneAzienda As Currency

Private mLiquidato As Boolean
Private mIdLiquidazioneDettaglio As Long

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
Public Property Get IdFornitore() As Long: IdFornitore = mIdFornitore: End Property
Public Property Let IdFornitore(ByVal Value As Long): mIdFornitore = Value: End Property
Public Property Get IdTipoServizio() As Long: IdTipoServizio = mIdTipoServizio: End Property
Public Property Let IdTipoServizio(ByVal Value As Long): mIdTipoServizio = Value: End Property

Public Property Get DescrizioneServizio() As String: DescrizioneServizio = mDescrizioneServizio: End Property
Public Property Let DescrizioneServizio(ByVal Value As String): mDescrizioneServizio = UCase(Trim$(Value)): End Property
Public Property Get DataInizio() As Variant: DataInizio = mDataInizio: End Property
Public Property Let DataInizio(ByVal Value As Variant): mDataInizio = Value: End Property
Public Property Get DataFine() As Variant: DataFine = mDataFine: End Property
Public Property Let DataFine(ByVal Value As Variant): mDataFine = Value: End Property
Public Property Get NoteServizio() As String: NoteServizio = mNoteServizio: End Property
Public Property Let NoteServizio(ByVal Value As String): mNoteServizio = UCase(Trim$(Value)): End Property

Public Property Get PrezzoAcquisto() As Currency: PrezzoAcquisto = mPrezzoAcquisto: End Property
Public Property Let PrezzoAcquisto(ByVal Value As Currency): mPrezzoAcquisto = Value: End Property
Public Property Get PercentualeRicaricoApplicata() As Double: PercentualeRicaricoApplicata = mPercentualeRicaricoApplicata: End Property
Public Property Let PercentualeRicaricoApplicata(ByVal Value As Double): mPercentualeRicaricoApplicata = Value: End Property
Public Property Get PrezzoVendita() As Currency: PrezzoVendita = mPrezzoVendita: End Property
Public Property Let PrezzoVendita(ByVal Value As Currency): mPrezzoVendita = Value: End Property
Public Property Get Margine() As Currency: Margine = mMargine: End Property
Public Property Let Margine(ByVal Value As Currency): mMargine = Value: End Property

Public Property Get IdRegimeCommissionaleVenditore() As Long: IdRegimeCommissionaleVenditore = mIdRegimeCommissionaleVenditore: End Property
Public Property Let IdRegimeCommissionaleVenditore(ByVal Value As Long): mIdRegimeCommissionaleVenditore = Value: End Property
Public Property Get PercentualeCommissioneVenditore() As Double: PercentualeCommissioneVenditore = mPercentualeCommissioneVenditore: End Property
Public Property Let PercentualeCommissioneVenditore(ByVal Value As Double): mPercentualeCommissioneVenditore = Value: End Property
Public Property Get CommissioneVenditore() As Currency: CommissioneVenditore = mCommissioneVenditore: End Property
Public Property Let CommissioneVenditore(ByVal Value As Currency): mCommissioneVenditore = Value: End Property
Public Property Get CommissioneAzienda() As Currency: CommissioneAzienda = mCommissioneAzienda: End Property
Public Property Let CommissioneAzienda(ByVal Value As Currency): mCommissioneAzienda = Value: End Property

Public Property Get Liquidato() As Boolean: Liquidato = mLiquidato: End Property
Public Property Let Liquidato(ByVal Value As Boolean): mLiquidato = Value: End Property
Public Property Get IdLiquidazioneDettaglio() As Long: IdLiquidazioneDettaglio = mIdLiquidazioneDettaglio: End Property
Public Property Let IdLiquidazioneDettaglio(ByVal Value As Long): mIdLiquidazioneDettaglio = Value: End Property
