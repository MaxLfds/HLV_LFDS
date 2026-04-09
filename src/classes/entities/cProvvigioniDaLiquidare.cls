VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniDaLiquidare"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long

Private mDataPartenzaDal As Variant
Private mDataPartenzaAl As Variant
Private mDataLiquidazione As Variant

Private mImportoTotale As Currency
Private mImportoTotaleAcconti As Currency
Private mImportoNetto As Currency

Private mNumeroReport As String
Private mDataInvioReport As Variant

Private mNumeroFattura As String
Private mDataFattura As Variant
Private mImportoFattura As Currency
Private mDataPagamento As Variant

Private mStatoLiquidazione As String
Private mNote As String

Private mCountRighe As Long
Private mHasAcconti As Boolean
Private mIdFatturaProvvigioni As Long
'========================================================
' ID
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Nz(Value, 0): End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
Public Property Get HasFattura() As Boolean
 HasFattura = (Len(mNumeroFattura) > 0 Or Not IsNull(mDataFattura) Or mImportoFattura <> 0)
End Property
'========================================================
' DATA PARTENZA DAL
'========================================================
Public Property Get DataPartenzaDal() As Variant: DataPartenzaDal = mDataPartenzaDal: End Property
Public Property Let DataPartenzaDal(ByVal Value As Variant): mDataPartenzaDal = NormalizeDate(Value): End Property
'========================================================
' DATA PARTENZA AL
'========================================================
Public Property Get DataPartenzaAl() As Variant: DataPartenzaAl = mDataPartenzaAl: End Property
Public Property Let DataPartenzaAl(ByVal Value As Variant): mDataPartenzaAl = NormalizeDate(Value): End Property
'========================================================
' DATA LIQUIDAZIONE
'========================================================
Public Property Get DataLiquidazione() As Variant: DataLiquidazione = mDataLiquidazione: End Property
Public Property Let DataLiquidazione(ByVal Value As Variant): mDataLiquidazione = NormalizeDate(Value): End Property
'========================================================
' IMPORTO TOTALE
'========================================================
Public Property Get ImportoTotale() As Currency: ImportoTotale = mImportoTotale: End Property
Public Property Let ImportoTotale(ByVal Value As Currency): mImportoTotale = Nz(Value, 0): End Property
'========================================================
' IMPORTO TOTALE ACCONTI
'========================================================
Public Property Get ImportoTotaleAcconti() As Currency: ImportoTotaleAcconti = mImportoTotaleAcconti: End Property
Public Property Let ImportoTotaleAcconti(ByVal Value As Currency): mImportoTotaleAcconti = Nz(Value, 0): End Property
'========================================================
' IMPORTO NETTO
'========================================================
Public Property Get ImportoNetto() As Currency: ImportoNetto = mImportoNetto: End Property
Public Property Let ImportoNetto(ByVal Value As Currency): mImportoNetto = Nz(Value, 0): End Property
'========================================================
' NUMERO REPORT
'========================================================
Public Property Get NumeroReport() As String: NumeroReport = mNumeroReport: End Property
Public Property Let NumeroReport(ByVal Value As String): mNumeroReport = Trim$(Nz(Value, "")): End Property
'========================================================
' DATA INVIO REPORT
'========================================================
Public Property Get DataInvioReport() As Variant: DataInvioReport = mDataInvioReport: End Property
Public Property Let DataInvioReport(ByVal Value As Variant): mDataInvioReport = NormalizeDate(Value): End Property
'========================================================
' NUMERO FATTURA
'========================================================
Public Property Get NumeroFattura() As String: NumeroFattura = mNumeroFattura: End Property
Public Property Let NumeroFattura(ByVal Value As String): mNumeroFattura = Trim$(Nz(Value, "")): End Property
'========================================================
' DATA FATTURA
'========================================================
Public Property Get DataFattura() As Variant: DataFattura = mDataFattura: End Property
Public Property Let DataFattura(ByVal Value As Variant): mDataFattura = NormalizeDate(Value): End Property
'========================================================
' IMPORTO FATTURA
'========================================================
Public Property Get ImportoFattura() As Currency: ImportoFattura = mImportoFattura: End Property
Public Property Let ImportoFattura(ByVal Value As Currency): mImportoFattura = Nz(Value, 0): End Property
'========================================================
' DATA PAGAMENTO
'========================================================
Public Property Get DataPagamento() As Variant: DataPagamento = mDataPagamento: End Property
Public Property Let DataPagamento(ByVal Value As Variant): mDataPagamento = NormalizeDate(Value): End Property
'========================================================
' STATO LIQUIDAZIONE
'========================================================
Public Property Get StatoLiquidazione() As String: StatoLiquidazione = mStatoLiquidazione: End Property
Public Property Let StatoLiquidazione(ByVal Value As String): mStatoLiquidazione = Trim$(Nz(Value, "")): End Property
'========================================================
' NOTE
'========================================================
Public Property Get Note() As String: Note = mNote: End Property
Public Property Let Note(ByVal Value As String): mNote = Trim$(Nz(Value, "")): End Property
'========================================================
' COUNT RIGHE
'========================================================
Public Property Get CountRighe() As Long: CountRighe = mCountRighe: End Property
Public Property Let CountRighe(ByVal Value As Long): mCountRighe = Nz(Value, 0): End Property
'========================================================
' HAS ACCONTI
'========================================================
Public Property Get HasAcconti() As Boolean: HasAcconti = mHasAcconti: End Property
Public Property Let HasAcconti(ByVal Value As Boolean): mHasAcconti = Value: End Property
'========================================================
' ID FATTURA PROVVIGIONI
'========================================================
Public Property Get IdFatturaProvvigioni() As Long: IdFatturaProvvigioni = mIdFatturaProvvigioni: End Property
Public Property Let IdFatturaProvvigioni(ByVal Value As Long): mIdFatturaProvvigioni = Nz(Value, 0): End Property

'========================================================
' HELPERS
'========================================================
Private Function NormalizeDate(ByVal Value As Variant) As Variant
    If IsNull(Value) Or Nz(Value, vbNullString) = vbNullString Then
        NormalizeDate = Null
    Else
        NormalizeDate = CDate(Value)
    End If
End Function
