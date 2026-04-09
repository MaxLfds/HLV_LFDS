VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cVersamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mID As Long

Private mDataVersamento As Variant
Private mTotaleSelezionati As Currency
Private mImportoVersato As Currency
Private mDifferenzaFondoCassa As Currency
Private mFondoCassaProgressivo As Currency
Private mContabilizzato As Boolean
Private mNoteVersamento As String

Private mApertaDaUtente As String
'========================================================
' ID / Stato
'========================================================
Public Property Get ID() As Long: ID = mID: End Property
Public Property Let ID(ByVal Value As Long): mID = Value: End Property
Public Property Get IsNew() As Boolean: IsNew = (mID = 0): End Property
'========================================================
' CAMPI
'========================================================
Public Property Get DataVersamento() As Variant: DataVersamento = mDataVersamento: End Property
Public Property Let DataVersamento(ByVal Value As Variant): mDataVersamento = Value: End Property
Public Property Get TotaleSelezionati() As Currency: TotaleSelezionati = mTotaleSelezionati: End Property
Public Property Let TotaleSelezionati(ByVal Value As Currency): mTotaleSelezionati = Value: End Property
Public Property Get ImportoVersato() As Currency: ImportoVersato = mImportoVersato: End Property
Public Property Let ImportoVersato(ByVal Value As Currency): mImportoVersato = Value: End Property
Public Property Get DifferenzaFondoCassa() As Currency: DifferenzaFondoCassa = mDifferenzaFondoCassa: End Property
Public Property Let DifferenzaFondoCassa(ByVal Value As Currency): mDifferenzaFondoCassa = Value: End Property
Public Property Get FondoCassaProgressivo() As Currency: FondoCassaProgressivo = mFondoCassaProgressivo: End Property
Public Property Let FondoCassaProgressivo(ByVal Value As Currency): mFondoCassaProgressivo = Value: End Property
Public Property Get Contabilizzato() As Boolean: Contabilizzato = mContabilizzato: End Property
Public Property Let Contabilizzato(ByVal Value As Boolean): mContabilizzato = Value: End Property
Public Property Get NoteVersamento() As String: NoteVersamento = mNoteVersamento: End Property
Public Property Let NoteVersamento(ByVal Value As String): mNoteVersamento = Trim$(Nz(Value, "")): End Property
Public Property Get ApertaDaUtente() As String: ApertaDaUtente = mApertaDaUtente: End Property
Public Property Let ApertaDaUtente(ByVal Value As String): mApertaDaUtente = Value: End Property
