VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_ProvvigioniDaLiquidare"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cProvvigioniDaLiquidareRepo
Private Nav As New cNavigationService
'========================================================
' TOTALE LISTBOX
'========================================================
Private Function SommaListBox(ByVal lst As Access.ListBox, ByVal indiceColonnaImporto As Long) As Currency
 On Error GoTo EH

 Dim i As Long
 Dim tot As Currency

 tot = 0

 With lst
  For i = 1 To .ListCount - 1
   tot = tot + Nz(.Column(indiceColonnaImporto, i), 0)
  Next i
 End With

 SommaListBox = tot
 Exit Function

EH:
 SommaListBox = 0
End Function
'========================================================
' AGGIORNA TOTALI
'========================================================
Private Sub AggiornaTotali()
 On Error GoTo EH
 Me.TotaleDaSelezionare_txt = SommaListBox(Me.CommissioniDaSelezionare_lst, 5)
 Me.TotaleSelezionate_txt = SommaListBox(Me.CommissioniSelezionate_lst, 4)
 Exit Sub
EH:
 Me.TotaleDaSelezionare_txt = 0
 Me.TotaleSelezionate_txt = 0
End Sub
'========================================================
' AGGIORNA LISTBOX
'========================================================
Private Sub RefreshListe()
 Me.CommissioniDaSelezionare_lst.RowSource = repo.SearchSql(Me.DataPartenzaDal_txt, Me.DataPartenzaAl_txt)
 Me.CommissioniDaSelezionare_lst.Requery
 Me.CommissioniSelezionate_lst.Requery
 AggiornaTotali
End Sub
'========================================================
' LISTBOX DA SELEZIONARE
'========================================================
Private Sub CommissioniDaSelezionare_lst_DblClick(Cancel As Integer)
 If Me.CommissioniDaSelezionare_lst.ListIndex = -1 Then Exit Sub
 repo.AddIfNotExists Me.CommissioniDaSelezionare_lst.Column(0)
 RefreshListe
End Sub
'========================================================
' LISTBOX SELEZIONATE
'========================================================
Private Sub CommissioniSelezionate_lst_DblClick(Cancel As Integer)
 If Me.CommissioniSelezionate_lst.ListIndex = -1 Then Exit Sub
 repo.UnselectByPraticaServizioId Me.CommissioniSelezionate_lst.Column(0)
 RefreshListe
End Sub
'========================================================
' AGGIUNGI TUTTE CMD
'========================================================
Private Sub AggiungiTutto_cmd_Click()
 Dim i As Long
 Dim idPs As Long

 With Me.CommissioniDaSelezionare_lst
  For i = 1 To .ListCount - 1
   idPs = Nz(.Column(0, i), 0)

   If idPs > 0 Then
    repo.AddIfNotExists idPs
   End If
  Next i
 End With

 RefreshListe

End Sub
'========================================================
' CREA LIQUI DAZIONE
'========================================================
Private Sub CreaLiquidazione_cmd_Click()
 On Error GoTo EH

 Dim res As cOpResult

 Set res = repo.CreateFromSelection(Me.DataPartenzaDal_txt, Me.DataPartenzaAl_txt, Nz(Me.TotaleSelezionate_txt, 0))

 If res.ok Then
  ui.ShowResult res
  Me.Disponibili_lst.Requery
  Me.Selezionate_lst.Requery
  AggiornaTotali
 End If

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'========================================================
' ELIMINA TUTTE CMD
'========================================================
Private Sub EliminaTutte_cmd_Click()
 repo.ClearAll
 RefreshListe
End Sub
'========================================================
' FORM LOAD
'========================================================
Private Sub Form_Load()
 repo.ClearAll
 Me.DataPartenzaAl_txt = Date
 RefreshListe
End Sub
'========================================================
' PULISCI FILTRI
'========================================================
Private Sub PulisciFiltri_cmd_Click()
 Me.DataPartenzaDal_txt = Null
 Me.DataPartenzaAl_txt = Null
 RefreshListe
End Sub
'========================================================
' CAMPI FILTRI
'========================================================
' date partenza
'========================================================
Private Sub DataPartenzaDal_txt_AfterUpdate()
 RefreshListe
End Sub
Private Sub DataPartenzaAl_txt_AfterUpdate()
 RefreshListe
End Sub
'========================================================
' RIPRENDI
'========================================================
Private Sub Riprendi_cmd_Click()
 Dim ID As Long
 ID = SelectedPraticaId()

 If ID = 0 Then
  ui.Show "Pratiche", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Pratica", Me.Name, CreaParametri(NMedit, NMidPratica, ID)
End Sub
'========================================================
' PRENDI ID SUB FORM
'========================================================
Private Function SelectedPraticaId() As Long
 SelectedPraticaId = Nz(Me.CommissioniDaSelezionare_lst.Column(1), 0)
End Function
'========================================================
' INIDETRO
'========================================================
Private Sub Indietro_cmd_Click()
 Nav.TornaIndietro (Me.Name)
End Sub
