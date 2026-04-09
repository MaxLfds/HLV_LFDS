VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Versamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private v As New cVersamento
Private repo As New cVersamentiRepo
Private repoTemp As New cVersamentiDettaglioTempRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Private mLoading As Boolean
Private mReadOnly As Boolean

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdVersamento_txt, 0) > 0)
End Property

Public Property Get IsNewMode() As Boolean
 IsNewMode = Not Me.IsEditMode
End Property

Private Sub Form_Load()
 On Error GoTo EH

 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 mLoading = True
 mReadOnly = False

 Select Case modo
  Case "new"
   InitNew

  Case "edit"
   Dim versamentoId As Long
   versamentoId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMIdVersamento)))
   LoadVersamento versamentoId

  Case Else
   MsgBox "Non dovrei arrivare qui!"
 End Select

 GestisciBloccoVersamento
 RefreshListe
 RefreshTotaliVersamento
 ApplicaStatoForm

 mLoading = False
 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'========================================================
' INIT NEW
'========================================================
Private Sub InitNew()
 Me.IdVersamento_txt = 0
 Me.DataVersamento_txt = Date
 Me.TotaleSelezionato_txt = 0@
 Me.ImportoVersamento_txt = 0@
 Me.DifferenzaFondoCassa_txt = 0@
 Me.FondoCassaPrima_txt = 0@
 Me.FondoCassaDopo_txt = 0@
 Me.NoteVersamento_txt = vbNullString
 Me.Contabilizzato_chk = False

 repoTemp.PulisciUtente gUtenteNomeCompleto
End Sub

'========================================================
' LOAD VERSAMENTO
'========================================================
Private Sub LoadVersamento(ByVal ID As Long)
 Set v = repo.GetById(ID, False)

 If v Is Nothing Then
  ui.Show "Versamenti", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 Me.IdVersamento_txt = v.ID
 Me.DataVersamento_txt = v.DataVersamento
 Me.TotaleSelezionato_txt = v.TotaleSelezionati
 Me.ImportoVersamento_txt = v.ImportoVersato
 Me.DifferenzaFondoCassa_txt = v.DifferenzaFondoCassa
 Me.FondoCassaDopo_txt = v.FondoCassaProgressivo
 Me.NoteVersamento_txt = v.NoteVersamento
 Me.Contabilizzato_chk = v.Contabilizzato

 repoTemp.SyncDaVersamento gUtenteNomeCompleto, v.ID
End Sub
'========================================================
' GESTISCI BLOCCO VERSAMENTO
'========================================================
Private Sub GestisciBloccoVersamento()
 On Error GoTo EH

 If Nz(Me.Contabilizzato_chk, False) Then
  mReadOnly = True
  Exit Sub
 End If

 If IsNewMode Then Exit Sub

 Dim x As cVersamento
 Set x = repo.GetById(Nz(Me.IdVersamento_txt, 0), False)

 If x Is Nothing Then Exit Sub

 If Len(Trim$(Nz(x.ApertaDaUtente, vbNullString))) = 0 Then
  repo.SaveApertaDaUtente x.ID, gUtenteNomeCompleto
  v.ApertaDaUtente = gUtenteNomeCompleto
 ElseIf StrComp(Nz(x.ApertaDaUtente, vbNullString), gUtenteNomeCompleto, vbTextCompare) = 0 Then
  v.ApertaDaUtente = gUtenteNomeCompleto
 Else
  ui.Show "Versamenti", "LOCKED_BY_USER", vbCrLf, x.ApertaDaUtente
  mReadOnly = True
 End If

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'========================================================
' APPLICA STATO FORM
'========================================================
Private Sub ApplicaStatoForm()
 Dim puoModificare As Boolean
 puoModificare = Not mReadOnly And Not Nz(Me.Contabilizzato_chk, False)

 Me.DataVersamento_txt.Locked = Not puoModificare
 Me.DataVersamento_txt.enabled = True

 Me.ImportoVersamento_txt.Locked = Not puoModificare
 Me.ImportoVersamento_txt.enabled = True

 Me.NoteVersamento_txt.Locked = Not puoModificare
 Me.NoteVersamento_txt.enabled = True

 Me.Contabilizzato_chk.enabled = CanContabilizzaVersamento

 Me.Daversare_lst.enabled = puoModificare
 Me.Selezionati_lst.enabled = puoModificare
End Sub
'========================================================
' REFRESH LISTE
'========================================================
Private Sub RefreshListe()
 On Error GoTo EH

 Me.Daversare_lst.RowSource = repoTemp.SearchSqlDaVersare(gUtenteNomeCompleto)
 Me.Selezionati_lst.RowSource = repoTemp.SearchSqlSelezionati(gUtenteNomeCompleto)

 Me.Daversare_lst.Requery
 Me.Selezionati_lst.Requery
 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'========================================================
' REFRESH TOTALI
'========================================================
Private Sub RefreshTotaliVersamento()
 On Error GoTo EH

 Dim fondoPrima As Currency
 Dim differenza As Currency

 Me.TotaleSelezionato_txt = repoTemp.GetTotaleUtente(gUtenteNomeCompleto)
 differenza = Nz(Me.TotaleSelezionato_txt, 0@) - Nz(Me.ImportoVersamento_txt, 0@)

 Me.DifferenzaFondoCassa_txt = differenza

 fondoPrima = repo.GetFondoCassaPrimaVersamento(Me.DataVersamento_txt, Nz(Me.IdVersamento_txt, 0))
 Me.FondoCassaPrima_txt = fondoPrima
 Me.FondoCassaDopo_txt = fondoPrima + differenza

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'========================================================
' CONTROLLI FORM
'========================================================
Private Sub DataVersamento_txt_AfterUpdate()
 If mLoading Then Exit Sub
 RefreshTotaliVersamento
End Sub
Private Sub ImportoVersamento_txt_AfterUpdate()
 If mLoading Then Exit Sub
 RefreshTotaliVersamento
End Sub
Private Sub DaVersare_lst_DblClick(Cancel As Integer)
 If mReadOnly Or Nz(Me.Contabilizzato_chk, False) Then Exit Sub

 Dim idIncasso As Long
 idIncasso = CLng(Nz(Me.Daversare_lst.Column(0), 0))

 If idIncasso <= 0 Then Exit Sub

 repoTemp.AddIncasso gUtenteNomeCompleto, idIncasso
 RefreshListe
 RefreshTotaliVersamento
End Sub
Private Sub Selezionati_lst_DblClick(Cancel As Integer)
 If mReadOnly Or Nz(Me.Contabilizzato_chk, False) Then Exit Sub

 Dim idIncasso As Long
 idIncasso = CLng(Nz(Me.Selezionati_lst.Column(0), 0))

 If idIncasso <= 0 Then Exit Sub

 repoTemp.RemoveIncasso gUtenteNomeCompleto, idIncasso
 RefreshListe
 RefreshTotaliVersamento
End Sub
'========================================================
' SALVA
'========================================================
Private Sub Salva_cmd_Click()
 On Error GoTo EH

 v.ID = Nz(Me.IdVersamento_txt, 0)
 v.DataVersamento = Me.DataVersamento_txt
 v.TotaleSelezionati = Nz(Me.TotaleSelezionato_txt, 0@)
 v.ImportoVersato = Nz(Me.ImportoVersamento_txt, 0@)
 v.DifferenzaFondoCassa = Nz(Me.DifferenzaFondoCassa_txt, 0@)
 v.FondoCassaProgressivo = Nz(Me.FondoCassaDopo_txt, 0@)
 v.Contabilizzato = Nz(Me.Contabilizzato_chk, False)
 v.NoteVersamento = Nz(Me.NoteVersamento_txt, vbNullString)

 Dim res As cOpResult
 Set res = repo.Save(v)

 If res.ok Then
  RilasciaBloccoSeNecessario
  Nav.TornaIndietroStack Me.Name
 End If

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'========================================================
' INDIETRO
'========================================================
Private Sub Indietro_cmd_Click()
 On Error Resume Next
 repoTemp.PulisciUtente gUtenteNomeCompleto
 RilasciaBloccoSeNecessario
 Nav.TornaIndietroStack Me.Name
End Sub
'========================================================
' RILASCIA BLOCCO RECORD DA UTENTE
'========================================================
Private Sub RilasciaBloccoSeNecessario()
 If Nz(Me.IdVersamento_txt, 0) <= 0 Then Exit Sub

 Dim x As cVersamento
 Set x = repo.GetById(Nz(Me.IdVersamento_txt, 0), False)

 If x Is Nothing Then Exit Sub

 If StrComp(Nz(x.ApertaDaUtente, vbNullString), gUtenteNomeCompleto, vbTextCompare) = 0 Then
  repo.SaveApertaDaUtente x.ID, vbNullString
 End If
End Sub
