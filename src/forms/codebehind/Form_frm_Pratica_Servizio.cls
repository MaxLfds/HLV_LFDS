VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratica_Servizio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mUltimoCampo As String
Private mLoading As Boolean

Private s As New cServizio
Private repo As New cServiziRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService
Private mRunner As New cServiziRunner

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdServizio_txt, 0) > 0)
End Property

Public Property Get IsNewMode() As Boolean
 IsNewMode = Not Me.IsEditMode
End Property

Private Sub Form_Load()
 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 mLoading = True
 mUltimoCampo = "ACQUISTO"

 Select Case modo
  Case "new"
   InitNew
  Case "edit"
   Dim servizioId As Long
   servizioId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidServizio)))
   LoadServizio servizioId
 End Select

 AggiornaStatoControlli

 mLoading = False
End Sub

Private Sub InitNew()
Dim ID As Long
ID = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)))

 ' LOAD NUOVO SERVIZIO
 Me.tITOLO_LBL.Caption = "NUOVO SERVIZIO"
 Me.IdServizio_txt = 0
 Me.IdPratica_txt = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)))
 Me.Fornitore_cmb = Null
 Me.Servizio_cmb = Null
 Me.Descrizione_txt = vbNullString
 Me.DataInizio_txt = Date
 Me.DataFine_txt = Date
 Me.PrezzoAcquisto_txt = 0@
 Me.PercentualeRicarico_txt = 0@
 Me.PrezzoRicarico_txt = 0@
 Me.PrezzoVendita_txt = 0@
 Me.RegimeCommissionale_cmb = 1
 Me.PercentualeCommissioneVenditore_txt = 0
 Me.CommissioneVenditore_txt = 0@
 Me.CommissioneAzienda_txt = 0@
 Me.Note_txt = vbNullString
End Sub

Private Sub LoadServizio(ByVal ID As Long)
 ' LOAD PER MODIFICA SERVIZIO
 Set s = repo.GetById(ID, False)

 If s Is Nothing Then
  ui.Show "Servizi", "NOT_Found"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 Me.tITOLO_LBL.Caption = "MODIFICA SERVIZIO"
 Me.IdServizio_txt = s.ID
 Me.IdPratica_txt = s.IdPratica
 Me.Fornitore_cmb = s.IdFornitore
 Me.Servizio_cmb = s.IdTipoServizio
 Me.Descrizione_txt = s.DescrizioneServizio
 Me.DataInizio_txt = s.DataInizio
 Me.DataFine_txt = s.DataFine
 Me.PrezzoAcquisto_txt = s.PrezzoAcquisto
 Me.PercentualeRicarico_txt = s.PercentualeRicaricoApplicata
 Me.PrezzoRicarico_txt = s.Margine
 Me.PrezzoVendita_txt = s.PrezzoVendita
 Me.RegimeCommissionale_cmb = s.IdRegimeCommissionaleVenditore
 Me.PercentualeCommissioneVenditore_txt = s.PercentualeCommissioneVenditore
 Me.CommissioneVenditore_txt = s.CommissioneVenditore
 Me.CommissioneAzienda_txt = s.CommissioneAzienda
 Me.Note_txt = s.NoteServizio
End Sub

Private Sub LeggiFormInEntity()
 s.ID = Nz(Me.IdServizio_txt, 0)
 s.IdPratica = Nz(Me.IdPratica_txt, 0)
 s.IdFornitore = Nz(Me.Fornitore_cmb, 0)
 s.IdTipoServizio = Nz(Me.Servizio_cmb, 0)
 s.DescrizioneServizio = Nz(Me.Descrizione_txt, vbNullString)
 s.DataInizio = Me.DataInizio_txt
 s.DataFine = Me.DataFine_txt
 s.PrezzoAcquisto = Nz(Me.PrezzoAcquisto_txt, 0@)
 s.PercentualeRicaricoApplicata = Nz(Me.PercentualeRicarico_txt, 0@)
 s.Margine = Nz(Me.PrezzoRicarico_txt, 0@)
 s.PrezzoVendita = Nz(Me.PrezzoVendita_txt, 0@)
 s.IdRegimeCommissionaleVenditore = Nz(Me.RegimeCommissionale_cmb, 0)
 s.PercentualeCommissioneVenditore = Nz(Me.PercentualeCommissioneVenditore_txt, 0)
 s.CommissioneVenditore = Nz(Me.CommissioneVenditore_txt, 0@)
 s.CommissioneAzienda = Nz(Me.CommissioneAzienda_txt, 0@)
 s.NoteServizio = Nz(Me.Note_txt, vbNullString)
End Sub

Private Sub ScriviEntitySuForm()
 Me.PrezzoAcquisto_txt = s.PrezzoAcquisto
 Me.PercentualeRicarico_txt = s.PercentualeRicaricoApplicata
 Me.PrezzoRicarico_txt = s.Margine
 Me.PrezzoVendita_txt = s.PrezzoVendita
 Me.PercentualeCommissioneVenditore_txt = s.PercentualeCommissioneVenditore
 Me.CommissioneVenditore_txt = s.CommissioneVenditore
 Me.CommissioneAzienda_txt = s.CommissioneAzienda
End Sub

Private Sub AggiornaStatoControlli()
 Dim isManuale As Boolean
 isManuale = RegimeManualeSelezionato()

 Me.CommissioneVenditore_txt.Locked = Not isManuale
 Me.PercentualeCommissioneVenditore_txt.Locked = True
 Me.CommissioneAzienda_txt.Locked = True
End Sub

Private Function RegimeManualeSelezionato() As Boolean
 If Nz(Me.RegimeCommissionale_cmb, 0) = 0 Then Exit Function

 Dim rr As New cRegimiCommissioneVenditoreRepo
 Dim r As cRegimeCommissioneVenditore

 Set r = rr.GetById(Nz(Me.RegimeCommissionale_cmb, 0), False)
 If r Is Nothing Then Exit Function

 RegimeManualeSelezionato = r.Manuale
End Function

Private Sub Fornitore_cmb_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mRunner.ApplicaDefaultFornitore s
 ScriviEntitySuForm
End Sub

Private Sub PrezzoAcquisto_txt_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mUltimoCampo = "ACQUISTO"
 mRunner.RicalcolaDaAcquisto s
 ScriviEntitySuForm
End Sub

Private Sub PrezzoVendita_txt_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mUltimoCampo = "VENDITA"
 mRunner.RicalcolaDaVendita s
 ScriviEntitySuForm
End Sub

Private Sub PrezzoRicarico_txt_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mUltimoCampo = "MARGINE"

 If Nz(Me.PrezzoAcquisto_txt, 0) <> 0 Then
  mRunner.RicalcolaDaMargine s, "ACQUISTO"
 Else
  mRunner.RicalcolaDaMargine s, "VENDITA"
 End If

 ScriviEntitySuForm
End Sub

Private Sub PercentualeRicarico_txt_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mRunner.RicalcolaDaRicarico s, mUltimoCampo
 ScriviEntitySuForm
End Sub

Private Sub RegimeCommissionale_cmb_AfterUpdate()
 If mLoading Then Exit Sub

 LeggiFormInEntity
 mRunner.RicalcolaCommissioni s
 ScriviEntitySuForm
 AggiornaStatoControlli
End Sub

Private Sub CommissioneVenditore_txt_AfterUpdate()
 If mLoading Then Exit Sub
 If Not RegimeManualeSelezionato() Then Exit Sub

 LeggiFormInEntity
 mRunner.RicalcolaCommissioneAzienda s
 ScriviEntitySuForm
End Sub

Private Sub Salva_cmd_Click()
 LeggiFormInEntity

 Dim res As cOpResult
 Set res = repo.Save(s)

 If res.ok Then Me.IdServizio_txt = res.entityId
 ui.ShowResult res

 If res.ok Then
  Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, Me.IdPratica_txt)
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, Me.IdPratica_txt)
End Sub
