VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private p As New cPratica
Private i As New cIntestatario

Private repo As New cPraticheRepo
Private repoI As New cIntestatariRepo

Private ui As New cUiMessageService
Private Nav As New cNavigationService

Private mModalitaPratica As String

Private Sub Form_Current()
 RefreshTotaliPratica
End Sub

Private Sub Form_Load()
 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 Select Case modo
  Case "edit", "EditPratica"
   Dim praticaId As Long
   praticaId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)))
   LoadPratica praticaId
  Case Else
   MsgBox "Non dovrei arrivare qui!"
 End Select

 GestisciBloccoEModalita
 ApplicaModalitaPratica
 AggiornaStatoPraticaUI

 Nav.PulisciStackFinoA Me.Name
End Sub

Private Sub LoadPratica(ByVal ID As Long)
 Set p = repo.GetById(ID, False)
 If p Is Nothing Then
  ui.Show "Pratiche", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 Set i = repoI.GetById(p.idIntestatario, False)
 If i Is Nothing Then
  ui.Show "Intestatari", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 Me.IdIntestatario_txt = p.idIntestatario
 If Nz(p.NumeroPratica, "") = 0 Then
  Me.Numero_txt = p.NumeroPreventivo
 Else
  Me.Numero_txt = p.NumeroPratica
 End If
 Me.Intestatario_txt = i.Denominazione
 Me.Destinazione_txt = p.Destinazione
 Me.DataPartenza_txt = p.DataPartenza
 Me.Dolphin_txt = p.Dolphin
 Me.Note_txt = p.NotePratica
 Me.IdPratica_txt = p.ID
 Me.Preventivo_chk = p.Preventivo

 Me.Partecipanti_lst.Requery
 Me.Servizi_lst.Requery
 Me.Incassi_lst.Requery

 RefreshTotaliPratica
End Sub

Private Sub GestisciBloccoEModalita()
 On Error GoTo EH

 Dim utenteLock As String
 utenteLock = Nz(p.ApertaDaUtente, vbNullString)

 ' 1. calcolo modalità
 mModalitaPratica = GetModalitaPratica(p, utenteLock)

 ' 2. messaggio se bloccata da altro utente
 If mModalitaPratica = MODALITA_READONLY Then
  If Len(utenteLock) > 0 Then
   If StrComp(utenteLock, gUtenteNomeCompleto, vbTextCompare) <> 0 Then
    ui.Show "Pratiche", "LOCKED_BY_USER", vbCrLf, utenteLock
   End If
  End If
 End If

 ' 3. se posso lavorare, prendo il lock
 If mModalitaPratica <> MODALITA_READONLY Then
  If Len(utenteLock) = 0 Then
   repo.SaveApertaDaUtente p.ID, gUtenteNomeCompleto
   p.ApertaDaUtente = gUtenteNomeCompleto
  End If
 End If

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

Private Sub ApplicaModalitaPratica()
 On Error Resume Next

 Dim isFull As Boolean
 Dim isLimited As Boolean
 Dim isReadOnly As Boolean

 isFull = (mModalitaPratica = MODALITA_FULL)
 isLimited = (mModalitaPratica = MODALITA_LIMITED_INCASSI_NOTE)
 isReadOnly = (mModalitaPratica = MODALITA_READONLY)

 Me.Dolphin_txt.enabled = isFull And CanModificaPratica()

 Me.Preventivo_chk.enabled = isFull
 Me.ModificaIntestatario_cmd.enabled = isFull

 Me.Aggiungi_Partecipante_cmd.enabled = isFull
 Me.Elimina_Partecipante_cmd.enabled = isFull

 Me.Aggiungi_Servizio_cmd.enabled = isFull
 Me.Modifica_Servizio_cmd.enabled = isFull
 Me.Elimina_Servizio_cmd.enabled = isFull

 Me.Aggiungi_Incasso_cmd.enabled = (isFull Or isLimited)
 Me.Modifica_Incasso_cmd.enabled = (isFull Or isLimited)
 Me.Elimina_Incasso_cmd.enabled = (isFull Or isLimited)

 Me.Note_txt.enabled = (isFull Or isLimited)
End Sub

Private Function CanSaveNotePratica() As Boolean
 CanSaveNotePratica = (mModalitaPratica = MODALITA_FULL Or mModalitaPratica = MODALITA_LIMITED_INCASSI_NOTE)
End Function

Private Sub SalvaNotePratica()
 p.ID = Nz(Me.IdPratica_txt, 0)
 p.NotePratica = Nz(Me.Note_txt, "")

 Dim res As cOpResult
 Set res = repo.SaveNote(p)

 If Not res.ok Then
  ui.ShowResult res
 End If
End Sub

Private Sub SalvaDolphinPratica()
 p.ID = Nz(Me.IdPratica_txt, 0)
 p.Dolphin = Nz(Me.Dolphin_txt, "")

 Dim res As cOpResult
 Set res = repo.SaveDolphin(p)

 If Not res.ok Then
  ui.ShowResult res
 End If
End Sub

Private Sub RilasciaBloccoSeNecessario()
 If Nz(Me.IdPratica_txt, 0) <= 0 Then Exit Sub

 Dim praticaCorrente As cPratica
 Set praticaCorrente = repo.GetById(Nz(Me.IdPratica_txt, 0), False)

 If praticaCorrente Is Nothing Then Exit Sub

 If StrComp(Nz(praticaCorrente.ApertaDaUtente, vbNullString), gUtenteNomeCompleto, vbTextCompare) = 0 Then
  repo.SaveApertaDaUtente praticaCorrente.ID, vbNullString
 End If
End Sub

Private Sub Chiudi_cmd_Click()
 If CanSaveNotePratica() Then SalvaNotePratica
 SalvaDolphinPratica

 RilasciaBloccoSeNecessario
 Nav.TornaIndietroStack Me.Name
End Sub

Private Sub AggiornaStatoPraticaUI()
 On Error Resume Next

 Dim utenteLock As String
 utenteLock = Nz(p.ApertaDaUtente, vbNullString)

 If Len(utenteLock) > 0 Then
  If StrComp(utenteLock, gUtenteNomeCompleto, vbTextCompare) <> 0 Then
   Me.StatoPratica_lbl.Caption = "BLOCCATA DA: " & utenteLock
   
   If IsAdmin() Then
    Me.StatoPratica_lbl.Caption = Me.StatoPratica_lbl.Caption & " (ACCESSO ADMIN CONSENTITO)"
    Me.StatoPratica_lbl.ForeColor = RGB(200, 0, 0)
   Else
    Me.StatoPratica_lbl.ForeColor = RGB(200, 0, 0)
   End If
   
   Exit Sub
  End If
 End If

 Select Case mModalitaPratica

  Case MODALITA_FULL
   If StrComp(utenteLock, gUtenteNomeCompleto, vbTextCompare) = 0 Then
    Me.StatoPratica_lbl.Caption = "IN MODIFICA (UTENTE CORRENTE)" & gUtenteNomeCompleto
   Else
    Me.StatoPratica_lbl.Caption = "MODIFICA CONSENTITA - " & gUtenteNomeCompleto
   End If
   Me.StatoPratica_lbl.ForeColor = RGB(0, 128, 0)

  Case MODALITA_LIMITED_INCASSI_NOTE
   Me.StatoPratica_lbl.Caption = "MODIFICA LIMITATA (INCASSI E NOTE) - " & gUtenteNomeCompleto
   Me.StatoPratica_lbl.ForeColor = RGB(255, 140, 0)

  Case MODALITA_READONLY
   Me.StatoPratica_lbl.Caption = "SOLA VISUALIZZAZIONE - " & gUtenteNomeCompleto
   Me.StatoPratica_lbl.ForeColor = RGB(200, 0, 0)

 End Select
End Sub

Private Sub RefreshTotaliPratica()
 On Error GoTo EH

 Dim IdPratica As Long
 IdPratica = Nz(Me.IdPratica_txt, 0)

 If IdPratica <= 0 Then
  Me.TotAcquisto_txt = 0@
  Me.TotVendita_txt = 0@
  Me.TotMargine_txt = 0@
  Me.TotCommVend_txt = 0@
  Me.TotCommAz_txt = 0@
  Me.TotIncassi_txt = 0@
  Me.Residuo_txt = 0@
  Exit Sub
 End If

 Dim t As cPraticaTotali
 Set t = repo.GetTotaliPratica(IdPratica)

 Me.TotAcquisto_txt = t.TotAcquisto
 Me.TotVendita_txt = t.TotVendita
 Me.TotMargine_txt = t.TotMargine
 Me.TotCommVend_txt = t.TotCommVend
 Me.TotCommAz_txt = t.TotCommAz
 Me.TotIncassi_txt = t.TotIncassi
 Me.Residuo_txt = t.Residuo

 If Me.Residuo_txt = 0 Then
  Me.Residuo_txt.ForeColor = RGB(0, 128, 0)
  Me.Residuo_txt.FontBold = True
 Else
  Me.Residuo_txt.ForeColor = RGB(200, 0, 0)
  Me.Residuo_txt.FontBold = True
 End If

 Me.TotPartecipanti_txt = repo.GetNumeroPartecipanti(Nz(Me.IdPratica_txt, 0))

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

' INTESTATARIO
Private Sub ModificaIntestatario_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))
 Dim intestatarioId As Long
 intestatarioId = CLng(Nz(Me.IdIntestatario_txt, 0))

 If praticaId = 0 Or intestatarioId = 0 Then Exit Sub

 Nav.NavigaVersoStackArgs "frm_Pratica_Intestatario", Me.Name, CreaParametri(NMeditPratica, NMidPratica, praticaId, NMidIntestatario, intestatarioId)

End Sub

' PARTECIPANTI
Private Sub Aggiungi_Partecipante_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))

 If praticaId = 0 Then Exit Sub

 Nav.NavigaVersoArgs "frm_Partecipanti", Me.Name, CreaParametri(NMeditPratica, NMidPratica, praticaId)
End Sub

Private Sub Elimina_Partecipante_cmd_Click()
 If Me.Partecipanti_lst.ListIndex = -1 Then
  ui.Show "Partecipanti", "NO_SELECTION_DELETE"
  Exit Sub
 End If

 Dim partecipanteId As Long
 partecipanteId = CLng(Nz(Me.Partecipanti_lst.Value, 0))
 If partecipanteId = 0 Then
  ui.Show "Partecipanti", "NO_SELECTION_DELETE"
  Exit Sub
 End If

 Dim praticaId As Long
 praticaId = Nz(Me.IdPratica_txt, 0)

 Dim res As cOpResult
 Dim repoPra As New cPraticheRepo

 Set res = repoPra.EliminaPartecipante(praticaId, partecipanteId)
 ui.ShowResult res

 If res.ok Then Me.Partecipanti_lst.Requery
End Sub

' SERVIZI
Private Sub Aggiungi_Servizio_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))

 If praticaId = 0 Then Exit Sub

 Nav.NavigaVersoStackArgs "frm_Pratica_Servizio", Me.Name, CreaParametri(NMnew, NMidPratica, praticaId)
End Sub

Private Sub Modifica_Servizio_cmd_Click()
 If Me.Servizi_lst.ListIndex = -1 Then
  ui.Show "Servizi", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Servizi_lst.Value, 0))

 If ID = 0 Then
  ui.Show "Servizi", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Pratica_Servizio", Me.Name, CreaParametri(NMedit, NMidServizio, ID)

End Sub

Private Sub Elimina_Servizio_cmd_Click()
 If Me.Servizi_lst.ListIndex = -1 Then
  ui.Show "Servizi", "NO_SELECTION_DELETE"
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Servizi_lst.Value, 0))

 If ID = 0 Then Exit Sub

 If MsgBox("Confermi eliminazione?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

 Dim repo As New cServiziRepo
 Dim res As cOpResult

 Set res = repo.DeleteById(ID)
 ui.ShowResult res

 If res.ok Then
  Me.Servizi_lst.Requery
 End If
End Sub

' INCASSI
Private Sub Aggiungi_Incasso_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))

 If praticaId = 0 Then Exit Sub

 Nav.NavigaVersoStackArgs "frm_Pratica_Incasso", Me.Name, CreaParametri(NMnew, NMidPratica, praticaId)
End Sub

Private Sub Elimina_Incasso_cmd_Click()
 If Me.Incassi_lst.ListIndex = -1 Then
  ui.Show "Incassi", "NO_SELECTION_DELETE"
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Incassi_lst.Value, 0))

 If ID = 0 Then Exit Sub

 If MsgBox("Confermi eliminazione?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

 Dim repo As New cIncassiPraticaRepo
 Dim res As cOpResult

 Set res = repo.DeleteById(ID)
 ui.ShowResult res

 If res.ok Then Me.Incassi_lst.Requery
End Sub

Private Sub Modifica_Incasso_cmd_Click()
 If Me.Incassi_lst.ListIndex = -1 Then
  ui.Show "Incassi", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Incassi_lst.Value, 0))

 If ID = 0 Then
  ui.Show "Incassi", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Pratica_Incasso", Me.Name, CreaParametri(NMedit, NMIdIncasso, ID)
End Sub

