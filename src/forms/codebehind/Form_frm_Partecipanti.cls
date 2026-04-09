VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Partecipanti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cPartecipantiRepo
Private Nav As New cNavigationService

Private Sub Form_Load()
 Dim modo As String
 modo = LeggiModo(Me.openArgs)

 Dim praticaId As Long
 praticaId = CLng(Nz(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)), 0))

 If modo = NMeditPratica Then
  Me.Inserisci_cmd.Visible = True
  Me.Elimina_cmd.Visible = False
  Me.Modifica_cmd.Visible = False
  Me.Eliminati_chk.Visible = False
  Me.Eliminati_lbl.Visible = False
  Me.IdPratica_txt = praticaId
 Else
  Me.Inserisci_cmd.Visible = False
  Me.Elimina_cmd.Visible = True
  Me.Modifica_cmd.Visible = True
  Me.Eliminati_chk.Visible = True
  Me.Eliminati_lbl.Visible = True
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStack (Me.Name)
End Sub

Private Sub Nuovo_cmd_Click()
 Nav.NavigaVersoStackArgs "frm_Partecipante", Me.Name, CreaParametri(NMnew)
End Sub

Private Sub Elimina_cmd_Click()
 If Me.Partecipanti_lst.ListIndex = -1 Then
  If Me.Eliminati_chk Then
   ui.Show "Partecipanti", "NO_SELECTION_RESTORE"
  Else
   ui.Show "Partecipanti", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Partecipanti_lst.Value, 0))
 If ID = 0 Then
  If Me.Eliminati_chk Then
   ui.Show "Partecipanti", "NO_SELECTION_RESTORE"
  Else
   ui.Show "Partecipanti", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If
 ' PRENDO LA DENOMINAZIONE
 Dim denom As String: denom = Nz(Me.Partecipanti_lst.Column(1) & " " & Me.Partecipanti_lst.Column(2), "")
 Dim res As cOpResult
 If Me.Eliminati_chk Then
  If Not ui.Confirm("Partecipanti", "CONFIRM_RESTORE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.RestoreById(ID, gUtenteNomeCompleto)
 Else
  If Not ui.Confirm("Partecipanti", "CONFIRM_DELETE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.DeleteById(ID, gUtenteNomeCompleto)
 End If
 ' MESSAGGIO ESITO
 ui.ShowResult res
 ' AGGIORNO LA LISTA FORNITORI
 Me.Partecipanti_lst.Requery
 Me.Partecipanti_lst = Null
End Sub

Private Sub Modifica_cmd_Click()
 If Me.Partecipanti_lst.ListIndex = -1 Then
  ui.Show "Partecipanti", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Dim ID As Long
 ID = CLng(Nz(Me.Partecipanti_lst.Value, 0))
 If ID = 0 Then
  ui.Show "Partecipanti", "NO_SELECTION_EDIT"
  Exit Sub
 End If
 Nav.NavigaVersoStackArgs "frm_Partecipante", Me.Name, CreaParametri(NMedit, NMidPartecipante, ID)
End Sub

Private Sub Inserisci_cmd_Click()
 If Me.Partecipanti_lst.ListIndex = -1 Then
  ui.Show "Partecipanti", "NO_SELECTION_INSERT"
  Exit Sub
 End If

 Dim partecipanteId As Long
 partecipanteId = CLng(Nz(Me.Partecipanti_lst.Value, 0))
 If partecipanteId = 0 Then
  ui.Show "Partecipanti", "NO_SELECTION_INSERT"
  Exit Sub
 End If

 Dim praticaId As Long
 praticaId = Nz(Me.IdPratica_txt, 0)

 Dim res As cOpResult
 Set res = repo.InserisciInPratica(praticaId, partecipanteId)
 ui.ShowResult res

 Nav.NavigaVersoArgs "frm_Pratica", Me.Name, CreaParametri(NMedit, NMidPratica, praticaId)
End Sub

Private Sub Eliminati_chk_Click()
 FiltraLista
 Me.Elimina_cmd.Caption = IIf(Me.Eliminati_chk, "Ripristina", "Elimina")
 Me.Modifica_cmd.enabled = IIf(Me.Eliminati_chk, False, True)
End Sub

Private Sub Ricerca_txt_Change()
 FiltraLista
End Sub

Private Sub FiltraLista()
 Me.Partecipanti_lst.RowSourceType = "Table/Query"
 Me.Partecipanti_lst.RowSource = repo.SearchSql(GetRicercaCorrente(), Me.Eliminati_chk)
 Me.Partecipanti_lst.Requery
End Sub

Private Function GetRicercaCorrente() As String
 On Error GoTo Fallback
 ' .Text è valido solo se Ricerca_txt ha il focus
 GetRicercaCorrente = Nz(Me.Ricerca_txt.Text, "")
 Exit Function

Fallback:
 ' quando non ha focus (es. chiamata da checkbox/load)
 GetRicercaCorrente = Nz(Me.Ricerca_txt.Value, "")
End Function
