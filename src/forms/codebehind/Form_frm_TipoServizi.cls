VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_TipoServizi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cTipoServiziRepo
Private Nav As New cNavigationService

Private Sub Form_Load()
 Dim modo As String

 modo = LeggiModo(Me.openArgs)

 If modo = NMeditPratica Then
  Me.Inserisci_cmd.Visible = True
  Me.Elimina_cmd.Visible = False
  Me.Modifica_cmd.Visible = False
  Me.Eliminati_chk.Visible = False
  Me.Eliminati_lbl.Visible = False
 Else
  Me.Inserisci_cmd.Visible = False
  Me.Elimina_cmd.Visible = True
  Me.Modifica_cmd.Visible = True
  Me.Eliminati_chk.Visible = True
  Me.Eliminati_lbl.Visible = True
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStack Me.Name
End Sub

Private Sub Nuovo_cmd_Click()
 Nav.NavigaVersoStackArgs "frm_TipoServizio", Me.Name, CreaParametri(NMnew)
End Sub

Private Sub Elimina_cmd_Click()
 ' CONTROLLO SELEZIONE LISTA
 If Me.Servizi_lst.ListIndex = -1 Then
  If Me.Eliminati_chk Then
   ui.Show "TipoServizi", "NO_SELECTION_RESTORE"
  Else
   ui.Show "TipoServizi", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If
 ' CONTROLLO SE L'ID E' VALORIZZATO
 Dim ID As Long
 ID = CLng(Nz(Me.Servizi_lst.Value, 0))
 If ID = 0 Then
  If Me.Eliminati_chk Then
   ui.Show "TipoServizi", "NO_SELECTION_RESTORE"
  Else
   ui.Show "TipoServizi", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If
 ' PRENDO LA DESCRIZIONE
 Dim denom As String: denom = Nz(Me.Servizi_lst.Column(1), "")
 Dim res As cOpResult
 If Me.Eliminati_chk Then
  If Not ui.Confirm("TipoServizi", "CONFIRM_RESTORE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.RestoreById(ID)
 Else
  If Not ui.Confirm("TipoServizi", "CONFIRM_DELETE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.DeleteById(ID)
 End If
 ' MESSAGGIO ESITO
 ui.ShowResult res
 ' AGGIORNO LA LISTA SERVIZI
 Me.Servizi_lst.Requery
 Me.Servizi_lst = Null
End Sub

Private Sub Modifica_cmd_Click()
 ' CONTROLLO SELEZIONE LISTA
 If Me.Servizi_lst.ListIndex = -1 Then
  ui.Show "TipoServizi", "NO_SELECTION_EDIT"
  Exit Sub
 End If
 ' CONTROLLO SE L'ID E' VALORIZZATO
 Dim ID As Long
 ID = CLng(Nz(Me.Servizi_lst.Value, 0))
 If ID = 0 Then
  ui.Show "TipoServizi", "NO_SELECTION_EDIT"
  Exit Sub
 End If
 ' APRO LA MASCHERA TIPO SERVIZIO, PASSO GLI ARGS ALLA FORM APPENA APERTA, SALVO LA FORM DI PROVENIENZA, CHIUDO LA FORM CORRENTE
 Nav.NavigaVersoStackArgs "frm_Fornitore", Me.Name, CreaParametri(NMedit, NMIdTipoServizio, ID)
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
 Me.Servizi_lst.RowSourceType = "Table/Query"
 Me.Servizi_lst.RowSource = repo.SearchSql(GetRicercaCorrente(), Me.Eliminati_chk)
 Me.Servizi_lst.Requery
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
