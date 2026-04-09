VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Intestatari"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private repo As New cIntestatariRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Private Sub Form_Load()
 Dim praticaId As Long
 praticaId = CLng(Nz(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)), 0))
 Dim intestatarioId As Long
 intestatarioId = CLng(Nz(Val(Nav.LeggiParametro(Me.openArgs, NMidIntestatario)), 0))
 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 If praticaId > 0 Or modo = "EditPratica" Then  ' MODIFICA INTESTATARIO PRATICA
  Me.IdPratica_txt = praticaId
  Me.Inserisci_cmd.Visible = True
  Me.Elimina_cmd.Visible = False
  Me.Modifica_cmd.Visible = False
 Else
  Me.Inserisci_cmd.Visible = False
  Me.Elimina_cmd.Visible = True
  Me.Modifica_cmd.Visible = True
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Dim ID As Long
 ID = CLng(Nz(Me.IdPratica_txt, 0))
 If ID > 0 Then
  Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMeditPratica, NMidPratica, ID)
  Exit Sub
 Else
  Nav.TornaIndietroStack (Me.Name)
 End If
End Sub

Private Sub Nuovo_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))
 If praticaId > 0 Then
  Nav.NavigaVersoStackArgs "frm_Intestatario", Me.Name, CreaParametri(NMnew, NMidPratica, praticaId)
 Else
  Nav.NavigaVersoStackArgs "frm_Intestatario", Me.Name, CreaParametri(NMnew)
 End If
End Sub

Private Sub Elimina_cmd_Click()
 ' CONTROLLO SELEZIONE LISTA
 If Me.Intestatari_lst.ListIndex = -1 Then
  If Me.Eliminati_chk Then
   ui.Show "Intestatari", "NO_SELECTION_RESTORE"
  Else
   ui.Show "Intestatari", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If
 ' CONTROLLO SE L'ID E' VALORIZZATO
 Dim ID As Long
 ID = CLng(Nz(Me.Intestatari_lst.Value, 0))
 If ID = 0 Then
  If Me.Eliminati_chk Then
   ui.Show "Intestatari", "NO_SELECTION_RESTORE"
  Else
   ui.Show "Intestatari", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If
 ' PRENDO IL COGNOME
 Dim denom As String: denom = Nz(Me.Intestatari_lst.Column(1), "")
 Dim res As cOpResult
 If Me.Eliminati_chk Then
  If Not ui.Confirm("Intestatari", "CONFIRM_RESTORE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.RestoreById(ID)
 Else
  If Not ui.Confirm("Intestatari", "CONFIRM_DELETE", Array(vbCrLf, denom)) Then Exit Sub
  Set res = repo.DeleteById(ID)
 End If
 ' MESSAGGIO ESITO
 ui.ShowResult res
 ' AGGIORNO LA LISTA FORNITORI
 Me.Intestatari_lst.Requery
 Me.Intestatari_lst = Null
End Sub

Private Sub Modifica_cmd_Click()
 ' CONTROLLO SELEZIONE LISTA
 If Me.Intestatari_lst.ListIndex = -1 Then
  ui.Show "Intestatari", "NO_SELECTION_EDIT"
  Exit Sub
 End If
 ' CONTROLLO SE L'ID E' VALORIZZATO
 Dim ID As Long
 ID = CLng(Nz(Me.Intestatari_lst.Value, 0))
 If ID = 0 Then
  ui.Show "Intestatari", "NO_SELECTION_EDIT"
  Exit Sub
 End If
' APRO LA MASCHERA INTESTATARIO, PASSO GLI ARGS ALLA FORM APPENA APERTA, SALVO LA FORM DI PROVENIENZA, CHIUDO LA FORM CORRENTE
 Nav.NavigaVersoStackArgs "frm_Intestatario", Me.Name, CreaParametri(NMedit, NMidIntestatario, ID)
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
 Me.Intestatari_lst.RowSourceType = "Table/Query"
 Me.Intestatari_lst.RowSource = repo.SearchSql(GetRicercaCorrente(), Me.Eliminati_chk)
 Me.Intestatari_lst.Requery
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

' TODO:
Private Sub Inserisci_cmd_Click()
 ' CONTROLLO SELEZIONE LISTA
 If Me.Intestatari_lst.ListIndex = -1 Then
  ui.Show "Intestatari", "NO_SELECTION_EDIT"
  Exit Sub
 End If
 ' CONTROLLO SE L'ID E' VALORIZZATO
 Dim intestatarioId As Long
 intestatarioId = CLng(Nz(Me.Intestatari_lst.Value, 0))
 If intestatarioId = 0 Then
  ui.Show "Intestatari", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))

 Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMeditPratica, NMidIntestatario, intestatarioId, NMidPratica, praticaId)
End Sub
