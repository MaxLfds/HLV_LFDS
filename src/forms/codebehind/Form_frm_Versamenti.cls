VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Versamenti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cVersamentiRepo
Private Nav As New cNavigationService

Private Sub Form_Load()
 RefreshListaVersamenti
 RefreshHeaderVersamenti
 Me.Versamenti_sfm.Form.Requery
 Me.Versamenti_sfm.Form.ClearSelection
 Me.Nuovo_cmd.SetFocus
End Sub

Private Sub RefreshListaVersamenti()
 On Error GoTo EH

 Me.Versamenti_sfm.Form.RecordSource = repo.SearchSql(Nz(Me.Eliminati_chk, False))
 Me.Versamenti_sfm.Form.Requery
 Me.Versamenti_sfm.Form.ClearSelection

 RefreshHeaderVersamenti

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'========================================================
' PRENDI ID SUB FORM
'========================================================
Private Function SelectedVersamentoId() As Long
 SelectedVersamentoId = Nz(Me.Versamenti_sfm.Form!CopiaID, 0)
End Function


'========================================================
' NUOVO VERSAMENTO
'========================================================
Private Sub Nuovo_cmd_Click()
 Nav.NavigaVersoStackArgs "frm_Versamento", Me.Name, CreaParametri(NMnew)
End Sub
'========================================================
' MODIFICA
'========================================================
Private Sub Modifica_cmd_Click()
 Dim ID As Long
 ID = SelectedVersamentoId()

 If ID = 0 Then
  ui.Show "Versamenti", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Versamento", Me.Name, CreaParametri(NMedit, NMIdVersamento, ID)
End Sub
'========================================================
' ELIMINA
'========================================================
Private Sub Elimina_cmd_Click()
 Dim ID As Long
 ID = SelectedVersamentoId()

 If ID = 0 Then
  ui.Show "Versamenti", "NO_SELECTION_DELETE"
  Exit Sub
 End If

 If Nz(Me.Eliminati_chk, False) Then
  ui.Show "Versamenti", "RESTORE_NOT_ALLOWED"
  Exit Sub
 End If

 If Not ui.Confirm("Versamenti", "CONFIRM_DELETE_NO_RESTORE") Then Exit Sub

 Dim res As cOpResult
 Set res = repo.DeleteById(ID)

 ui.ShowResult res

 RefreshListaVersamenti
End Sub

Private Sub Eliminati_chk_Click()
 RefreshListaVersamenti
 Me.Elimina_cmd.enabled = False
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietro (Me.Name)
End Sub

'========================================================
' CLICK SU MASCHERA PADRE DESELEZIONA SUB FORM
'========================================================
Private Sub Corpo_Click()
 Me.Versamenti_sfm.Form.ClearSelection
 Me.Nuovo_cmd.SetFocus
End Sub

Private Sub RefreshHeaderVersamenti()
 On Error GoTo EH

 Me.FondoCassaAttuale_txt = repo.GetFondoCassaAttuale()
 Me.FondoCassaContabilizzato_txt = repo.GetFondoCassaContabilizzato()

 FormattaFondoCassaHeader

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

Private Sub FormattaFondoCassaHeader()
 Me.FondoCassaAttuale_txt.FontBold = True
 Me.FondoCassaContabilizzato_txt.FontBold = True

 If Nz(Me.FondoCassaAttuale_txt, 0@) < 0 Then
  Me.FondoCassaAttuale_txt.ForeColor = RGB(200, 0, 0)
 ElseIf Nz(Me.FondoCassaAttuale_txt, 0@) = 0 Then
  Me.FondoCassaAttuale_txt.ForeColor = RGB(0, 128, 0)
 Else
  Me.FondoCassaAttuale_txt.ForeColor = RGB(0, 0, 0)
 End If

 If Nz(Me.FondoCassaContabilizzato_txt, 0@) < 0 Then
  Me.FondoCassaContabilizzato_txt.ForeColor = RGB(200, 0, 0)
 ElseIf Nz(Me.FondoCassaContabilizzato_txt, 0@) = 0 Then
  Me.FondoCassaContabilizzato_txt.ForeColor = RGB(0, 128, 0)
 Else
  Me.FondoCassaContabilizzato_txt.ForeColor = RGB(0, 0, 0)
 End If
End Sub
