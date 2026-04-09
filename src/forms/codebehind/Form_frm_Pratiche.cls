VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratiche"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cPraticheRepo
Private Nav As New cNavigationService
'========================================================
' PRENDI ID SUB FORM
'========================================================
Private Function SelectedPraticaId() As Long
 SelectedPraticaId = Nz(Me.Pratiche_sfm.Form!CopiaID, 0)
End Function

Private Sub Form_Load()
 RefreshListaPratiche
 Me.Pratiche_sfm.Form.Requery
 Me.Pratiche_sfm.Form.ClearSelection
 Me.Nuovo_cmd.SetFocus
End Sub

'========================================================
' MODIFICA
'========================================================
Private Sub Modifica_cmd_Click()
 Dim ID As Long
 ID = SelectedPraticaId()

 If ID = 0 Then
  ui.Show "Pratiche", "NO_SELECTION_EDIT"
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Pratica", Me.Name, CreaParametri(NMedit, NMidPratica, ID)
End Sub
'========================================================
' ELIMINA
'========================================================
Private Sub Elimina_cmd_Click()
 Dim ID As Long
 ID = SelectedPraticaId()

 If ID = 0 Then
  If Me.Eliminati_chk Then
   ui.Show "Pratiche", "NO_SELECTION_RESTORE"
  Else
   ui.Show "Pratiche", "NO_SELECTION_DELETE"
  End If
  Exit Sub
 End If

 Dim denom As String
 denom = Nz(Me.Pratiche_sfm.Form!Intestatario, "")

 Dim res As cOpResult

 If Me.Eliminati_chk Then
  If Not ui.Confirm("Pratiche", "CONFIRM_RESTORE", Array(vbCrLf, denom)) Then
   Me.Pratiche_sfm.Form.ClearSelection
   Exit Sub
  End If
  Set res = repo.RestoreById(ID)
 Else
  If Not ui.Confirm("Pratiche", "CONFIRM_DELETE", Array(vbCrLf, denom)) Then
   Me.Pratiche_sfm.Form.ClearSelection
   Exit Sub
  End If
  Set res = repo.DeleteById(ID)
 End If

 ui.ShowResult res

 Me.Pratiche_sfm.Requery
 Me.Pratiche_sfm.Form.ClearSelection
End Sub
'========================================================
' INIDETRO
'========================================================
Private Sub Indietro_cmd_Click()
 Nav.TornaIndietro (Me.Name)
End Sub
'========================================================
' NUOVA PRATICA
'========================================================
Private Sub Nuovo_cmd_Click()
 Nav.NavigaVersoStackArgs "frm_Pratica_Intestatario", Me.Name, CreaParametri(NMnew)
End Sub
'========================================================
' CLICK SU MASCHERA PADRE DESELEZIONA SUB FORM
'========================================================
Private Sub Corpo_Click()
 Me.Pratiche_sfm.Form.ClearSelection
 Me.Nuovo_cmd.SetFocus
End Sub
'========================================================
' REFRESH SUB FORM
'========================================================
Private Sub RefreshListaPratiche()
 On Error GoTo EH

 Me.Pratiche_sfm.Form.RecordSource = repo.SearchSql( _
  GetRicercaAnagrafica(), _
  Nz(Me.CercaPartecipanti_chk, False), _
  GetRicercaDestinazione(), _
  GetRicercaDolphin(), _
  Me.DataPartenzaDal_txt, _
  Me.DataPartenzaAl_txt, _
  Nz(Me.CompletataFiltro_cmb, -1), _
  Nz(Me.PreventivoFiltro_cmb, -1), _
  Nz(Me.DolphinFiltro_cmb, -1), _
  Nz(Me.DaIncassareFiltro_cmb, -1), _
  Me.SaldoDa_txt, _
  Me.SaldoA_txt, _
  Nz(Me.Eliminati_chk, False), _
  GetRicercaNumero() _
 )

 Me.Pratiche_sfm.Form.Requery
 Me.Pratiche_sfm.Form.ClearSelection

 Exit Sub

EH:
 ui.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'========================================================
' PULISCI FILTRI
'========================================================
Private Sub PulisciFiltri_cmd_Click()
 Me.RicercaNumero_Txt = vbNullString
 Me.RicercaAnagrafica_txt = vbNullString
 Me.CercaPartecipanti_chk = False
 Me.DestinazioneFiltro_txt = vbNullString
 Me.NumeroDolphinFiltro_txt = vbNullString

 Me.DataPartenzaDal_txt = Null
 Me.DataPartenzaAl_txt = Null

 Me.SaldoDa_txt = Null
 Me.SaldoA_txt = Null

 Me.CompletataFiltro_cmb = -1
 Me.PreventivoFiltro_cmb = -1
 Me.DolphinFiltro_cmb = -1
 Me.DaIncassareFiltro_cmb = -1

 Me.Eliminati_chk = False

 RefreshListaPratiche
End Sub

'========================================================
' CAMPI FILTRI
'========================================================
'========================================================
' textbox
'========================================================
Private Sub RicercaNumero_txt_Change()
 RefreshListaPratiche
End Sub
Private Function GetRicercaNumero() As String
 On Error GoTo Fallback

 GetRicercaNumero = Nz(Me.RicercaNumero_Txt.Text, "")
 Exit Function

Fallback:
 GetRicercaNumero = Nz(Me.RicercaNumero_Txt.Value, "")
End Function
Private Sub RicercaAnagrafica_txt_Change()
 RefreshListaPratiche
End Sub
Private Function GetRicercaAnagrafica() As String
 On Error GoTo Fallback

 GetRicercaAnagrafica = Nz(Me.RicercaAnagrafica_txt.Text, "")
 Exit Function

Fallback:
 GetRicercaAnagrafica = Nz(Me.RicercaAnagrafica_txt.Value, "")
End Function
Private Sub DestinazioneFiltro_txt_Change()
 RefreshListaPratiche
End Sub
Private Function GetRicercaDestinazione() As String
 On Error GoTo Fallback

 GetRicercaDestinazione = Nz(Me.DestinazioneFiltro_txt.Text, "")
 Exit Function

Fallback:
 GetRicercaDestinazione = Nz(Me.DestinazioneFiltro_txt.Value, "")
End Function
Private Sub NumeroDolphinFiltro_txt_Change()
 RefreshListaPratiche
End Sub
Private Function GetRicercaDolphin() As String
 On Error GoTo Fallback

 GetRicercaDolphin = Nz(Me.NumeroDolphinFiltro_txt.Text, "")
 Exit Function

Fallback:
 GetRicercaDolphin = Nz(Me.NumeroDolphinFiltro_txt.Value, "")
End Function
Private Sub DataPartenzaDal_txt_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub DataPartenzaAl_txt_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub SaldoDa_txt_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub SaldoA_txt_AfterUpdate()
 RefreshListaPratiche
End Sub
'========================================================
' combobox
'========================================================
Private Sub CompletataFiltro_cmb_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub PreventivoFiltro_cmb_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub DolphinFiltro_cmb_AfterUpdate()
 RefreshListaPratiche
End Sub
Private Sub DaIncassareFiltro_cmb_AfterUpdate()
 RefreshListaPratiche
End Sub
'========================================================
' checkbox
'========================================================
Private Sub CercaPartecipanti_chk_Click()
 RefreshListaPratiche
End Sub
Private Sub Eliminati_chk_Click()
 RefreshListaPratiche
 Me.Elimina_cmd.Caption = IIf(Me.Eliminati_chk, "Ripristina", "Elimina")
End Sub
