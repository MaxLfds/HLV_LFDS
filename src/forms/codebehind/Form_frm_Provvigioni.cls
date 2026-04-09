VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Provvigioni"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private repo As New cProvvigioniRepo
Private Nav As New cNavigationService
'========================================================
' PRENDI ID SUB FORM
'========================================================
Private Function SelectedPraticaId() As Long
 SelectedPraticaId = Nz(Me.Provvigioni_sfm.Form!IdPratica, 0)
End Function
'========================================================
' FORM LOAD
'========================================================
Private Sub Form_Load()
 RefreshListaProvvigioni
 Me.Provvigioni_sfm.Form.Requery
 Me.Provvigioni_sfm.Form.ClearSelection
 Me.Indietro_cmd.SetFocus
End Sub
'========================================================
' INIDETRO
'========================================================
Private Sub Indietro_cmd_Click()
 Nav.TornaIndietro (Me.Name)
End Sub
'========================================================
' CLICK SU MASCHERA PADRE DESELEZIONA SUB FORM
'========================================================
Private Sub Corpo_Click()
 Me.Provvigioni_sfm.Form.ClearSelection
 Me.Indietro_cmd.SetFocus
End Sub
'========================================================
' REFRESH SUB FORM
'========================================================
Private Sub RefreshListaProvvigioni()
 On Error GoTo EH

 Me.Provvigioni_sfm.Form.RecordSource = repo.SearchSql( _
  GetRicercaNumero(), _
  GetRicercaAnagrafica(), _
  Me.CercaPartecipanti_chk, _
  Me.DataPartenzaDal_txt, _
  Me.DataPartenzaAl_txt, _
  Nz(Me.StatoProvvigioneFiltro_cmb, -1), _
  Nz(Me.SoloConCommissione_chk, False) _
 )

 Select Case Nz(Me.StatoProvvigioneFiltro_cmb, 0)
  Case 0: Me.Provvigioni_sfm.Form.TotaleCommissioni_lbl.Caption = "Tutte"
  Case 1: Me.Provvigioni_sfm.Form.TotaleCommissioni_lbl.Caption = "Totale non liquidabile"
  Case 2: Me.Provvigioni_sfm.Form.TotaleCommissioni_lbl.Caption = "Totale liquidabile"
  Case 3: Me.Provvigioni_sfm.Form.TotaleCommissioni_lbl.Caption = "Totale liquidate"
  Case Else: Me.Provvigioni_sfm.Form.TotaleCommissioni_lbl.Caption = "Tutte"
 End Select

 Me.Provvigioni_sfm.Form.Requery
 Me.Provvigioni_sfm.Form.ClearSelection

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

 Me.DataPartenzaDal_txt = Null
 Me.DataPartenzaAl_txt = Null

 Me.StatoProvvigioneFiltro_cmb = 0
 Me.SoloConCommissione_chk = False
 Me.CercaPartecipanti_chk = False

 RefreshListaProvvigioni
End Sub
'========================================================
' CAMPI FILTRI
'========================================================
' numero pratica
'========================================================
Private Sub RicercaNumero_txt_Change()
 RefreshListaProvvigioni
End Sub
Private Function GetRicercaNumero() As String
 On Error GoTo Fallback

 GetRicercaNumero = Nz(Me.RicercaNumero_Txt.Text, "")
 Exit Function

Fallback:
 GetRicercaNumero = Nz(Me.RicercaNumero_Txt.Value, "")
End Function
'========================================================
' anagrafica
'========================================================
Private Sub RicercaAnagrafica_txt_Change()
 RefreshListaProvvigioni
End Sub
Private Function GetRicercaAnagrafica() As String
 On Error GoTo Fallback

 GetRicercaAnagrafica = Nz(Me.RicercaAnagrafica_txt.Text, "")
 Exit Function

Fallback:
 GetRicercaAnagrafica = Nz(Me.RicercaAnagrafica_txt.Value, "")
End Function
Private Sub CercaPartecipanti_chk_Click()
 RefreshListaProvvigioni
End Sub
'========================================================
' date partenza
'========================================================
Private Sub DataPartenzaDal_txt_AfterUpdate()
 RefreshListaProvvigioni
End Sub
Private Sub DataPartenzaAl_txt_AfterUpdate()
 RefreshListaProvvigioni
End Sub
'========================================================
' stato provvigione
'========================================================
Private Sub StatoProvvigioneFiltro_cmb_AfterUpdate()
 RefreshListaProvvigioni
End Sub
'========================================================
' solo commissioni
'========================================================
Private Sub SoloConCommissione_chk_Click()
 RefreshListaProvvigioni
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
