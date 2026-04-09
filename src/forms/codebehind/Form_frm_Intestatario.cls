VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Intestatario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private i As New cIntestatario
Private repo As New cIntestatariRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdIntestatario_txt, 0) > 0)
End Property

Public Property Get IsNewMode() As Boolean
 IsNewMode = Not Me.IsEditMode
End Property

Private Sub Form_Load()
 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 Select Case modo
  Case "new"
   Dim praticaId As Long
   praticaId = CLng(Nz(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)), 0))
   If praticaId > 0 Then Me.IdPratica_txt = praticaId
   InitNew
  Case "edit"
   Dim intestatarioId As Long
   intestatarioId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidIntestatario)))
   LoadIntestatario intestatarioId
   ApplicaTipoUI (IIf(Me.Privato_int = 0, True, False))
 End Select
 ' DISABILITA CAMBIO TIPO IN MODIFICA
 Me.Privato_int.enabled = Not Me.IsEditMode
End Sub

Private Sub InitNew()
 ' LOAD PER NUOVO INTESTATARIO
 Me.Privato_int = 0
 Me.tITOLO_LBL.Caption = "NUOVO INTESTATARIO"
 Me.IdIntestatario_txt = 0
 Me.Denominazione_txt = vbNullString
 Me.Cognome_txt = vbNullString
 Me.Nome_txt = vbNullString
 Me.Via_txt = vbNullString
 Me.Cap_txt = vbNullString
 Me.Localita_txt = vbNullString
 Me.Provincia_txt = vbNullString
 Me.CfPi_txt = vbNullString

 ApplicaTipoUI True
End Sub

Private Sub LoadIntestatario(ByVal ID As Long)
 ' LOAD PER MODIFICA INTESTATARIO
 Set i = repo.GetById(ID, False) ' PRENDO L'INTESTATARIO
 If i Is Nothing Then ' SE NON TROVO NULLA, MESSAGGIO ED ESCO
  ui.Show "Intestatari", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If
 ' COMPILO I CONTROLLI DELLA MASCHERA
 If i.Privato Then
  Me.Privato_int = 0
 Else
  Me.Privato_int = -1
 End If
 Me.tITOLO_LBL.Caption = "MODIFICA INTESTATARIO"
 Me.IdIntestatario_txt = i.ID
 Me.Denominazione_txt = i.Denominazione
 Me.Cognome_txt = Nz(i.Cognome)
 Me.Nome_txt = Nz(i.Nome)
 Me.Via_txt = i.Via
 Me.Cap_txt = i.Cap
 Me.Localita_txt = i.Localita
 Me.Provincia_txt = i.Provincia
 Me.CfPi_txt = i.CodiceFiscale_PartitaIva
End Sub

Private Sub Salva_cmd_Click()
 i.ID = Nz(Me.IdIntestatario_txt, 0)
 i.Privato = IIf(Me.Privato_int = 0, True, False)
 i.Denominazione = Nz(Me.Denominazione_txt, "")
 i.Cognome = Nz(Me.Cognome_txt, "")
 i.Nome = Nz(Me.Nome_txt, "")
 i.Via = Nz(Me.Via_txt, "")
 i.Cap = Nz(Me.Cap_txt, "")
 i.Localita = Nz(Me.Localita_txt, "")
 i.Provincia = Nz(Me.Provincia_txt, "")
 i.CodiceFiscale_PartitaIva = Nz(Me.CfPi_txt, "")

 Dim res As cOpResult
 Set res = repo.Save(i)

 If res.ok Then Me.IdIntestatario_txt = res.entityId
 ui.ShowResult res

 If res.ok Then
  Nav.TornaIndietroStack Me.Name
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))
 If praticaId > 0 Then
  Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, praticaId)
 Else
  Nav.TornaIndietroStack Me.Name
 End If
End Sub

Private Sub Privato_int_Click()
 If Me.Privato_int = 0 Then
  ApplicaTipoUI True
 Else
  ApplicaTipoUI False
 End If
End Sub

Private Sub DittaVisibile(visibile As Boolean)
 Me.Denominazione_lbl.Visible = visibile
 Me.Denominazione_txt.Visible = visibile
 If visibile Then Me.CfPi_lbl.Caption = "Partita Iva"
End Sub

Private Sub PrivatoVisibile(visibile As Boolean)
 Me.Cognome_lbl.Visible = visibile
 Me.Cognome_txt.Visible = visibile
 Me.Nome_lbl.Visible = visibile
 Me.Nome_txt.Visible = visibile
 If Visible Then Me.CfPi_lbl.Caption = "CodiceFiscale"
End Sub

Private Sub ApplicaTipoUI(ByVal isPrivato As Boolean)
 If isPrivato Then
  Me.Privato_int.Caption = "Privato"
  PrivatoVisibile True
  DittaVisibile False
 Else
  Me.Privato_int.Caption = "Ditta"
  PrivatoVisibile False
  DittaVisibile True
 End If
End Sub
