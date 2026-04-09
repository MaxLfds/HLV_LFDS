VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Partecipante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private p As New cPartecipante
Private repo As New cPartecipantiRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdPartecipante_txt, 0) > 0)
End Property

Public Property Get IsNewMode() As Boolean
 IsNewMode = Not Me.IsEditMode
End Property

Private Sub Form_Load()
 Dim modo As String
 modo = Nav.LeggiModo(Me.openArgs)

 Select Case modo
  Case "new"
   InitNew
  Case "edit"
   Dim partecipanteId As Long
   partecipanteId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidPartecipante)))
   LoadPartecipante partecipanteId
 End Select
End Sub

Private Sub InitNew()
 Me.tITOLO_LBL.Caption = "NUOVO PARTECIPANTE"
 Me.IdPartecipante_txt = 0
 Me.Cognome_txt = vbNullString
 Me.Nome_txt = vbNullString
End Sub

Private Sub LoadPartecipante(ByVal ID As Long)
 Set p = repo.GetById(ID, False)
 If p Is Nothing Then
  ui.Show "Partecipanti", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If
 Me.tITOLO_LBL.Caption = "MODIFICA PARTECIPANTE"
 Me.IdPartecipante_txt = p.ID
 Me.Cognome_txt = p.Cognome
 Me.Nome_txt = p.Nome
End Sub

Private Sub Salva_cmd_Click()
 p.ID = Nz(Me.IdPartecipante_txt, 0)
 p.Cognome = Nz(Me.Cognome_txt, "")
 p.Nome = Nz(Me.Nome_txt, 0@)

 Dim res As cOpResult
 Set res = repo.Save(p)

 If res.ok Then Me.IdPartecipante_txt = res.entityId
 ui.ShowResult res

 If res.ok Then
  Nav.TornaIndietroStack Me.Name
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStack Me.Name
End Sub
