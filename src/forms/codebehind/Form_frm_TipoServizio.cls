VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_TipoServizio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private s As New cTipoServizio
Private repo As New cTipoServiziRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdServizio_txt, 0) > 0)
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
   Dim tipoServizioId As Long
   tipoServizioId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMIdTipoServizio)))
   LoadTipoServizio tipoServizioId
 End Select
End Sub

Private Sub InitNew()
 Me.tITOLO_LBL.Caption = "NUOVO SERVIZIO"
 Me.IdServizio_txt = 0
 Me.Descrizione_txt = vbNullString
End Sub

Private Sub LoadTipoServizio(ByVal ID As Long)
 Set s = repo.GetById(ID, False)
 If s Is Nothing Then
  ui.Show "TipoServizi", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If
 Me.tITOLO_LBL.Caption = "MODIFICA SERVIZIO"
 Me.IdServizio_txt = s.ID
 Me.Descrizione_txt = s.Descrizione
End Sub

Private Sub Salva_cmd_Click()
 s.ID = Nz(Me.IdServizio_txt, 0)
 s.Descrizione = Nz(Me.Descrizione_txt, "")

 Dim res As cOpResult
 Set res = repo.Save(s)

 If res.ok Then Me.IdServizio_txt = res.entityId
 ui.ShowResult res

 If res.ok Then
  Nav.TornaIndietroStack Me.Name
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStack Me.Name
End Sub
