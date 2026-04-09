VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Fornitore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private f As New cFornitore
Private repo As New cFornitoriRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdFornitore_txt, 0) > 0)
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
   Dim fornitoreId As Long
   fornitoreId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidFornitore)))
   LoadFornitore fornitoreId
 End Select
End Sub

Private Sub InitNew()
 ' LOAD PER NUOVO FORNITORE
 Me.tITOLO_LBL.Caption = "NUOVO FORNITORE"
 Me.IdFornitore_txt = 0
 Me.Denominazione_txt = vbNullString
 Me.Commissione_txt = 0
End Sub

Private Sub LoadFornitore(ByVal ID As Long)
 ' LOAD PER MODIFICA FORNITORE
 Set f = repo.GetById(ID, False) ' PRENDO IL FORNITORE
 If f Is Nothing Then ' SE NON TROVO NULLA, MESSAGGIO ED ESCO
  ui.Show "Fornitori", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If
 ' COMPILO I CONTROLLI DELLA MASCHERA
 Me.tITOLO_LBL.Caption = "MODIFICA FORNITORE"
 Me.IdFornitore_txt = f.ID
 Me.Denominazione_txt = f.Denominazione
 Me.Commissione_txt = f.DefaultCommission
End Sub

Private Sub Salva_cmd_Click()
 f.ID = Nz(Me.IdFornitore_txt, 0)
 f.Denominazione = Nz(Me.Denominazione_txt, "")
 f.DefaultCommission = Nz(Me.Commissione_txt, 0@)

 Dim res As cOpResult: Set res = repo.Save(f)

 If res.ok Then Me.IdFornitore_txt = res.entityId

 ui.ShowResult res

 If res.ok Then Nav.TornaIndietroStack Me.Name

End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStack Me.Name
End Sub

