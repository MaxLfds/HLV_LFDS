VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratica_Incasso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private i As New cIncassoPratica
Private repo As New cIncassiPraticaRepo
Private ui As New cUiMessageService
Private Nav As New cNavigationService

Public Property Get IsEditMode() As Boolean
 IsEditMode = (Nz(Me.IdIncasso_txt, 0) > 0)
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
   Dim incassoId As Long
   incassoId = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMIdIncasso)))
   LoadIncasso incassoId
 End Select
End Sub

Private Sub InitNew()
 Me.tITOLO_LBL.Caption = "NUOVO INCASSO"
 Me.IdIncasso_txt = 0
 Me.IdPratica_txt = CLng(Val(Nav.LeggiParametro(Me.openArgs, NMidPratica)))
 Me.DataIncasso_txt = Date
 Me.Metodo_cmb = Null
 Me.Importo_txt = 0@
End Sub

Private Sub LoadIncasso(ByVal ID As Long)
 Set i = repo.GetById(ID, False)

 If i Is Nothing Then
  ui.Show "Incassi", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 If i.idVersamento > 0 Then
  ui.Show "Incassi", "INCASSO_GIA_VERSATO"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If

 Me.tITOLO_LBL.Caption = "MODIFICA INCASSO"
 Me.IdIncasso_txt = i.ID
 Me.IdPratica_txt = i.IdPratica
 Me.DataIncasso_txt = i.DataIncasso
 Me.Metodo_cmb = i.IdMetodoPagamento
 Me.Importo_txt = i.Importo
End Sub

Private Sub Salva_cmd_Click()
 i.ID = Nz(Me.IdIncasso_txt, 0)
 i.IdPratica = Nz(Me.IdPratica_txt, 0)
 i.DataIncasso = Me.DataIncasso_txt
 i.IdMetodoPagamento = Nz(Me.Metodo_cmb, 0)
 i.Importo = Nz(Me.Importo_txt, 0@)

 Dim res As cOpResult
 Set res = repo.Save(i)

 If res.ok Then Me.IdIncasso_txt = res.entityId
 ui.ShowResult res

 If res.ok Then
  Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, Me.IdPratica_txt)
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, Me.IdPratica_txt)
End Sub
