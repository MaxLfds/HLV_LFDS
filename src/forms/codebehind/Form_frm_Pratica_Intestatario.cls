VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratica_Intestatario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private p As New cPratica
Private i As New cIntestatario
Private repo As New cPraticheRepo
Private repoI As New cIntestatariRepo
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

 Dim praticaId As Long
 praticaId = CLng(Val(Nz(Nav.LeggiParametro(Me.openArgs, NMidPratica), 0)))

 Dim intestatarioId As Long
 intestatarioId = CLng(Val(Nz(Nav.LeggiParametro(Me.openArgs, NMidIntestatario), 0)))

 Select Case modo
  Case "new"
   InitNew
  Case "EditPratica"
   LoadPratica praticaId, intestatarioId
 End Select
End Sub

Private Sub InitNew()
 Me.Intestatario_txt = vbNullString
 Me.IdIntestatario_txt = 0
 Me.DataPartenza_txt = vbNullString
 Me.Destinazione_txt = vbNullString
 Me.IdPratica_txt = 0
 Me.CreaPratica_cmd.Caption = "Crea"
End Sub

Private Sub LoadPratica(ByVal praticaId As Long, intestatarioId As Long)
 Set p = repo.GetById(praticaId, False)
 If p Is Nothing Then
  ui.Show "Pratiche", "NOT_FOUND"
  DoCmd.Close acForm, Me.Name
  Exit Sub
 End If
 If intestatarioId > 0 Then
  Set i = repoI.GetById(intestatarioId, False)
 Else
  Set i = repoI.GetById(p.idIntestatario, False)
 End If
 Me.Intestatario_txt = i.Denominazione
 Me.IdIntestatario_txt = i.ID
 Me.DataPartenza_txt = p.DataPartenza
 Me.Destinazione_txt = p.Destinazione
 Me.IdPratica_txt = p.ID
 If Nz(Me.IdPratica_txt, 0) = 0 Then
  Me.CreaPratica_cmd.Caption = "Crea"
 Else
 Me.Preventivo_chk = p.Preventivo
  Me.CreaPratica_cmd.Caption = "Aggiorna"
 End If
End Sub

Private Sub CreaPratica_cmd_Click()
 p.ID = Nz(Me.IdPratica_txt, 0)
 p.idIntestatario = Nz(Me.IdIntestatario_txt, 0)
 p.DataPartenza = Nz(Me.DataPartenza_txt, Null)
 p.Destinazione = Nz(Me.Destinazione_txt, "")
 p.Preventivo = Me.Preventivo_chk
 p.ApertaDaUtente = gUtenteNomeCompleto

 Dim res As cOpResult
 Set res = repo.Save(p)

 If res.ok Then Me.IdPratica_txt = res.entityId
 ui.ShowResult res

 Dim ID As Long
 ID = CLng(Nz(Me.IdPratica_txt, 0))

 If res.ok Then
  Nav.NavigaVersoArgs "frm_Pratica", Me.Name, CreaParametri(NMedit, NMidPratica, ID)
 End If
End Sub

Private Sub Indietro_cmd_Click()
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))
 If praticaId = 0 Then
  Nav.TornaIndietro Me.Name
 Else
  Nav.TornaIndietroStackArgs Me.Name, CreaParametri(NMedit, NMidPratica, praticaId)
 End If
End Sub

Private Sub Sfoglia_cmd_Click()
 Dim intestatarioId As Long
 intestatarioId = CLng(Nz(Me.IdIntestatario_txt, 0))
 Dim praticaId As Long
 praticaId = CLng(Nz(Me.IdPratica_txt, 0))

 If praticaId > 0 And intestatarioId > 0 Then
  Nav.NavigaVersoStackArgs "frm_Intestatari", Me.Name, CreaParametri(NMeditPratica, NMidIntestatario, intestatarioId, NMidPratica, praticaId)
  Exit Sub
 End If

 Nav.NavigaVersoStackArgs "frm_Intestatari", Me.Name, CreaParametri(NMeditPratica)
End Sub
