VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_ProvvigioniDaLiquidare_Lista_OLD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'Private Sub AggiungiRiga()
' Dim repoSel As New cProvvigioniSelezioneRepo
' Dim idPs As Long
' idPs = Nz(Me.IdPraticaServizio, 0)
' If idPs <= 0 Then Exit Sub
' repoSel.AddIfNotExists idPs
' Me.CopiaID = Null
' Me.Requery
'End Sub

'Private Sub AggiornaPulsanti()
' Dim enabled As Boolean
' enabled = (Nz(Me.CopiaID, 0) <> 0)
' Forms!frm_Provvigioni.Controls("Riprendi_cmd").enabled = enabled
'End Sub

'Private Sub Form_Load()
' Me.CopiaID = Null
' AggiornaPulsanti
'End Sub

'Private Sub Form_Current()
' AggiornaPulsanti
' Me.Repaint
'End Sub

'Private Sub Numero_Click()
' Me.CopiaID = Me.IdPraticaServizio
' AggiornaPulsanti
'End Sub
'Private Sub Numero_DblClick(Cancel As Integer)
' AggiungiRiga
' Me.Repaint
' Me.Recalc
' Me.Requery
' Me.Parent!Selezionate_sfm.Form.Requery
 
'End Sub

'Private Sub Dolphin_Click()
' Me.CopiaID = Me.IdPraticaServizio
' AggiornaPulsanti
'End Sub

'Private Sub Dolphin_DblClick(Cancel As Integer)
' AggiungiRiga
' Me.Repaint
' Me.Recalc
' Me.Requery
'End Sub

'Private Sub DataPartenza_Click()
' Me.CopiaID = Me.IdPraticaServizio
' AggiornaPulsanti
'End Sub
'Private Sub DataPartenza_DblClick(Cancel As Integer)
' AggiungiRiga
' Me.Repaint
' Me.Recalc
' Me.Requery
'End Sub

'Private Sub CommissioneVenditore_Click()
' Me.CopiaID = Me.IdPraticaServizio
' AggiornaPulsanti
'End Sub
'Private Sub CommissioneVenditore_DblClick(Cancel As Integer)
' AggiungiRiga
' Me.Repaint
' Me.Recalc
' Me.Requery
'End Sub
