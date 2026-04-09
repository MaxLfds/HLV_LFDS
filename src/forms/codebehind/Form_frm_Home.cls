VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Home"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Nav As New cNavigationService

Private Sub Fornitori_cmd_Click()
 Nav.NavigaVersoStack "frm_Fornitori", Me.Name
End Sub

Private Sub GestionePratiche_cmd_Click()
 Nav.NavigaVersoStack "frm_Pratiche", Me.Name
End Sub

Private Sub Intestatari_cmd_Click()
 Nav.NavigaVersoStack "frm_Intestatari", Me.Name
End Sub

Private Sub NuovaPratica_cmd_Click()
 Nav.NavigaVersoStack "frm_Pratica_Intestatario", Me.Name
End Sub

Private Sub Partecipanti_cmd_Click()
 Nav.NavigaVersoStack "frm_Partecipanti", Me.Name
End Sub

Private Sub Provvigioni_cmd_Click()
 Nav.NavigaVersoStack "frm_Provvigioni", Me.Name
End Sub

Private Sub TipoServizi_cmd_Click()
 Nav.NavigaVersoStack "frm_TipoServizi", Me.Name
End Sub

Private Sub Versamenti_cmd_Click()
 Nav.NavigaVersoStack "frm_Versamenti", Me.Name
End Sub
