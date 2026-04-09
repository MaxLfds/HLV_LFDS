VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratiche_Lista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Form_Load()
 Me.CopiaID = Null
 Me.Focus_txt.SetFocus
 AggiornaPulsanti
End Sub

Private Sub Form_Current()
 AggiornaPulsanti
 Me.Repaint
End Sub

Public Sub ClearSelection()
 Me.CopiaID = Null
 Me.Focus_txt.SetFocus
 AggiornaPulsanti
 Me.Repaint
End Sub

Private Sub AggiornaPulsanti()
 Dim enabled As Boolean
 enabled = (Nz(Me.CopiaID, 0) <> 0)
 Forms!frm_Pratiche.Controls("Modifica_cmd").enabled = enabled
 Forms!frm_Pratiche.Controls("Elimina_cmd").enabled = enabled
End Sub

Private Sub Corpo_Click()
 ClearSelection
End Sub

Private Sub Destinazione_GotFocus()
 SelezionaRiga
End Sub

Private Sub Dolphin_GotFocus()
 SelezionaRiga
End Sub

Private Sub ID_GotFocus()
 SelezionaRiga
End Sub

Private Sub Incasso_GotFocus()
 SelezionaRiga
End Sub

Private Sub Intestatario_GotFocus()
 SelezionaRiga
End Sub

Private Sub Partenza_GotFocus()
 SelezionaRiga
End Sub

Private Sub Saldo_GotFocus()
 SelezionaRiga
End Sub

Private Sub Testo145_GotFocus()
 SelezionaRiga
End Sub

Private Sub Tipo_GotFocus()
 SelezionaRiga
End Sub

Private Sub Totale_GotFocus()
 SelezionaRiga
End Sub

Private Sub SelezionaRiga()
 Me.CopiaID = Me.ID
 AggiornaPulsanti
 Me.Repaint
End Sub
