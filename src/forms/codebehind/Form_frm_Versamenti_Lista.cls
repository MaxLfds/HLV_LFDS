VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Versamenti_Lista"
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
 Forms!frm_Versamenti.Controls("Modifica_cmd").enabled = enabled
 Forms!frm_Versamenti.Controls("Elimina_cmd").enabled = enabled
End Sub

Private Sub Corpo_Click()
 ClearSelection
End Sub

Private Sub ID_GotFocus()
 SelezionaRiga
End Sub

Private Sub Data_GotFocus()
 SelezionaRiga
End Sub

Private Sub Totale_selezionati_GotFocus()
 SelezionaRiga
End Sub

Private Sub Importo_GotFocus()
 SelezionaRiga
End Sub

Private Sub Differenza_FC_GotFocus()
 SelezionaRiga
End Sub

Private Sub Testo145_GotFocus()
 SelezionaRiga
End Sub

Private Sub Aperto_da_GotFocus()
 SelezionaRiga
End Sub

Private Sub SelezionaRiga()
 Me.CopiaID = Me.ID
 AggiornaPulsanti
 Me.Repaint
End Sub
