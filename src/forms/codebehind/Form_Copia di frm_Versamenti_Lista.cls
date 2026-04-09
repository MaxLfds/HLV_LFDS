VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Copia di frm_Versamenti_Lista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub ID_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Data_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Totale_selezionati_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Importo_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Differenza_FC_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Testo145_GotFocus()
 Me.CopiaID = Me.ID
End Sub

Private Sub Aperto_da_GotFocus()
 Me.CopiaID = Me.ID
End Sub
