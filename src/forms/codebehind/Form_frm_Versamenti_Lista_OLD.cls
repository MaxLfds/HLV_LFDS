VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Versamenti_Lista_OLD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mCurrentId As Long

Private Sub Corpo_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Form_Current()
 mCurrentId = Nz(Me.ID, 0)
 Me.Recalc
 Me.FocusHelper_txt.SetFocus
 Forms!frm_Versamenti.Controls("Modifica_cmd").enabled = True
 Forms!frm_Versamenti.Controls("Elimina_cmd").enabled = True
End Sub

Public Function IsCurrentRow(ByVal ID As Long) As Boolean
 IsCurrentRow = (ID = mCurrentId)
End Function

Public Sub ClearSelection()
 mCurrentId = 0
 Me.Recalc
 Forms!frm_Versamenti.Controls("Modifica_cmd").enabled = False
 Forms!frm_Versamenti.Controls("Elimina_cmd").enabled = False
End Sub

Public Sub SelectCurrentRow()
 mCurrentId = Nz(Me.ID, 0)
 Me.Recalc
End Sub

Private Sub Aperto_da_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Data_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Differenza_FC_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Importo_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Testo145_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub

Private Sub Totale_selezionati_Click()
 SelectCurrentRow
 Me.FocusHelper_txt.SetFocus
End Sub
