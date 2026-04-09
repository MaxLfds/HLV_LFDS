VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Pratiche_Lista_OLD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mCurrentId As Long

Private Sub Form_Current()
 mCurrentId = Nz(Me.ID, 0)
 Me.Recalc
 Me.FocusHelper_txt.SetFocus
 Forms!frm_Pratiche.Controls("Modifica_cmd").enabled = True
 Forms!frm_Pratiche.Controls("Elimina_cmd").enabled = True
End Sub

Public Function IsCurrentRow(ByVal ID As Long) As Boolean
 IsCurrentRow = (ID = mCurrentId)
End Function

Public Sub ClearSelection()
 mCurrentId = 0
 Me.Recalc
 Forms!frm_Pratiche.Controls("Modifica_cmd").enabled = False
 Forms!frm_Pratiche.Controls("Elimina_cmd").enabled = False
End Sub
