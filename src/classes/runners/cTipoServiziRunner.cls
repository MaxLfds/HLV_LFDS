VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cTipoServiziRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_TipoServizi"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cTipoServizio) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
   "Descrizione, " & _
   SqlAuditInsertFields() & _
  ") VALUES (" & _
   "[pDes], " & _
   SqlAuditInsertValues() & _
  ");", _
   "pDes", x.Descrizione

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cTipoServiziRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cTipoServizio)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
   "Descrizione=[pDes], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pDes", x.Descrizione, _
   "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cTipoServiziRunner.Update", Err.Description
End Sub
'========================================================
' SOFT DELETE
'========================================================
Public Sub SoftDeleteById(ByVal ID As Long)
 SoftDeleteGeneric TBL, ID
End Sub
'========================================================
' RESTORE
'========================================================
Public Sub RestoreById(ByVal ID As Long)
 RestoreGeneric TBL, ID
End Sub
