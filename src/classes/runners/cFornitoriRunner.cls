VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cFornitoriRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Fornitori"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cFornitore) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
  "Denominazione, DefaultCommission, " & _
  SqlAuditInsertFields() & _
  ") VALUES (" & _
  "[pDen], [pComm], " & _
  SqlAuditInsertValues() & _
  ");", _
  "pDen", x.Denominazione, _
  "pComm", x.DefaultCommission

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cFornitoriRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cFornitore)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
  "Denominazione=[pDen], DefaultCommission=[pComm], " & _
  SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
  "pDen", x.Denominazione, _
  "pComm", x.DefaultCommission, _
  "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cFornitoriRunner.Update", Err.Description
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
