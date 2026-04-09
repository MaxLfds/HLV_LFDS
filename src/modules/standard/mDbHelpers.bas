Attribute VB_Name = "mDbHelpers"
Option Compare Database
Option Explicit

' QueryDef temporaneo
Public Function QdfTemp(ByVal sql As String) As DAO.QueryDef
 Set QdfTemp = CurrentDb.CreateQueryDef("", sql)
End Function

' @@IDENTITY (tabelle locali)
Public Function GetLastIdentity() As Long
 Dim rs As DAO.Recordset
 Set rs = CurrentDb.OpenRecordset("SELECT @@IDENTITY AS NewID;", dbOpenSnapshot)
 GetLastIdentity = CLng(Nz(rs!newId, 0))
 rs.Close
End Function

' Set parametro solo se esiste (comodo per query riusabili)
Public Sub SetParamIfExists(ByVal qdf As DAO.QueryDef, ByVal paramName As String, ByVal v As Variant)
 On Error GoTo NoParam
 qdf.Parameters("[" & paramName & "]").Value = v
 Exit Sub
NoParam:
End Sub

Public Sub SoftDeleteGeneric(ByVal tableName As String, ByVal ID As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim qdf As DAO.QueryDef
 Set qdf = QdfTemp("UPDATE " & tableName & " SET " & SqlAuditDeleteSet() & " WHERE ID=[pID] AND Deleted=False;")

 qdf.Parameters("[pID]").Value = ID
 DeleteLogs qdf
 qdf.Execute dbFailOnError

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "mDbHelpers.SoftDeleteGeneric", Err.Description
End Sub

Public Sub RestoreGeneric(ByVal tableName As String, ByVal ID As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim qdf As DAO.QueryDef
 Set qdf = QdfTemp("UPDATE " & tableName & " SET " & SqlAuditRestoreSet() & " WHERE ID=[pID] AND Deleted=True;")

 qdf.Parameters("[pID]").Value = ID
 RestoreLogs qdf
 qdf.Execute dbFailOnError

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "mDbHelpers.RestoreGeneric", Err.Description
End Sub
