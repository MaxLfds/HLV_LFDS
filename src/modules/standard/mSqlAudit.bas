Attribute VB_Name = "mSqlAudit"
Option Compare Database
Option Explicit

'========================================================
' FRAMMENTI SQL STANDARD PER AUDIT
'========================================================

Public Function SqlAuditInsertFields() As String
    SqlAuditInsertFields = _
        "CreatedAt, CreatedFrom, ModifiedAt, ModifiedFrom, Deleted"
End Function

Public Function SqlAuditInsertValues() As String
    SqlAuditInsertValues = _
        "[pNow], [pUser], [pNow], [pUser], False"
End Function

Public Function SqlAuditUpdateSet() As String
    SqlAuditUpdateSet = _
        "ModifiedAt=[pNow], ModifiedFrom=[pUser]"
End Function

Public Function SqlAuditDeleteSet() As String
    SqlAuditDeleteSet = _
        "Deleted=True, DeletedAt=[pNow], DeletedFrom=[pUser]"
End Function

Public Function SqlAuditRestoreSet() As String
    SqlAuditRestoreSet = _
        "Deleted=False, DeletedAt=Null, DeletedFrom=Null, " & _
        "ModifiedAt=[pNow], ModifiedFrom=[pUser]"
End Function

