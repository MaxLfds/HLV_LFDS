VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRegimiCommissioneVenditoreRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_RegimiCommissione"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cRegimeCommissioneVenditore) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "INSERT INTO " & TBL & " ("
 sql = sql & "Codice, Descrizione, PercentualeVenditore, Manuale, "
 sql = sql & SqlAuditInsertFields()
 sql = sql & ") VALUES ("
 sql = sql & "[pCod], [pDes], [pPerc], [pMan], "
 sql = sql & SqlAuditInsertValues()
 sql = sql & ");"

 ExecNonQueryCreate _
  sql, _
  "pCod", x.codice, _
  "pDes", x.Descrizione, _
  "pPerc", x.PercentualeVenditore, _
  "pMan", x.Manuale

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cRegimiCommissioneVenditoreRunner.Insert", Err.Description
End Function

'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cRegimeCommissioneVenditore)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "UPDATE " & TBL & " SET "
 sql = sql & "Codice=[pCod], "
 sql = sql & "Descrizione=[pDes], "
 sql = sql & "PercentualeVenditore=[pPerc], "
 sql = sql & "Manuale=[pMan], "
 sql = sql & SqlAuditUpdateSet() & " "
 sql = sql & "WHERE ID=[pID] AND Deleted=False;"

 ExecNonQueryEdit _
  sql, _
  "pCod", x.codice, _
  "pDes", x.Descrizione, _
  "pPerc", x.PercentualeVenditore, _
  "pMan", x.Manuale, _
  "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cRegimiCommissioneVenditoreRunner.Update", Err.Description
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

