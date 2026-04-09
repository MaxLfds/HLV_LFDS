VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cUtentiRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Utenti"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cUtente) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
   "Cognome, Nome, UserName, Password, Livello, Attivo, " & _
   SqlAuditInsertFields() & _
  ") VALUES (" & _
   "[pCog], [pNom], [pUsr], [pPsw], [pLiv], [pAtt], " & _
   SqlAuditInsertValues() & _
  ");", _
   "pCog", x.Cognome, _
   "pNom", x.Nome, _
   "pUsr", x.userName, _
   "pPsw", x.password, _
   "pLiv", x.Livello, _
   "pAtt", x.Attivo

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cUtentiRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cUtente)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
   "Cognome=[pCog], Nome=[pNom], UserName=[pUsr], Password=[pPsw], Livello=[pLiv], Attivo=[pAtt], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pCog", x.Cognome, _
   "pNom", x.Nome, _
   "pUsr", x.userName, _
   "pPsw", x.password, _
   "pLiv", x.Livello, _
   "pAtt", x.Attivo

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cUtentiRunner.Update", Err.Description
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
