VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPartecipantiRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Partecipanti"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cPartecipante) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
   "Cognome, Nome, " & _
   SqlAuditInsertFields() & _
  ") VALUES (" & _
   "[pCog], [pNom], " & _
   SqlAuditInsertValues() & _
  ");", _
  "pCog", x.Cognome, _
  "pNom", x.Nome

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 tx.Rollback
 Err.Raise Err.Number, "cPartecipanti.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cPartecipante)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
   "Cognome=[pCog], Nome=[pNom], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
  "pCog", x.Cognome, _
  "pNom", x.Nome, _
  "pID", x.ID

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "cPartecipanti.Update", Err.Description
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
'========================================================
' INSERISCI PARTECIPANTE IN PRATICA
'========================================================
Public Sub InserisciInPratica(ByVal praticaId As Long, ByVal partecipanteId As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim idRel As Long
 idRel = ExecScalarLong("SELECT TOP 1 ID FROM t_Pratica_Partecipanti " & _
  "WHERE IdPratica=[pPr] AND IdPartecipante=[pPa] " & _
  "ORDER BY ID DESC;", _
  "pPr", praticaId, _
  "pPa", partecipanteId)

 If idRel = 0 Then
  ExecNonQueryCreate _
   "INSERT INTO t_Pratica_Partecipanti (" & _
    "IdPratica, IdPartecipante, " & SqlAuditInsertFields() & _
   ") VALUES (" & _
    "[pPr], [pPa], " & SqlAuditInsertValues() & _
   ");", _
   "pPr", praticaId, _
   "pPa", partecipanteId
 Else
  ExecNonQueryRestore _
   "UPDATE t_Pratica_Partecipanti SET " & _
    SqlAuditRestoreSet() & " " & _
   "WHERE ID=[pID];", _
    "pID", idRel
 End If

 tx.Commit
 Exit Sub

EH:
 tx.Rollback
 Err.Raise Err.Number, "cPartecipantiRunner.InserisciInPratica", Err.Description
End Sub
