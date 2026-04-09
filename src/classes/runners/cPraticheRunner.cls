VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPraticheRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Pratiche"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cPratica) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
   "NumeroPreventivo, NumeroPratica, Id_Intestatario, DataPartenza, Destinazione, Preventivo, ApertaDaUtente, Completata, " & _
   SqlAuditInsertFields() & _
  ") VALUES (" & _
   "[pnPre], [pnPra], [pInt], [pPar], [pDes], [pPre], [pApe], [pCom], " & _
   SqlAuditInsertValues() & _
  ");", _
   "pnPre", x.NumeroPreventivo, _
   "pnPra", x.NumeroPratica, _
   "pInt", x.idIntestatario, _
   "pPar", x.DataPartenza, _
   "pDes", x.Destinazione, _
   "pPre", x.Preventivo, _
   "pApe", x.ApertaDaUtente, _
   "pCom", x.Completata

 Dim newId As Long
 newId = GetLastIdentity()

 Dim isPrivato As Boolean
 isPrivato = CBool(ExecScalarLong("SELECT Privato FROM t_Intestatari WHERE ID=[pID];", "pID", x.idIntestatario))

 If isPrivato Then
  Dim idPartecipante As Long
  idPartecipante = ExecScalarLong( _
   "SELECT TOP 1 ID FROM t_Partecipanti " & _
   "WHERE IdIntestatario=[pIdIntestatario] AND Deleted=False " & _
   "ORDER BY ID DESC;", _
   "pIdIntestatario", x.idIntestatario)

  If idPartecipante > 0 Then
   InsertPraticaPartecipante newId, idPartecipante
  End If
 End If

 Insert = newId

 tx.Commit
 Exit Function

EH:
 tx.Rollback
 Err.Raise Err.Number, "cPratiche.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cPratica)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans
' "Id_Intestatario, DataPartenza, Destinazione, Preventivo, ApertaDaUtente, Completata, "
 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
   "Id_Intestatario=[pInt], " & _
   "NumeroPreventivo=[pnPre], " & _
   "NumeroPratica=[pnPra], " & _
   "DataPartenza=[pPar], " & _
   "Destinazione=[pDes], " & _
   "Preventivo=[pPre], " & _
   "ApertaDaUtente=[pApe], " & _
   "Completata=[pCom], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pInt", x.idIntestatario, _
   "pnPre", x.NumeroPreventivo, _
   "pnPra", x.NumeroPratica, _
   "pPar", x.DataPartenza, _
   "pDes", x.Destinazione, _
   "pPre", x.Preventivo, _
   "pApe", x.ApertaDaUtente, _
   "pCom", x.Completata, _
   "pID", x.ID

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "cPratiche.Update", Err.Description
End Sub
'========================================================
' UPDATE APERTA DA UTENTE
'========================================================
Public Sub UpdateApertaDaUtente(ByVal ID As Long, ByVal utente As String)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "UPDATE " & TBL & " SET " & _
  "ApertaDaUtente=[pUtente] " & _
  "WHERE ID=[pID] AND Deleted=False;", _
  "pUtente", NullIfEmpty(utente), _
  "pID", ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cPraticheRunner.UpdateApertaDaUtente", Err.Description
End Sub
'========================================================
' UPDATE NOTE
'========================================================
Public Sub UpdateNote(ByVal x As cPratica)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "UPDATE " & TBL & " SET " & _
   "NotePratica=[pNot] " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pNot", x.NotePratica, _
   "pID", x.ID

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "cPratiche.UpdateNote", Err.Description
End Sub
'========================================================
' UPDATE DOLPHIN
'========================================================
Public Sub UpdateDolphin(ByVal x As cPratica)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "UPDATE " & TBL & " SET " & _
   "NumeroDolphin=[pDol] " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pDol", x.Dolphin, _
   "pID", x.ID

 tx.Commit
 Exit Sub
EH:
 tx.Rollback
 Err.Raise Err.Number, "cPratiche.UpdateDolphin", Err.Description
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
' INSERT AUTOMATICO DEL PARTECIPANTE SE INTESTATARIO E' PRIVATO
'========================================================
Private Sub InsertPraticaPartecipante(ByVal IdPratica As Long, ByVal idPartecipante As Long)
 If IdPratica = 0 Or idPartecipante = 0 Then Exit Sub
 ' Evito duplicati
 Dim existsRel As Long
 existsRel = ExecScalarLong( _
  "SELECT COUNT(*) FROM t_Pratica_Partecipanti " & _
  "WHERE IdPratica=[pIdPratica] AND IdPartecipante=[pIdPartecipante] AND Deleted=False;", _
  "pIdPratica", IdPratica, "pIdPartecipante", idPartecipante)

 If existsRel > 0 Then Exit Sub
 ExecNonQueryCreate _
  "INSERT INTO t_Pratica_Partecipanti (IdPratica, IdPartecipante, CreatedAt, CreatedFrom, ModifiedAt, ModifiedFrom, Deleted) " & _
  "VALUES ([pIdPratica], [pIdPartecipante], [pNow], [pUser], [pNow], [pUser], False);", _
  "pIdPratica", IdPratica, "pIdPartecipante", idPartecipante
End Sub
'========================================================
' ELIMINA PARTECIPANTE DA PRATICA
'========================================================
Public Sub EliminaPartecipante(ByVal IdPratica As Long, ByVal idPartecipante As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryDelete _
  "UPDATE t_Pratica_Partecipanti SET " & _
   SqlAuditDeleteSet() & " " & _
  "WHERE IdPratica=[pPr] AND IdPartecipante=[pPa] AND Deleted=False;", _
  "pPr", IdPratica, _
  "pPa", idPartecipante

 tx.Commit
 Exit Sub

EH:
 tx.Rollback
 Err.Raise Err.Number, "cPraticheRunner.EliminaPartecipante", Err.Description
End Sub
'========================================================
' HELPERS
'========================================================
Private Function NullIfEmpty(ByVal Value As String) As Variant
 If Len(Trim$(Nz(Value, vbNullString))) = 0 Then
  NullIfEmpty = Null
 Else
  NullIfEmpty = Value
 End If
End Function
