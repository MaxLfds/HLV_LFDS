VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cVersamentiRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Versamenti"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cVersamento) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "INSERT INTO " & TBL & " ("
 sql = sql & "DataVersamento, TotaleSelezionati, ImportoVersato, DifferenzaFondoCassa, FondoCassaProgressivo, "
 sql = sql & "Contabilizzato, ApertaDaUtente, NoteVersamento, "
 sql = sql & SqlAuditInsertFields()
 sql = sql & ") VALUES ("
 sql = sql & "[pData], [pTotSel], [pImpVer], [pDiff], [pProg], "
 sql = sql & "[pCont], [pAperta], [pNote], "
 sql = sql & SqlAuditInsertValues()
 sql = sql & ");"

 ExecNonQueryCreate _
  sql, _
  "pData", NullIfEmptyDate(x.DataVersamento), _
  "pTotSel", x.TotaleSelezionati, _
  "pImpVer", x.ImportoVersato, _
  "pDiff", x.DifferenzaFondoCassa, _
  "pProg", x.FondoCassaProgressivo, _
  "pCont", x.Contabilizzato, _
  "pAperta", NullIfEmpty(x.ApertaDaUtente), _
  "pNote", NullIfEmpty(x.NoteVersamento)

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiRunner.Insert", Err.Description
End Function

'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cVersamento)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "UPDATE " & TBL & " SET "
 sql = sql & "DataVersamento=[pData], "
 sql = sql & "TotaleSelezionati=[pTotSel], "
 sql = sql & "ImportoVersato=[pImpVer], "
 sql = sql & "DifferenzaFondoCassa=[pDiff], "
 sql = sql & "FondoCassaProgressivo=[pProg], "
 sql = sql & "Contabilizzato=[pCont], "
 sql = sql & "ApertaDaUtente=[pAperta], "
 sql = sql & "NoteVersamento=[pNote], "
 sql = sql & SqlAuditUpdateSet() & " "
 sql = sql & "WHERE ID=[pID] AND Deleted=False;"

 ExecNonQueryEdit _
  sql, _
  "pData", NullIfEmptyDate(x.DataVersamento), _
  "pTotSel", x.TotaleSelezionati, _
  "pImpVer", x.ImportoVersato, _
  "pDiff", x.DifferenzaFondoCassa, _
  "pProg", x.FondoCassaProgressivo, _
  "pCont", x.Contabilizzato, _
  "pAperta", NullIfEmpty(x.ApertaDaUtente), _
  "pNote", NullIfEmpty(x.NoteVersamento), _
  "pID", x.ID

 tx.Commit

 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiRunner.Update", Err.Description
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
  "ApertaDaUtente=[pUt] " & _
  "WHERE ID=[pID] AND Deleted=False;", _
  "pUt", NullIfEmpty(utente), _
  "pID", ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiRunner.UpdateApertaDaUtente", Err.Description
End Sub
'========================================================
' SGANCIA INCASSI
'========================================================
Public Sub SganciaIncassi(ByVal idVersamento As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "UPDATE t_IncassiPratica SET " & _
  "IdVersamento = Null " & _
  "WHERE Deleted=False AND Nz(IdVersamento,0)=[pID];", _
  "pID", idVersamento

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiRunner.SganciaIncassi", Err.Description
End Sub
'========================================================
' AGGANCIA INCASSI DA TEMP
'========================================================
Public Sub AgganciaIncassiDaTemp(ByVal idVersamento As Long, ByVal utente As String)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ' sgancio gli eventuali incassi già legati al versamento
 ExecNonQuery _
  "UPDATE t_IncassiPratica SET " & _
  "IdVersamento = Null " & _
  "WHERE Deleted=False AND Nz(IdVersamento,0)=[pID];", _
  "pID", idVersamento

 ' aggancio gli incassi presenti nella temp utente
 CurrentDb.Execute _
  "UPDATE t_IncassiPratica AS ip " & _
  "INNER JOIN t_VersamentiDettaglioTemp AS vt ON vt.IdIncasso = ip.ID " & _
  "SET ip.IdVersamento = " & idVersamento & " " & _
  "WHERE vt.Utente='" & Replace(utente, "'", "''") & "';", _
  dbFailOnError

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiRunner.AgganciaIncassiDaTemp", Err.Description
End Sub
'========================================================
' RICALCOLA PROGRESSIVO FONDO CASSA
'========================================================
Public Sub RicalcolaFondoCassaProgressivo()
 On Error GoTo EH

 Dim db As DAO.Database
 Dim rs As DAO.Recordset
 Dim Saldo As Currency
 Dim sql As String

 Set db = CurrentDb

 sql = "SELECT ID, DifferenzaFondoCassa " & _
       "FROM t_Versamenti " & _
       "WHERE Deleted=False " & _
       "ORDER BY DataVersamento, ID;"

 Set rs = db.OpenRecordset(sql, dbOpenDynaset)

 Saldo = 0@

 Do While Not rs.EOF
  Saldo = Saldo + Nz(rs!DifferenzaFondoCassa, 0@)

  db.Execute _
   "UPDATE t_Versamenti " & _
   "SET FondoCassaProgressivo = " & Replace(CStr(Saldo), ",", ".") & " " & _
   "WHERE ID = " & rs!ID & ";", _
   dbFailOnError

  rs.MoveNext
 Loop

 rs.Close
 Set rs = Nothing
 Set db = Nothing
 Exit Sub

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Set db = Nothing
 Err.Raise Err.Number, "cVersamentiRunner.RicalcolaFondoCassaProgressivo", Err.Description
End Sub
'========================================================
' SOFT DELETE
'========================================================
Public Sub SoftDeleteById(ByVal ID As Long)
 SoftDeleteGeneric TBL, ID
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

Private Function NullIfEmptyDate(ByVal Value As Variant) As Variant
 If IsNull(Value) Then
  NullIfEmptyDate = Null
 ElseIf Nz(Value, vbNullString) = vbNullString Then
  NullIfEmptyDate = Null
 Else
  NullIfEmptyDate = Value
 End If
End Function
