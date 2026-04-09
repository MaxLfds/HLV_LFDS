VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIncassiPraticaRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_IncassiPratica"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cIncassoPratica) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "INSERT INTO " & TBL & " ("
 sql = sql & "IdPratica, DataIncasso, Importo, IdMetodoPagamento, IdVersamento, NoteIncasso, "
 sql = sql & SqlAuditInsertFields()
 sql = sql & ") VALUES ("
 sql = sql & "[pIdPratica], [pDataIncasso], [pImporto], [pIdMetodo], [pIdVersamento], [pNote], "
 sql = sql & SqlAuditInsertValues()
 sql = sql & ");"

 ExecNonQueryCreate _
  sql, _
  "pIdPratica", x.IdPratica, _
  "pDataIncasso", NullIfEmptyDate(x.DataIncasso), _
  "pImporto", x.Importo, _
  "pIdMetodo", x.IdMetodoPagamento, _
  "pIdVersamento", NullIfZero(x.idVersamento), _
  "pNote", NullIfEmpty(x.Note)

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cIncassiPraticaRunner.Insert", Err.Description
End Function

'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cIncassoPratica)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "UPDATE " & TBL & " SET "
 sql = sql & "IdPratica=[pIdPratica], "
 sql = sql & "DataIncasso=[pDataIncasso], "
 sql = sql & "Importo=[pImporto], "
 sql = sql & "IdMetodoPagamento=[pIdMetodo], "
 sql = sql & "IdVersamento=[pIdVersamento], "
 sql = sql & "NoteIncasso=[pNote], "
 sql = sql & SqlAuditUpdateSet() & " "
 sql = sql & "WHERE ID=[pID] AND Deleted=False;"

 ExecNonQueryEdit _
  sql, _
  "pIdPratica", x.IdPratica, _
  "pDataIncasso", NullIfEmptyDate(x.DataIncasso), _
  "pImporto", x.Importo, _
  "pIdMetodo", x.IdMetodoPagamento, _
  "pIdVersamento", NullIfZero(x.idVersamento), _
  "pNote", NullIfEmpty(x.Note), _
  "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cIncassiPraticaRunner.Update", Err.Description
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
' HELPERS
'========================================================
Private Function NullIfEmpty(ByVal Value As String) As Variant
 If Len(Trim$(Nz(Value, vbNullString))) = 0 Then
  NullIfEmpty = Null
 Else
  NullIfEmpty = Value
 End If
End Function

Private Function NullIfZero(ByVal Value As Long) As Variant
 If Value = 0 Then
  NullIfZero = Null
 Else
  NullIfZero = Value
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

