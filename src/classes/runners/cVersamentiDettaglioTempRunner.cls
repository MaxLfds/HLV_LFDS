VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cVersamentiDettaglioTempRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_VersamentiDettaglioTemp"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal utente As String, ByVal idIncasso As Long) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "INSERT INTO " & TBL & " (Utente, IdIncasso) VALUES ([pUt], [pInc]);"

 ExecNonQuery sql, _
  "pUt", UCase$(Trim$(utente)), _
  "pInc", idIncasso

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiDettaglioTempRunner.Insert", Err.Description
End Function

'========================================================
' DELETE INCASSO
'========================================================
Public Sub DeleteIncasso(ByVal utente As String, ByVal idIncasso As Long)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "DELETE FROM " & TBL & " " & _
  "WHERE Utente=[pUt] AND IdIncasso=[pInc];", _
  "pUt", UCase$(Trim$(utente)), _
  "pInc", idIncasso

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiDettaglioTempRunner.DeleteIncasso", Err.Description
End Sub

'========================================================
' CLEAR UTENTE
'========================================================
Public Sub ClearUtente(ByVal utente As String)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQuery _
  "DELETE FROM " & TBL & " WHERE Utente=[pUt];", _
  "pUt", UCase$(Trim$(utente))

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cVersamentiDettaglioTempRunner.ClearUtente", Err.Description
End Sub

