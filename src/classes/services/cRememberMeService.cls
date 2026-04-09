VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRememberMeService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Ricordami"
'========================================================
' SALVA CREDENZIALI LOCALI
'========================================================
Public Sub Save(ByVal userName As String, ByVal password As String)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ' Svuoto la tabella locale
 ExecNonQuery "DELETE * FROM " & TBL & ";"

 ' Inserisco nuovo record
 ExecNonQuery _
  "INSERT INTO " & TBL & " (NomeUtente, Password) " & _
  "VALUES ([pUser], [pPwd]);", _
  "pUser", Trim$(Nz(userName, "")), _
  "pPwd", Trim$(Nz(password, ""))

 tx.Commit
 Exit Sub

EH:
 tx.Rollback
 Err.Raise Err.Number, "cRememberMeService.Save", Err.Description
End Sub
'========================================================
' CANCELLA CREDENZIALI LOCALI
'========================================================
Public Sub Clear()
 ExecNonQuery "DELETE * FROM " & TBL & ";"
End Sub
'========================================================
' VERIFICA SE ESISTE UN RECORD
'========================================================
Public Function HasSavedCredentials() As Boolean
 HasSavedCredentials = (ExecScalarLong("SELECT COUNT(*) FROM " & TBL & ";") > 0)
End Function
'========================================================
' CARICA CREDENZIALI LOCALI
'========================================================
Public Function Load() As cUtente
 Dim rs As DAO.Recordset
 Dim base As New cRepositoryBase

 Set rs = base.OpenSnapshot("SELECT TOP 1 NomeUtente, Password FROM " & TBL & ";")

 If rs.EOF Then
  Set Load = Nothing
 Else
  Dim u As New cUtente
  u.userName = Nz(rs!NomeUtente, "")
  u.password = Nz(rs!password, "")
  Set Load = u
 End If

 rs.Close
End Function
