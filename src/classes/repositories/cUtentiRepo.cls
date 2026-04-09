VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cUtentiRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Utenti"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cUtente
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cUtente: Set x = New cUtente
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function
'========================================================
' GET BY USERNAME
'========================================================
Public Function GetByUserName(ByVal userName As String) As cUtente
 Dim sql As String
 sql = "SELECT * FROM " & TBL & " WHERE UCase(UserName)=UCase([pUser]);"

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pUser", base.u(userName))

 If rs.EOF Then
  Set GetByUserName = Nothing
 Else
  Dim x As cUtente
  Set x = New cUtente
  MapRecordToEntity rs, x
  Set GetByUserName = x
 End If

 rs.Close
End Function
'========================================================
' GET BY CREDENTIALS
'========================================================
Public Function GetByCredentials(ByVal userName As String, ByVal password As String) As cUtente
 Dim sql As String
 sql = "SELECT * FROM " & TBL & " WHERE UCase(UserName)=UCase([pUser]) AND [Password]=[pPwd];"

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pUser", base.u(userName), "pPwd", Trim$(Nz(password, "")))

 If rs.EOF Then
  Set GetByCredentials = Nothing
 Else
  Dim x As cUtente
  Set x = New cUtente
  MapRecordToEntity rs, x
  Set GetByCredentials = x
 End If

 rs.Close
End Function
'========================================================
' SEARCH SQL (per ListBox)
'========================================================
Public Function SearchSql(Optional ByVal filtro As String = vbNullString, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String
 Dim hasFilter As Boolean

 filtro = Nz(filtro, vbNullString)
 hasFilter = (Len(Trim$(filtro)) > 0)

 sql = "SELECT " & _
        "u.ID, " & _
        "u.Cognome, " & _
        "u.Nome, " & _
        "u.UserName AS Nome utente, " & _
        "iif(u.Attivo, 'Si', 'No') AS Attivo, " & _
       "FROM " & TBL & " AS u " & _
       "WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND f.Deleted = True "
 Else
  sql = sql & "AND f.Deleted = False "
 End If

 If hasFilter Then sql = sql & "AND u.Cognome LIKE '" & base.LikeText(filtro) & "' "

 sql = sql & "ORDER BY u.Cognome;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cUtente) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Cognome = base.u(x.Cognome)
 x.Nome = base.u(x.Nome)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Login", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO NOME E COGNOME
 If UtenteExists(x.Cognome, x.Nome, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "Login", "DUPLICATE_NOME_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.Cognome & " " & x.Nome)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO USERNAME
 If UserNameExists(x.userName, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "Login", "DUPLICATE_USER_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.userName)
  Set Save = res
  Exit Function
 End If


 Dim run As New cUtentiRunner

 If x.IsNew Then
  Dim newId As Long
  newId = run.Insert(x)
  res.SetOk "Generale", "SAVE_OK", newId
 Else
  run.Update x
  res.SetOk "Generale", "SAVE_OK", x.ID
 End If

 Set Save = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", x.ID, Array(vbCrLf, Err.Description)
 Set Save = res
End Function
'========================================================
' SOFT DELETE
'========================================================
Public Function DeleteById(ByVal ID As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cUtentiRunner
 run.SoftDeleteById ID

 res.SetOk "Generale", "DELETE_OK", ID
 Set DeleteById = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", ID, Array(vbCrLf, Err.Description)
 Set DeleteById = res
End Function
'========================================================
' RESTORE
'========================================================
Public Function RestoreById(ByVal ID As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cUtentiRunner
 run.RestoreById ID

 res.SetOk "Generale", "RESTORE_OK", ID
 Set RestoreById = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", ID, Array(vbCrLf, Err.Description)
 Set RestoreById = res
End Function
'========================================================
' VALIDAZIONE BASE
'========================================================
Public Sub ValidazioneBase(ByVal x As cUtente, ByRef outMessage As String)
 outMessage = ""
 outMessage = outMessage & VText(x.Cognome, "Cognome obbligatorio.")
 outMessage = outMessage & VText(x.Nome, "Nome obbligatorio.")
 outMessage = outMessage & VText(x.userName, "Nome utente obbligatorio.")
 outMessage = outMessage & VText(x.password, "Password obbligatoria.")
End Sub
'========================================================
' ANTI DUPLICATO NOME E COGNOME UTENTE
'========================================================
Public Function UtenteExists(ByVal Cognome As String, ByVal Nome As String, ByVal excludeId As Long) As Boolean
 Dim sql As String
 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE Deleted = False AND UCase(Cognome) = Ucase([pCog]) AND UCase(Nome) = UCase([pNom]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  UtenteExists = base.Exists(sql, "pCog", Cognome, "pNom", Nome, "pID", excludeId)
 Else
  sql = sql & ";"
  UtenteExists = base.Exists(sql, "pCog", Cognome, "pNom", Nome)
 End If
End Function
'========================================================
' ANTI DUPLICATO USERNAME
'========================================================
Public Function UserNameExists(ByVal userName As String, ByVal excludeId As Long) As Boolean
 Dim sql As String
 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE UCase(UserName) = UCase([pUser]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  UserNameExists = base.Exists(sql, "pUser", base.u(userName), "pID", excludeId)
 Else
  sql = sql & ";"
  UserNameExists = base.Exists(sql, "pUser", base.u(userName))
 End If
End Function
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cUtente)
 x.ID = Nz(rs!ID, 0)
 x.Cognome = Nz(rs!Cognome, vbNullString)
 x.Nome = Nz(rs!Nome, vbNullString)
 x.userName = Nz(rs!userName, vbNullString)
 x.password = Nz(rs!password, vbNullString)
 x.Livello = Nz(rs!Livello, 0)
 x.Attivo = Nz(rs!Attivo, False)
End Sub
