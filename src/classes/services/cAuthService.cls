VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cAuthService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private repo As New cUtentiRepo

'========================================================
' LOGIN
'========================================================
Public Function Login(ByVal userName As String, ByVal password As String) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 userName = UCase$(Trim$(Nz(userName, "")))
 password = Trim$(Nz(password, ""))

 If Len(userName) = 0 Then
  res.SetFail "Login", "USERNAME_REQUIRED", 0
  Set Login = res
  Exit Function
 End If

 If Len(password) = 0 Then
  res.SetFail "Login", "PASSWORD_REQUIRED", 0
  Set Login = res
  Exit Function
 End If

 Dim u As cUtente
 Set u = repo.GetByCredentials(userName, password)

 If u Is Nothing Then
  res.SetFail "Login", "INVALID_CREDENTIALS", 0
  Set Login = res
  Exit Function
 End If

 If Not u.Attivo Then
  res.SetFail "Login", "USER_DISABLED", u.ID
  Set Login = res
  Exit Function
 End If

' gUtenteName = u.userName
' gUtenteLivello = u.LivelloUtente
' gUtenteNomeCompleto = u.Cognome & " " & u.Nome

 res.SetOk "Login", "LOGIN_OK", u.ID
 Set Login = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", 0, Array(vbCrLf, Err.Description)
 Set Login = res
End Function
'========================================================
' LOGOUT
'========================================================
Public Sub Logout()
' gUtenteName = vbNullString
' gUserLevel = 0
End Sub
