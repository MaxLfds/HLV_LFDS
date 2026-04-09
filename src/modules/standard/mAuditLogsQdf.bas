Attribute VB_Name = "mAuditLogsQdf"
Option Compare Database
Option Explicit
'========================================================
' AUDIT LOGS per QueryDef
' Convenzione parametri:
'   [pUser] = username (da gUtenteName)
'   [pNow]  = Now()
'========================================================

Public Sub CreateLogs(ByVal qdf As DAO.QueryDef)
    SetParamSmart qdf, "pUser", UCase$(Trim$(Nz(gUtenteNomeCompleto, "")))
    SetParamSmart qdf, "pNow", Now()
End Sub

Public Sub EditLogs(ByVal qdf As DAO.QueryDef)
    SetParamSmart qdf, "pUser", UCase$(Trim$(Nz(gUtenteNomeCompleto, "")))
    SetParamSmart qdf, "pNow", Now()
End Sub

Public Sub DeleteLogs(ByVal qdf As DAO.QueryDef)
    SetParamSmart qdf, "pUser", UCase$(Trim$(Nz(gUtenteNomeCompleto, "")))
    SetParamSmart qdf, "pNow", Now()
End Sub

Public Sub RestoreLogs(ByVal qdf As DAO.QueryDef)
    SetParamSmart qdf, "pUser", UCase$(Trim$(Nz(gUtenteNomeCompleto, "")))
    SetParamSmart qdf, "pNow", Now()
End Sub
