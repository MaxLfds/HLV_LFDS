Attribute VB_Name = "mDbParams"
Option Compare Database
Option Explicit
'========================================================
' Parametri QueryDef - robusto
'========================================================

' Prova prima "pID", poi "[pID]" (Access varia)
Public Sub SetParamSmart(ByVal qdf As DAO.QueryDef, ByVal paramName As String, ByVal v As Variant)
 On Error GoTo TryBracket
 qdf.Parameters(paramName).Value = v
 Exit Sub

TryBracket:
 On Error GoTo Fail
 qdf.Parameters("[" & paramName & "]").Value = v
 Exit Sub

Fail:
 Err.Raise 5, "mDbParams.SetParamSmart", "Parametro non trovato nella query: " & paramName
End Sub
