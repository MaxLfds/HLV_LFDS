VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRepositoryBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'========================================================
' BASE REPOSITORY
' Utility comuni per tutti i repository
'========================================================

'--------------------------------------------------------
' Normalizza testo: trim + maiuscolo + null safe
'--------------------------------------------------------
Public Function u(ByVal s As Variant) As String
 u = UCase$(Trim$(Nz(s, vbNullString)))
End Function
'--------------------------------------------------------
' Prepara testo per LIKE di Access
'--------------------------------------------------------
Public Function LikeText(ByVal s As String) As String
 LikeText = "*" & Replace(Nz(s, vbNullString), "'", "''") & "*"
End Function
'--------------------------------------------------------
' Apre un recordset snapshot con parametri
'--------------------------------------------------------
Public Function OpenSnapshot(ByVal sql As String, ParamArray nv() As Variant) As DAO.Recordset
 Dim qdf As DAO.QueryDef: Set qdf = QdfTemp(sql)
 Dim a As Variant: a = nv
 ApplyParamsLocal qdf, a
 Set OpenSnapshot = qdf.OpenRecordset(dbOpenSnapshot)
End Function
'--------------------------------------------------------
' COUNT(*)
'--------------------------------------------------------
Public Function CountOf(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef
 Dim rs As DAO.Recordset

 Set qdf = QdfTemp(sql)

 Dim a As Variant
 a = nv
 ApplyParamsLocal qdf, a

 Set rs = qdf.OpenRecordset(dbOpenSnapshot)

 If rs.EOF Then
  CountOf = 0
 Else
  CountOf = CLng(Nz(rs.Fields(0).Value, 0))
 End If

 rs.Close
End Function
'--------------------------------------------------------
' EXISTS
'--------------------------------------------------------
Public Function Exists(ByVal sql As String, ParamArray nv() As Variant) As Boolean
 Dim qdf As DAO.QueryDef
 Dim rs As DAO.Recordset

 Set qdf = QdfTemp(sql)

 Dim a As Variant
 a = nv
 ApplyParamsLocal qdf, a

 Set rs = qdf.OpenRecordset(dbOpenSnapshot)

 If rs.EOF Then
  Exists = False
 Else
  Exists = (CLng(Nz(rs.Fields(0).Value, 0)) > 0)
 End If

 rs.Close
End Function
'========================================================
' INTERNAL
'========================================================
Private Sub ApplyParamsLocal(ByVal qdf As DAO.QueryDef, ByVal nv As Variant)
 If IsEmpty(nv) Then Exit Sub

 Dim n As Long
 n = UBound(nv) - LBound(nv) + 1

 If n = 0 Then Exit Sub

 If (n Mod 2) <> 0 Then Err.Raise 5, "cRepositoryBase", "Parametri non validi (coppie nome/valore)."

 Dim i As Long
 For i = LBound(nv) To UBound(nv) Step 2
  SetParamSmart qdf, CStr(nv(i)), nv(i + 1)
 Next i
End Sub
'========================================================
' VALIDAZIONI
'========================================================
Public Sub ValidateLong(ByVal Value As Long, ByVal msg As String, ByRef outMessage As String)
 If Value = 0 Then
  outMessage = outMessage & msg & vbCrLf
 End If
End Sub
