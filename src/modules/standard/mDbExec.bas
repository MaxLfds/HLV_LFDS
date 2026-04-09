Attribute VB_Name = "mDbExec"
Option Compare Database
Option Explicit
'========================================================
' Helpers esecuzione QueryDef temporanee
' - Parametri passati come coppie: "pID", 10, "pDen", "ABC"
' - Se una query non contiene un parametro, lo ignora
'========================================================
Public Function ExecNonQueryCreate(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef: Set qdf = QdfTemp(sql)
 Dim a As Variant: a = nv
 ApplyParams qdf, a
 CreateLogs qdf
 qdf.Execute dbFailOnError
 ExecNonQueryCreate = qdf.RecordsAffected
End Function

Public Function ExecNonQueryEdit(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef: Set qdf = QdfTemp(sql)
 Dim a As Variant: a = nv
 ApplyParams qdf, a
 EditLogs qdf
 qdf.Execute dbFailOnError
 ExecNonQueryEdit = qdf.RecordsAffected
End Function

Public Function ExecScalarLong(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef: Set qdf = QdfTemp(sql)
 Dim a As Variant: a = nv
 ApplyParams qdf, a

 Dim rs As DAO.Recordset
 Set rs = qdf.OpenRecordset(dbOpenSnapshot)

 If rs.EOF Then
  ExecScalarLong = 0
 Else
  ExecScalarLong = CLng(Nz(rs.Fields(0).Value, 0))
 End If
 rs.Close
End Function
'--------------------------------------------------------
' Applica parametri nome/valore:
' ApplyParams qdf, Array("pID",10,"pDen","ABC")  (interno)
' oppure via ParamArray
'--------------------------------------------------------
Private Sub ApplyParams(ByVal qdf As DAO.QueryDef, ByRef nv As Variant)
 If IsEmpty(nv) Then Exit Sub

 Dim n As Long
 n = UBound(nv) - LBound(nv) + 1
 If n = 0 Then Exit Sub

 If (n Mod 2) <> 0 Then
  Err.Raise 5, "mDbExec.ApplyParams", "Parametri non validi: servono coppie nome/valore."
 End If

 Dim i As Long
 For i = LBound(nv) To UBound(nv) Step 2
  SetParamSmart qdf, CStr(nv(i)), nv(i + 1)
 Next i
End Sub

Public Function ExecNonQuery(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef: Set qdf = QdfTemp(sql)
 Dim a As Variant: a = nv
 ApplyParams qdf, a
 qdf.Execute dbFailOnError
 ExecNonQuery = qdf.RecordsAffected
End Function

Public Function ExecNonQueryDelete(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef
 Set qdf = QdfTemp(sql)

 Dim a As Variant: a = nv
 ApplyParams qdf, a
 DeleteLogs qdf

 qdf.Execute dbFailOnError
 ExecNonQueryDelete = qdf.RecordsAffected
End Function

Public Function ExecNonQueryRestore(ByVal sql As String, ParamArray nv() As Variant) As Long
 Dim qdf As DAO.QueryDef
 Set qdf = QdfTemp(sql)

 Dim a As Variant: a = nv
 ApplyParams qdf, a
 RestoreLogs qdf

 qdf.Execute dbFailOnError
 ExecNonQueryRestore = qdf.RecordsAffected
End Function

Public Function ExecScalarText(ByVal sql As String, ParamArray nv() As Variant) As String
 Dim qdf As DAO.QueryDef
 Dim rs As DAO.Recordset

 Set qdf = QdfTemp(sql)

 Dim a As Variant: a = nv
 ApplyParams qdf, a

 Set rs = qdf.OpenRecordset(dbOpenSnapshot)
 If rs.EOF Then
  ExecScalarText = vbNullString
 Else
  ExecScalarText = CStr(Nz(rs.Fields(0).Value, vbNullString))
 End If
 rs.Close
End Function
