VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cTipoServiziRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_TipoServizi"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cTipoServizio
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cTipoServizio: Set x = New cTipoServizio
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function
'========================================================
' SEARCH SQL (per ListBox)
'========================================================
Public Function SearchSql(Optional ByVal filtro As String = vbNullString, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String
 Dim hasFilter As Boolean

 filtro = Nz(filtro, vbNullString)
 hasFilter = (Len(Trim$(filtro)) > 0)

 sql = "SELECT t.ID, t.Descrizione FROM " & TBL & " AS t WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND t.Deleted = True "
 Else
  sql = sql & "AND t.Deleted = False "
 End If

 If hasFilter Then sql = sql & "AND t.Descrizione LIKE '" & base.LikeText(filtro) & "' "

 sql = sql & "ORDER BY t.Descrizione;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cTipoServizio) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Descrizione = base.u(x.Descrizione)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "TipoServizi", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO
 If TipoServizioExists(x.Descrizione, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "TipoServizi", "DUPLICATE_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.Descrizione)
  Set Save = res
  Exit Function
 End If

 Dim run As New cTipoServiziRunner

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

 Dim run As New cTipoServiziRunner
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

 Dim run As New cTipoServiziRunner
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
Public Sub ValidazioneBase(ByVal x As cTipoServizio, ByRef outMessage As String)
 outMessage = ""
  outMessage = outMessage & VText(x.Descrizione, "Descrizione obbligatoria.")
End Sub
'========================================================
' ANTI DUPLICATO
'========================================================
Public Function TipoServizioExists(ByVal Descrizione As String, ByVal excludeId As Long) As Boolean
 Descrizione = base.u(Descrizione)

 Dim sql As String
 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE Deleted = False AND UCase(Descrizione) = Ucase([pDes]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  TipoServizioExists = base.Exists(sql, "pDes", Descrizione, "pID", excludeId)
 Else
  sql = sql & ";"
  TipoServizioExists = base.Exists(sql, "pDes", Descrizione)
 End If
End Function
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cTipoServizio)
 x.ID = Nz(rs!ID, 0)
 x.Descrizione = Nz(rs!Descrizione, vbNullString)
End Sub
