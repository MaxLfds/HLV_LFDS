VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cFornitoriRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Fornitori"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cFornitore
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cFornitore: Set x = New cFornitore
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

 sql = "SELECT f.ID, f.Denominazione, f.DefaultCommission FROM " & TBL & " AS f WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND f.Deleted = True "
 Else
  sql = sql & "AND f.Deleted = False "
 End If

 If hasFilter Then sql = sql & "AND f.Denominazione LIKE '" & base.LikeText(filtro) & "' "

 sql = sql & "ORDER BY f.Denominazione;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cFornitore) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Denominazione = base.u(x.Denominazione)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Fornitori", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO
 If FornitoreExists(x.Denominazione, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "Fornitori", "DUPLICATE_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.Denominazione)
  Set Save = res
  Exit Function
 End If

 Dim run As New cFornitoriRunner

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

 Dim run As New cFornitoriRunner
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

 Dim run As New cFornitoriRunner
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
Public Sub ValidazioneBase(ByVal x As cFornitore, ByRef outMessage As String)
 outMessage = ""
 outMessage = outMessage & VText(x.Denominazione, "Denominazione obbligatoria.")
 outMessage = outMessage & VCurrency(x.DefaultCommission, "Commissione non valida.", True)
End Sub
'========================================================
' ANTI DUPLICATO
'========================================================
Public Function FornitoreExists(ByVal Denominazione As String, ByVal excludeId As Long) As Boolean
 Denominazione = base.u(Denominazione)

 Dim sql As String
 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE Deleted = False AND UCase(Denominazione) = Ucase([pDen]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  FornitoreExists = base.Exists(sql, "pDen", Denominazione, "pID", excludeId)
 Else
  sql = sql & ";"
  FornitoreExists = base.Exists(sql, "pDen", Denominazione)
 End If
End Function
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cFornitore)
 x.ID = Nz(rs!ID, 0)
 x.Denominazione = Nz(rs!Denominazione, vbNullString)
 x.DefaultCommission = Nz(rs!DefaultCommission, 0@)
End Sub
