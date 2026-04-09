VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRegimiCommissioneVenditoreRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_RegimiCommissione"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cRegimeCommissioneVenditore
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As cRegimeCommissioneVenditore
  Set x = New cRegimeCommissioneVenditore
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function

'========================================================
' SEARCH SQL
'========================================================
Public Function SearchSql(Optional ByVal filtro As String = vbNullString, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String
 Dim hasFilter As Boolean

 filtro = Nz(filtro, vbNullString)
 hasFilter = (Len(Trim$(filtro)) > 0)

 sql = "SELECT r.ID, r.Codice, r.Descrizione, r.PercentualeVenditore, r.Manuale " & _
       "FROM " & TBL & " AS r WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND r.Deleted = True "
 Else
  sql = sql & "AND r.Deleted = False "
 End If

 If hasFilter Then
  sql = sql & "AND (r.Codice LIKE '" & base.LikeText(filtro) & "' " & _
              "OR r.Descrizione LIKE '" & base.LikeText(filtro) & "') "
 End If

 sql = sql & "ORDER BY r.Codice;"

 SearchSql = sql
End Function

'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cRegimeCommissioneVenditore) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.codice = base.u(x.codice)
 x.Descrizione = base.u(x.Descrizione)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "RegimiCommissioneVenditore", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO CODICE
 If CodiceExists(x.codice, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "RegimiCommissioneVenditore", "DUPLICATE_CODE", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.codice)
  Set Save = res
  Exit Function
 End If

 Dim run As New cRegimiCommissioneVenditoreRunner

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

 Dim run As New cRegimiCommissioneVenditoreRunner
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

 Dim run As New cRegimiCommissioneVenditoreRunner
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
Public Sub ValidazioneBase(ByVal x As cRegimeCommissioneVenditore, ByRef outMessage As String)
 outMessage = ""

 outMessage = outMessage & VText(x.codice, "Codice obbligatorio.")
 outMessage = outMessage & VText(x.Descrizione, "Descrizione obbligatoria.")
 outMessage = outMessage & VDouble(x.PercentualeVenditore, "Percentuale venditore non valida.", True)

 If x.Manuale Then
  If x.PercentualeVenditore <> 0 Then
   outMessage = outMessage & vbCrLf & "Se il regime è manuale la percentuale deve essere 0."
  End If
 End If
End Sub

'========================================================
' ANTI DUPLICATO CODICE
'========================================================
Public Function CodiceExists(ByVal codice As String, ByVal excludeId As Long) As Boolean
 codice = base.u(codice)

 Dim sql As String
 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE Deleted = False AND UCase(Codice) = UCase([pCod]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  CodiceExists = base.Exists(sql, "pCod", codice, "pID", excludeId)
 Else
  sql = sql & ";"
  CodiceExists = base.Exists(sql, "pCod", codice)
 End If
End Function

'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cRegimeCommissioneVenditore)
 x.ID = Nz(rs!ID, 0)
 x.codice = Nz(rs!codice, vbNullString)
 x.Descrizione = Nz(rs!Descrizione, vbNullString)
 x.PercentualeVenditore = Nz(rs!PercentualeVenditore, 0#)
 x.Manuale = Nz(rs!Manuale, False)
End Sub

