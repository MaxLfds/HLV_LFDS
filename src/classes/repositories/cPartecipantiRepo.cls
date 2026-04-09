VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPartecipantiRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Partecipanti"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cPartecipante
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cPartecipante
  Set x = New cPartecipante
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

 sql = "SELECT p.ID, p.Cognome, p.Nome FROM " & TBL & " AS p WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND p.Deleted = True "
 Else
  sql = sql & "AND p.Deleted = False "
 End If

 If hasFilter Then
  sql = sql & "AND p.Cognome LIKE '" & base.LikeText(filtro) & "' "
 End If

 sql = sql & "ORDER BY p.Cognome;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cPartecipante) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Cognome = base.u(x.Cognome)
 x.Nome = base.u(x.Nome)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Partecipanti", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO
 Dim NomeCompleto As String
 NomeCompleto = x.Cognome & " " & x.Nome

 If PartecipanteExists(NomeCompleto, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "Partecipanti", "DUPLICATE_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, NomeCompleto)
  Set Save = res
  Exit Function
 End If

 Dim run As New cPartecipantiRunner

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
Public Function DeleteById(ByVal ID As Long, ByVal userName As String) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPartecipantiRunner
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
Public Function RestoreById(ByVal ID As Long, ByVal userName As String) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPartecipantiRunner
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
Public Sub ValidazioneBase(ByVal x As cPartecipante, ByRef outMessage As String)
 outMessage = ""
 outMessage = outMessage & VText(x.Cognome, "Cognome obbligatorio.")
 outMessage = outMessage & VText(x.Nome, "Nome obbligatorio.")
End Sub
'========================================================
' ANTI DUPLICATO
'========================================================
Private Function PartecipanteExists(ByVal NomeCompleto As String, ByVal excludeId As Long) As Boolean
 Dim sql As String

 NomeCompleto = base.u(NomeCompleto)

 sql = "SELECT COUNT(*) FROM " & TBL & " WHERE Deleted=False AND UCase(Cognome & ' ' & Nome) = UCase([pNom]) "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  PartecipanteExists = base.Exists(sql, "pNom", NomeCompleto, "pID", excludeId)
 Else
  sql = sql & ";"
  PartecipanteExists = base.Exists(sql, "pNom", NomeCompleto)
 End If
End Function
'========================================================
' INSERISCI PARTECIPANTE IN PRATICA
'========================================================
Public Function InserisciInPratica(ByVal IdPratica As Long, ByVal idPartecipante As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPartecipantiRunner
 run.InserisciInPratica IdPratica, idPartecipante

 res.SetOk "Generale", "SAVE_OK", IdPratica
 Set InserisciInPratica = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", IdPratica, Array(vbCrLf, Err.Description)
 Set InserisciInPratica = res
End Function
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cPartecipante)
 x.ID = Nz(rs!ID, 0)
 x.Cognome = Nz(rs!Cognome, vbNullString)
 x.Nome = Nz(rs!Nome, 0@)
End Sub
