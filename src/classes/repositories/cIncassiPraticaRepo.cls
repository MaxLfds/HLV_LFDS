VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIncassiPraticaRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_IncassiPratica"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cIncassoPratica
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As cIncassoPratica
  Set x = New cIncassoPratica
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function

'========================================================
' SEARCH SQL
'========================================================
Public Function SearchSql(ByVal IdPratica As Long, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String

 sql = "SELECT i.ID, i.DataIncasso, m.Descrizione AS MetodoPagamento, i.Importo, " & _
       "IIf(IsNull(i.IdVersamento), 'NO', 'SI') AS Versato " & _
       "FROM (" & TBL & " AS i " & _
       "INNER JOIN t_MetodiPagamento AS m ON m.ID = i.IdMetodoPagamento) " & _
       "WHERE i.IdPratica = " & IdPratica & " "

 If IncludeDeleted Then
  sql = sql & "AND i.Deleted = True "
 Else
  sql = sql & "AND i.Deleted = False "
 End If

 sql = sql & "ORDER BY i.DataIncasso DESC, i.ID DESC;"

 SearchSql = sql
End Function

'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cIncassoPratica) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 x.Note = Trim$(Nz(x.Note, vbNullString))

 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Incassi", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 If x.idVersamento > 0 And Not x.IsNew Then
  res.SetFail "Incassi", "INCASSO_GIA_VERSATO", x.ID
  Set Save = res
  Exit Function
 End If

 Dim run As New cIncassiPraticaRunner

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

 Dim x As cIncassoPratica
 Set x = GetById(ID, False)

 If x Is Nothing Then
  res.SetFail "Incassi", "NOT_FOUND", ID
  Set DeleteById = res
  Exit Function
 End If

 If x.idVersamento > 0 Then
  res.SetFail "Incassi", "INCASSO_GIA_VERSATO", ID
  Set DeleteById = res
  Exit Function
 End If

 Dim run As New cIncassiPraticaRunner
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

 Dim run As New cIncassiPraticaRunner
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
Public Sub ValidazioneBase(ByVal x As cIncassoPratica, ByRef outMessage As String)
 outMessage = ""

 outMessage = outMessage & VLong(x.IdPratica, "Pratica obbligatoria.")

 If IsNull(x.DataIncasso) Or Nz(x.DataIncasso, vbNullString) = vbNullString Then
  outMessage = outMessage & vbCrLf & "Data incasso obbligatoria."
 End If

 If x.Importo = 0 Then outMessage = outMessage & vbCrLf & "Importo non può essere zero."

 outMessage = outMessage & VLong(x.IdMetodoPagamento, "Metodo pagamento obbligatorio.")
End Sub

'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cIncassoPratica)
 x.ID = Nz(rs!ID, 0)
 x.IdPratica = Nz(rs!IdPratica, 0)
 x.DataIncasso = rs!DataIncasso
 x.Importo = Nz(rs!Importo, 0@)
 x.IdMetodoPagamento = Nz(rs!IdMetodoPagamento, 0)
 x.idVersamento = Nz(rs!idVersamento, 0)
 x.Note = Nz(rs!NoteIncasso, vbNullString)
End Sub

