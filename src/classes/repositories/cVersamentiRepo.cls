VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cVersamentiRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Versamenti"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cVersamento
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As cVersamento
  Set x = New cVersamento
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function

'========================================================
' SEARCH SQL
'========================================================
Public Function SearchSql(Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String

 sql = "SELECT " & _
       "v.ID, v.DataVersamento, v.TotaleSelezionati, v.ImportoVersato, " & _
       "v.DifferenzaFondoCassa, v.FondoCassaProgressivo, IIf(v.Contabilizzato, 'CONTABILIZZATO', 'IN ATTESA') AS [Stato], v.ApertaDaUtente " & _
       "FROM " & TBL & " AS v " & _
       "WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND v.Deleted = True "
 Else
  sql = sql & "AND v.Deleted = False "
 End If

 sql = sql & "AND v.DataVersamento > #01/01/1800# "

 sql = sql & "ORDER BY v.DataVersamento DESC, v.ID DESC;"

 SearchSql = sql
End Function

'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cVersamento) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.NoteVersamento = Trim$(Nz(x.NoteVersamento, vbNullString))
 x.ApertaDaUtente = UCase$(Trim$(Nz(x.ApertaDaUtente, vbNullString)))

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Versamenti", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 Dim run As New cVersamentiRunner
 Dim tempRepo As New cVersamentiDettaglioTempRepo

 If Not tempRepo.HasIncassiUtente(gUtenteNomeCompleto) Then
  res.SetFail "Versamenti", "NO_INCASSI_SELECTED", x.ID
  Set Save = res
  Exit Function
 End If

 If x.IsNew Then
  Dim newId As Long
  newId = run.Insert(x)
  run.AgganciaIncassiDaTemp newId, gUtenteNomeCompleto
  run.RicalcolaFondoCassaProgressivo
  res.SetOk "Generale", "SAVE_OK", newId
 Else
  run.Update x
  run.AgganciaIncassiDaTemp x.ID, gUtenteNomeCompleto
  run.RicalcolaFondoCassaProgressivo
  res.SetOk "Generale", "SAVE_OK", x.ID
 End If

 tempRepo.PulisciUtente gUtenteNomeCompleto

 Set Save = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", x.ID, Array(vbCrLf, Err.Description)
 Set Save = res
End Function

'========================================================
' SAVE APERTA DA UTENTE
'========================================================
Public Sub SaveApertaDaUtente(ByVal ID As Long, ByVal utente As String)
 Dim run As New cVersamentiRunner
 run.UpdateApertaDaUtente ID, utente
End Sub

'========================================================
' DELETE
'========================================================
Public Function DeleteById(ByVal ID As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim x As cVersamento
 Set x = GetById(ID, False)

 If x Is Nothing Then
  res.SetFail "Versamenti", "NOT_FOUND", ID
  Set DeleteById = res
  Exit Function
 End If

 If x.Contabilizzato Then
  res.SetFail "Versamenti", "DELETE_CONTABILIZZATO", ID
  Set DeleteById = res
  Exit Function
 End If

 Dim run As New cVersamentiRunner
 run.SganciaIncassi ID
 run.SoftDeleteById ID
 run.RicalcolaFondoCassaProgressivo

 res.SetOk "Generale", "DELETE_OK", ID
 Set DeleteById = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", ID, Array(vbCrLf, Err.Description)
 Set DeleteById = res
End Function
'========================================================
' VALIDAZIONE BASE
'========================================================
Public Sub ValidazioneBase(ByVal x As cVersamento, ByRef outMessage As String)
 outMessage = ""

 If IsNull(x.DataVersamento) Or Nz(x.DataVersamento, vbNullString) = vbNullString Then
  outMessage = outMessage & vbCrLf & "Data versamento obbligatoria."
 End If

 If x.TotaleSelezionati = 0 Then
  outMessage = outMessage & vbCrLf & "Totale selezionati non valido."
 End If

' outMessage = outMessage & VCurrency(x.TotaleSelezionati, "Totale selezionati non valido.", True)
' outMessage = outMessage & VCurrency(x.ImportoVersato, "Importo versato non valido.", True)
 outMessage = outMessage & VCurrency(x.DifferenzaFondoCassa, "Differenza fondo cassa non valida.", True)
End Sub
'========================================================
' FONDO CASSA PRIMA DEL VERSAMENTO
'========================================================
Public Function GetFondoCassaPrimaVersamento(ByVal DataVersamento As Variant, ByVal excludeId As Long) As Currency
 On Error GoTo EH

 Dim sql As String
 Dim rs As DAO.Recordset

 If IsNull(DataVersamento) Or Nz(DataVersamento, vbNullString) = vbNullString Then Exit Function

 sql = "SELECT TOP 1 FondoCassaProgressivo FROM t_Versamenti WHERE Deleted=False "

 If excludeId > 0 Then
  sql = sql & "AND (DataVersamento < #" & Format$(CDate(DataVersamento), "yyyy\/mm\/dd") & "# " & _
              "OR (DataVersamento = #" & Format$(CDate(DataVersamento), "yyyy\/mm\/dd") & "# AND ID < " & excludeId & ")) "
 Else
  sql = sql & "AND DataVersamento < #" & Format$(CDate(DataVersamento), "yyyy\/mm\/dd") & "# "
 End If

 sql = sql & "ORDER BY DataVersamento DESC, ID DESC;"

 Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

 If Not rs.EOF Then
  GetFondoCassaPrimaVersamento = Nz(rs!FondoCassaProgressivo, 0@)
 End If

 rs.Close
 Set rs = Nothing
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Err.Raise Err.Number, "cVersamentiRepo.GetFondoCassaPrimaVersamento", Err.Description
End Function

Public Function GetFondoCassaAttuale() As Currency
 On Error GoTo EH

 Dim sql As String
 Dim rs As DAO.Recordset

 sql = "SELECT TOP 1 FondoCassaProgressivo " & _
       "FROM " & TBL & " " & _
       "WHERE Deleted=False " & _
       "ORDER BY DataVersamento DESC, ID DESC;"

 Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

 If Not rs.EOF Then
  GetFondoCassaAttuale = Nz(rs!FondoCassaProgressivo, 0@)
 End If

 rs.Close
 Set rs = Nothing
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Err.Raise Err.Number, "cVersamentiRepo.GetFondoCassaAttuale", Err.Description
End Function

Public Function GetFondoCassaContabilizzato() As Currency
 On Error GoTo EH

 Dim sql As String
 Dim rs As DAO.Recordset

 sql = "SELECT TOP 1 FondoCassaProgressivo " & _
       "FROM " & TBL & " " & _
       "WHERE Deleted=False AND Contabilizzato=True " & _
       "ORDER BY DataVersamento DESC, ID DESC;"

 Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

 If Not rs.EOF Then
  GetFondoCassaContabilizzato = Nz(rs!FondoCassaProgressivo, 0@)
 End If

 rs.Close
 Set rs = Nothing
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Err.Raise Err.Number, "cVersamentiRepo.GetFondoCassaContabilizzato", Err.Description
End Function

'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cVersamento)
 x.ID = Nz(rs!ID, 0)
 x.DataVersamento = rs!DataVersamento
 x.TotaleSelezionati = Nz(rs!TotaleSelezionati, 0@)
 x.ImportoVersato = Nz(rs!ImportoVersato, 0@)
 x.DifferenzaFondoCassa = Nz(rs!DifferenzaFondoCassa, 0@)
 x.FondoCassaProgressivo = Nz(rs!FondoCassaProgressivo, 0@)
 x.Contabilizzato = Nz(rs!Contabilizzato, False)
 x.ApertaDaUtente = Nz(rs!ApertaDaUtente, vbNullString)
 x.NoteVersamento = Nz(rs!NoteVersamento, vbNullString)
End Sub
