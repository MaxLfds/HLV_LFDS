VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cServiziRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Pratica_Servizi"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cServizio
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As cServizio
  Set x = New cServizio
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function

'========================================================
' GET BY PRATICA
'========================================================
Public Function GetByPratica(ByVal IdPratica As Long, Optional ByVal IncludeDeleted As Boolean = False) As Collection
 Dim sql As String
 Dim rs As DAO.Recordset
 Dim col As New Collection
 Dim x As cServizio

 sql = "SELECT * FROM " & TBL & " WHERE IdPratica = [pIdPratica] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 sql = sql & "ORDER BY DataInizio, ID;"

 Set rs = base.OpenSnapshot(sql, "pIdPratica", IdPratica)

 Do While Not rs.EOF
  Set x = New cServizio
  MapRecordToEntity rs, x
  col.Add x
  rs.MoveNext
 Loop

 rs.Close
 Set rs = Nothing

 Set GetByPratica = col
End Function

'========================================================
' SEARCH SQL (per ListBox/Subform)
'========================================================
Public Function SearchSql(ByVal IdPratica As Long, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String

 sql = "SELECT s.ID, s.IdPratica, s.IdFornitore, s.IdTipoServizio, " & _
       "s.DescrizioneServizio, s.DataInizio, s.DataFine, " & _
       "s.PrezzoAcquisto, s.PercentualeRicaricoApplicata, s.Margine, s.PrezzoVendita, " & _
       "s.IdRegimeCommissionaleVenditore, s.PercentualeCommissioneVenditore, " & _
       "s.CommissioneVenditore, s.CommissioneAzienda, s.Liquidato " & _
       "FROM " & TBL & " AS s " & _
       "WHERE s.IdPratica = " & IdPratica & " "

 If IncludeDeleted Then
  sql = sql & "AND s.Deleted = True "
 Else
  sql = sql & "AND s.Deleted = False "
 End If

 sql = sql & "ORDER BY s.DataInizio, s.ID;"

 SearchSql = sql
End Function

'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cServizio) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.DescrizioneServizio = base.u(x.DescrizioneServizio)
 x.NoteServizio = Trim$(Nz(x.NoteServizio, vbNullString))

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Servizi", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 Dim run As New cServiziRunner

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

 Dim run As New cServiziRunner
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

 Dim run As New cServiziRunner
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
Public Sub ValidazioneBase(ByVal x As cServizio, ByRef outMessage As String)
 outMessage = ""

 outMessage = outMessage & VLong(x.IdPratica, "Pratica obbligatoria.")
 outMessage = outMessage & VLong(x.IdFornitore, "Fornitore obbligatorio.")
 outMessage = outMessage & VLong(x.IdTipoServizio, "Tipo servizio obbligatorio.")

 If IsNull(x.DataInizio) Or Nz(x.DataInizio, vbNullString) = vbNullString Then
  outMessage = outMessage & vbCrLf & "Data inizio obbligatoria."
 End If

 If IsNull(x.DataFine) Or Nz(x.DataFine, vbNullString) = vbNullString Then
  outMessage = outMessage & vbCrLf & "Data fine obbligatoria."
 End If

 outMessage = outMessage & VCurrency(x.PrezzoAcquisto, "Prezzo acquisto obbligatorio.", False)
 outMessage = outMessage & VDouble(x.PercentualeRicaricoApplicata, "Percentuale ricarico non valida.", True)
 outMessage = outMessage & VCurrency(x.Margine, "Margine obbligatorio.", False)
 outMessage = outMessage & VCurrency(x.PrezzoVendita, "Prezzo vendita obbligatorio.", False)

 outMessage = outMessage & VLong(x.IdRegimeCommissionaleVenditore, "Regime commissionale obbligatorio.")
 outMessage = outMessage & VDouble(x.PercentualeCommissioneVenditore, "Percentuale commissione venditore non valida.", True)
 outMessage = outMessage & VCurrency(x.CommissioneVenditore, "Commissione venditore obbligatoria.", False)
 outMessage = outMessage & VCurrency(x.CommissioneAzienda, "Commissione azienda non valida.", True)

 If x.CommissioneVenditore > x.Margine Then
  outMessage = outMessage & vbCrLf & "La commissione venditore non può essere maggiore del margine."
 End If
End Sub

'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cServizio)
 x.ID = Nz(rs!ID, 0)

 x.IdPratica = Nz(rs!IdPratica, 0)
 x.IdFornitore = Nz(rs!IdFornitore, 0)
 x.IdTipoServizio = Nz(rs!IdTipoServizio, 0)

 x.DescrizioneServizio = Nz(rs!DescrizioneServizio, vbNullString)
 x.DataInizio = rs!DataInizio
 x.DataFine = rs!DataFine
 x.NoteServizio = Nz(rs!NoteServizio, vbNullString)

 x.PrezzoAcquisto = Nz(rs!PrezzoAcquisto, 0@)
 x.PercentualeRicaricoApplicata = Nz(rs!PercentualeRicaricoApplicata, 0#)
 x.Margine = Nz(rs!Margine, 0@)
 x.PrezzoVendita = Nz(rs!PrezzoVendita, 0@)

 x.IdRegimeCommissionaleVenditore = Nz(rs!IdRegimeCommissionaleVenditore, 0)
 x.PercentualeCommissioneVenditore = Nz(rs!PercentualeCommissioneVenditore, 0#)
 x.CommissioneVenditore = Nz(rs!CommissioneVenditore, 0@)
 x.CommissioneAzienda = Nz(rs!CommissioneAzienda, 0@)

 x.Liquidato = Nz(rs!Liquidato, False)
 x.IdLiquidazioneDettaglio = Nz(rs!IdLiquidazioneDettaglio, 0)
End Sub

