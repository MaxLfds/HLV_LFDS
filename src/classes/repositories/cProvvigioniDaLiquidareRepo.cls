VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniDaLiquidareRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Provvigioni_Liquidazioni"
Private Const TBL_SEL As String = "t_Provvigioni_Selezione"
Private base As New cRepositoryBase
'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cProvvigioniDaLiquidare
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID=[pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted=False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cProvvigioniDaLiquidare
  Set x = New cProvvigioniDaLiquidare
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function
'========================================================
' SEARCH SQL
'========================================================
Public Function SearchSql(ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant) As String
 Dim sql As String
 sql = ""
 sql = sql & "SELECT "
  sql = sql & "ps.ID AS IdPraticaServizio, "
  sql = sql & "p.ID AS IdPratica, "
  sql = sql & "p.NumeroPratica AS Numero, "
  sql = sql & "p.NumeroDolphin AS Dolphin, "
  sql = sql & "p.DataPartenza AS Partenza, "
  sql = sql & "Format(Nz (ps.CommissioneVenditore, 0), '€ #,##0.00') AS Commissione, "
  sql = sql & "Nz(ps.CommissioneVenditore, 0) As CommissioneVera "
 sql = sql & "FROM "
  sql = sql & "("
   sql = sql & "("
    sql = sql & "("
     sql = sql & "t_Pratica_Servizi As ps "
     sql = sql & "INNER JOIN t_Pratiche AS p ON ps.IdPratica = p.ID"
    sql = sql & ") "
    sql = sql & "LEFT JOIN ("
     sql = sql & "SELECT IdPratica, Sum(PrezzoVendita) As TotVendita "
     sql = sql & "FROM t_Pratica_Servizi "
     sql = sql & "WHERE Deleted = False "
     sql = sql & "GROUP BY IdPratica"
    sql = sql & ") AS s ON p.ID = s.IdPratica"
   sql = sql & ") "
   sql = sql & "LEFT JOIN ("
    sql = sql & "SELECT IdPratica, Sum(Importo) As TotIncassi "
    sql = sql & "FROM t_IncassiPratica "
    sql = sql & "WHERE Deleted = False "
    sql = sql & "GROUP BY IdPratica"
   sql = sql & ") AS ic ON p.ID = ic.IdPratica"
  sql = sql & ") "
  sql = sql & "LEFT JOIN t_Provvigioni_Selezione AS sel ON ps.ID = sel.IdPraticaServizio "
 sql = sql & "WHERE 1=1 "
 sql = sql & "AND p.Deleted = False "
 sql = sql & "AND ps.Deleted = False "
 sql = sql & "AND p.Preventivo = False "
 sql = sql & "AND p.Completata = True "
 sql = sql & "AND Nz(ps.IdLiquidazioneDettaglio, 0) = 0 "
 sql = sql & "AND Nz (ps.CommissioneVenditore, 0) <> 0 "
 sql = sql & "AND Abs(Nz(s.TotVendita, 0) - Nz(ic.TotIncassi, 0)) < 0.01 "
 sql = sql & "AND sel.IdPraticaServizio IS NULL "

 If Not IsNull(DataPartenzaDal) And Nz(DataPartenzaDal, vbNullString) <> vbNullString Then
  sql = sql & "AND p.DataPartenza >= #" & Format$(CDate(DataPartenzaDal), "yyyy\/mm\/dd") & "# "
 End If

 If Not IsNull(DataPartenzaAl) And Nz(DataPartenzaAl, vbNullString) <> vbNullString Then
  sql = sql & "AND p.DataPartenza <= #" & Format$(CDate(DataPartenzaAl), "yyyy\/mm\/dd") & "# "
 End If

 sql = sql & "ORDER BY p.DataPartenza, p.NumeroPratica, ps.ID;"

 SearchSql = sql
End Function
'========================================================
' AGGIUNGI RIGA
'========================================================
Public Sub AddIfNotExists(ByVal idPraticaServizio As Long)
 On Error GoTo EH
 If idPraticaServizio <= 0 Then Exit Sub
 If Exists(idPraticaServizio) Then Exit Sub
 CurrentDb.Execute "INSERT INTO " & TBL_SEL & " (IdPraticaServizio) VALUES (" & idPraticaServizio & ");", dbFailOnError
 Exit Sub
EH:
 Err.Raise Err.Number, "cProvvigioniSelezioneRepo.ToggleByPraticaServizioId", Err.Description
End Sub
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cProvvigioniDaLiquidare) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.NumeroReport = base.u(x.NumeroReport)
 x.NumeroFattura = base.u(x.NumeroFattura)
 x.Note = Trim$(Nz(x.Note, vbNullString))

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Provvigioni", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' CONTROLLO RIGHE SELEZIONATE
 If Nz(DCount("*", TBL_SEL), 0) = 0 Then
  res.SetFail "Provvigioni", "NESSUNA_RIGA_SELEZIONATA", x.ID
  Set Save = res
  Exit Function
 End If

 Dim run As New cProvvigioniDaLiquidareRunner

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

 Dim run As New cProvvigioniDaLiquidareRunner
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

 Dim run As New cProvvigioniDaLiquidareRunner
 run.RestoreById ID

 res.SetOk "Generale", "RESTORE_OK", ID
 Set RestoreById = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", ID, Array(vbCrLf, Err.Description)
 Set RestoreById = res
End Function
'========================================================
' ELIMINA RIGA
'========================================================
Public Sub UnselectByPraticaServizioId(ByVal idPraticaServizio As Long)
 On Error GoTo EH
 If idPraticaServizio <= 0 Then Exit Sub
 CurrentDb.Execute "DELETE FROM " & TBL_SEL & " WHERE IdPraticaServizio = " & idPraticaServizio & ";", dbFailOnError
 Exit Sub
EH:
 Err.Raise Err.Number, "cProvvigioniSelezioneRepo.UnselectByPraticaServizioId", Err.Description
End Sub
'========================================================
' SVUOTA TUTTO
'========================================================
Public Sub ClearAll()
 On Error GoTo EH
 CurrentDb.Execute "DELETE FROM " & TBL_SEL & ";", dbFailOnError
 Exit Sub
EH:
 Err.Raise Err.Number, "cProvvigioniSelezioneRepo.ClearAll", Err.Description
End Sub
'========================================================
' VERIFICA ESISTENZA
'========================================================
Public Function Exists(ByVal idPraticaServizio As Long) As Boolean
 Exists = (Nz(DCount("*", TBL_SEL, "IdPraticaServizio=" & idPraticaServizio), 0) > 0)
End Function
'========================================================
' VALIDAZIONE BASE
'========================================================
Public Sub ValidazioneBase(ByVal x As cProvvigioniDaLiquidare, ByRef outMessage As String)
 outMessage = ""

 outMessage = outMessage & VDate(x.DataPartenzaDal, "Data partenza dal obbligatoria.")
 outMessage = outMessage & VDate(x.DataPartenzaAl, "- Data partenza al obbligatoria.")
 outMessage = outMessage & VDate(x.DataLiquidazione, "- Data liquidazione obbligatoria.")

 If Not IsNull(x.DataPartenzaDal) And Not IsNull(x.DataPartenzaAl) Then
  If CDate(x.DataPartenzaDal) > CDate(x.DataPartenzaAl) Then
   outMessage = outMessage & "- L'intervallo date non è valido." & vbCrLf
 End If
 End If
End Sub
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cProvvigioniDaLiquidare)
 x.ID = Nz(rs!ID, 0)

 x.DataPartenzaDal = rs!DataPartenzaDal
 x.DataPartenzaAl = rs!DataPartenzaAl
 x.DataLiquidazione = rs!DataLiquidazione

 x.ImportoTotale = Nz(rs!ImportoTotale, 0)
 x.ImportoTotaleAcconti = Nz(rs!ImportoTotaleAcconti, 0)
 x.ImportoNetto = Nz(rs!ImportoNetto, 0)

 x.NumeroReport = Nz(rs!NumeroReport, "")
 x.DataInvioReport = rs!DataInvioReport

 x.NumeroFattura = Nz(rs!NumeroFattura, "")
 x.DataFattura = rs!DataFattura
 x.ImportoFattura = Nz(rs!ImportoFattura, 0)
 x.DataPagamento = rs!DataPagamento

 x.StatoLiquidazione = Nz(rs!StatoLiquidazione, "")
 x.Note = Nz(rs!Note, "")
End Sub




'========================================================
' CREA LIQUIDAZIONE
'========================================================
Public Function CreateFromSelection(ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant, ByVal ImportoTotale As Currency) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 If IsNull(DataPartenzaDal) Or Nz(DataPartenzaDal, vbNullString) = vbNullString Then
  res.SetFail "Provvigioni", "DATA_DAL_OBBLIGATORIA"
  Set CreateFromSelection = res
  Exit Function
 End If

 If IsNull(DataPartenzaAl) Or Nz(DataPartenzaAl, vbNullString) = vbNullString Then
  res.SetFail "Provvigioni", "DATA_AL_OBBLIGATORIA"
  Set CreateFromSelection = res
  Exit Function
 End If

 If Nz(DCount("*", "t_Provvigioni_Selezione"), 0) = 0 Then
  res.SetFail "Provvigioni", "NESSUNA_RIGA_SELEZIONATA"
  Set CreateFromSelection = res
  Exit Function
 End If

 Dim run As New cProvvigioniLiquidazioniRunner
 Set res = run.CreateFromSelection(DataPartenzaDal, DataPartenzaAl, ImportoTotale)

 Set CreateFromSelection = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", 0, Array(vbCrLf, Err.Description)
 Set CreateFromSelection = res
End Function








'========================================================
' SEARCH SQL PROVVIGIONI DA LIQUIDARE
'========================================================
'Public Function SearchSql(ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant) As String
' Dim sql As String

' sql = ""
' sql = sql & "SELECT "
' sql = sql & "IIf(Nz(sel.IdPraticaServizio,0) > 0, True, False) AS Selected, "
' sql = sql & "ps.ID AS IdPraticaServizio, "
' sql = sql & "p.ID AS IdPratica, "
' sql = sql & "p.NumeroPratica, "
' sql = sql & "p.NumeroDolphin, "
' sql = sql & "p.DataPartenza, "
' sql = sql & "Nz(ps.CommissioneVenditore,0) AS CommissioneVenditore "
' sql = sql & "FROM "
' sql = sql & "((((t_Pratica_Servizi AS ps "
' sql = sql & "INNER JOIN t_Pratiche AS p ON p.ID = ps.IdPratica) "
' sql = sql & "LEFT JOIN "
' sql = sql & "(SELECT "
' sql = sql & " IdPratica, "
' sql = sql & " Sum(PrezzoVendita) AS TotVendita "
' sql = sql & " FROM t_Pratica_Servizi "
' sql = sql & " WHERE Deleted = False "
' sql = sql & " GROUP BY IdPratica"
' sql = sql & ") AS s ON s.IdPratica = p.ID) "
' sql = sql & "LEFT JOIN "
' sql = sql & "(SELECT "
' sql = sql & " IdPratica, "
' sql = sql & " Sum(Importo) AS TotIncassi "
' sql = sql & " FROM t_IncassiPratica "
' sql = sql & " WHERE Deleted = False "
' sql = sql & " GROUP BY IdPratica"
' sql = sql & ") AS ic ON ic.IdPratica = p.ID) "
' sql = sql & "LEFT JOIN t_Provvigioni_Selezione AS sel ON sel.IdPraticaServizio = ps.ID "
' sql = sql & "WHERE 1=1 "

 '========================================================
 ' SOLO RIGHE VALIDE / LIQUIDABILI
 '========================================================
' sql = sql & "AND p.Deleted = False "
' sql = sql & "AND ps.Deleted = False "
' sql = sql & "AND p.Preventivo = False "
' sql = sql & "AND p.Completata = True "
' sql = sql & "AND p.DataPartenza < Date() "
' sql = sql & "AND Nz(ps.IdLiquidazioneDettaglio,0) = 0 "
' sql = sql & "AND Nz(ps.CommissioneVenditore,0) <> 0 "
' sql = sql & "AND (Nz(s.TotVendita,0) - Nz(ic.TotIncassi,0)) = 0 "

 '========================================================
 ' DATA PARTENZA DAL / AL
 '========================================================
' If Not IsNull(DataPartenzaDal) And Nz(DataPartenzaDal, vbNullString) <> vbNullString Then
'  sql = sql & "AND p.DataPartenza >= #" & Format$(CDate(DataPartenzaDal), "yyyy\/mm\/dd") & "# "
' End If

' If Not IsNull(DataPartenzaAl) And Nz(DataPartenzaAl, vbNullString) <> vbNullString Then
'  sql = sql & "AND p.DataPartenza <= #" & Format$(CDate(DataPartenzaAl), "yyyy\/mm\/dd") & "# "
' End If

 '========================================================
 ' ORDER BY
 '========================================================
' sql = sql & "ORDER BY p.DataPartenza, p.NumeroPratica, ps.ID;"

' SearchSql = sql
'End Function
