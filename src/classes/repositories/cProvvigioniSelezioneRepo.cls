VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniSelezioneRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'Private Const TBL As String = "t_Provvigioni_Selezione"
'========================================================
' SEARCH SQL
'========================================================
'Public Function SearchSql(ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant) As String
' Dim sql As String
' sql = ""
' sql = sql & "SELECT "
'  sql = sql & "ps.ID AS IdPraticaServizio, "
'  sql = sql & "p.ID AS IdPratica, "
'  sql = sql & "p.NumeroPratica AS Numero, "
'  sql = sql & "p.NumeroDolphin AS Dolphin, "
'  sql = sql & "p.DataPartenza AS Partenza, "
'  sql = sql & "Format(Nz (ps.CommissioneVenditore, 0), '€ #,##0.00') AS Commissione, "
'  sql = sql & "Nz(ps.CommissioneVenditore, 0) As CommissioneVera "
' sql = sql & "FROM "
'  sql = sql & "("
'   sql = sql & "("
'    sql = sql & "("
'     sql = sql & "t_Pratica_Servizi As ps "
'     sql = sql & "INNER JOIN t_Pratiche AS p ON ps.IdPratica = p.ID"
'    sql = sql & ") "
'    sql = sql & "LEFT JOIN ("
'     sql = sql & "SELECT IdPratica, Sum(PrezzoVendita) As TotVendita "
'     sql = sql & "FROM t_Pratica_Servizi "
'     sql = sql & "WHERE Deleted = False "
'     sql = sql & "GROUP BY IdPratica"
'    sql = sql & ") AS s ON p.ID = s.IdPratica"
'   sql = sql & ") "
'   sql = sql & "LEFT JOIN ("
'    sql = sql & "SELECT IdPratica, Sum(Importo) As TotIncassi "
'    sql = sql & "FROM t_IncassiPratica "
'    sql = sql & "WHERE Deleted = False "
'    sql = sql & "GROUP BY IdPratica"
'   sql = sql & ") AS ic ON p.ID = ic.IdPratica"
'  sql = sql & ") "
'  sql = sql & "LEFT JOIN t_Provvigioni_Selezione AS sel ON ps.ID = sel.IdPraticaServizio "
' sql = sql & "WHERE 1=1 "
' sql = sql & "AND p.Deleted = False "
' sql = sql & "AND ps.Deleted = False "
' sql = sql & "AND p.Preventivo = False "
' sql = sql & "AND p.Completata = True "
' sql = sql & "AND Nz(ps.IdLiquidazioneDettaglio, 0) = 0 "
' sql = sql & "AND Nz (ps.CommissioneVenditore, 0) <> 0 "
' sql = sql & "AND Abs(Nz(s.TotVendita, 0) - Nz(ic.TotIncassi, 0)) < 0.01 "
' sql = sql & "AND sel.IdPraticaServizio IS NULL "

' If Not IsNull(DataPartenzaDal) And Nz(DataPartenzaDal, vbNullString) <> vbNullString Then
'  sql = sql & "AND p.DataPartenza >= #" & Format$(CDate(DataPartenzaDal), "yyyy\/mm\/dd") & "# "
' End If

' If Not IsNull(DataPartenzaAl) And Nz(DataPartenzaAl, vbNullString) <> vbNullString Then
'  sql = sql & "AND p.DataPartenza <= #" & Format$(CDate(DataPartenzaAl), "yyyy\/mm\/dd") & "# "
' End If

' sql = sql & "ORDER BY p.DataPartenza, p.NumeroPratica, ps.ID;"

' SearchSql = sql
'End Function
'========================================================
' AGGIUNGI RIGA
'========================================================
'Public Sub AddIfNotExists(ByVal idPraticaServizio As Long)
' On Error GoTo EH
' If idPraticaServizio <= 0 Then Exit Sub
' If Exists(idPraticaServizio) Then Exit Sub
' CurrentDb.Execute "INSERT INTO " & TBL & " (IdPraticaServizio) VALUES (" & idPraticaServizio & ");", dbFailOnError
' SelectByPraticaServizioId IdPraticaServizio
' Exit Sub
'EH:
' Err.Raise Err.Number, "cProvvigioniSelezioneRepo.ToggleByPraticaServizioId", Err.Description
'End Sub
'========================================================
' ELIMINA RIGA
'========================================================
'Public Sub UnselectByPraticaServizioId(ByVal idPraticaServizio As Long)
' On Error GoTo EH
' If idPraticaServizio <= 0 Then Exit Sub
' CurrentDb.Execute "DELETE FROM " & TBL & " WHERE IdPraticaServizio = " & idPraticaServizio & ";", dbFailOnError
' Exit Sub
'EH:
' Err.Raise Err.Number, "cProvvigioniSelezioneRepo.UnselectByPraticaServizioId", Err.Description
'End Sub
'========================================================
' SVUOTA TUTTO
'========================================================
'Public Sub ClearAll()
' On Error GoTo EH
' CurrentDb.Execute "DELETE FROM " & TBL & ";", dbFailOnError
' Exit Sub
'EH:
' Err.Raise Err.Number, "cProvvigioniSelezioneRepo.ClearAll", Err.Description
'End Sub
'========================================================
' VERIFICA ESISTENZA
'========================================================
'Public Function Exists(ByVal idPraticaServizio As Long) As Boolean
' Exists = (Nz(DCount("*", TBL, "IdPraticaServizio=" & idPraticaServizio), 0) > 0)
'End Function
