VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private base As New cRepositoryBase

'========================================================
' SEARCH SQL PROVVIGIONI FRONT OFFICE
'========================================================
Public Function SearchSql( _
    ByVal Numero As String, _
    ByVal ricercaAnagrafica As String, ByVal cercaPartecipanti As Boolean, _
    ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant, _
    ByVal statoProvvigioneFiltro As Long, _
    ByVal soloConCommissione As Boolean) As String

 Dim sql As String

 Numero = Trim$(Nz(Numero, vbNullString))
 ricercaAnagrafica = Trim$(Nz(ricercaAnagrafica, vbNullString))

 sql = ""
 sql = sql & "SELECT * FROM ( "
 sql = sql & "SELECT "
 sql = sql & "ps.ID AS IdPraticaServizio, "
 sql = sql & "p.ID AS IdPratica, "
 sql = sql & "Nz(p.NumeroPratica, p.NumeroPreventivo) AS Numero, "
 sql = sql & "i.Denominazione AS Intestatario, "
 sql = sql & "p.Destinazione, "
 sql = sql & "p.DataPartenza, "
 sql = sql & "p.Preventivo, "
 sql = sql & "p.Completata AS Contabilizzata, "
 sql = sql & "ps.DescrizioneServizio, "
 sql = sql & "Nz(ps.CommissioneVenditore,0) AS CommissioneVenditore, "
 sql = sql & "Format(Nz(ps.CommissioneVenditore,0), '€ #,##0.00') AS CommissioneFormattato, "
 sql = sql & "IIf(p.DataPartenza < Date(), True, False) AS Partita, "
 sql = sql & "IIf(Nz(ps.IdLiquidazioneDettaglio,0) > 0, True, False) AS Liquidata, "
 sql = sql & "IIf(Nz(ps.IdLiquidazioneDettaglio,0) > 0, 'Liquidata', "
 sql = sql & "IIf(p.Preventivo = True, 'Non liquidabile', "
 sql = sql & "IIf(p.DataPartenza >= Date(), 'Non liquidabile', "
 sql = sql & "IIf((Nz(s.TotVendita,0) - Nz(ic.TotIncassi,0)) <> 0, 'Non liquidabile', "
 sql = sql & "IIf(p.Completata = False, 'Non liquidabile', 'Liquidabile'))))) AS StatoProvvigione, "
 sql = sql & "IIf(Nz(ps.IdLiquidazioneDettaglio,0) > 0, 'Già liquidata', "
 sql = sql & "IIf(p.Preventivo = True, 'Preventivo', "
 sql = sql & "IIf(p.DataPartenza >= Date(), 'Pratica non partita', "
 sql = sql & "IIf((Nz(s.TotVendita,0) - Nz(ic.TotIncassi,0)) <> 0, 'Pratica non saldata', "
 sql = sql & "IIf(p.Completata = False, 'Pratica non contabilizzata', ''))))) AS Motivo, "
 sql = sql & "ps.Deleted AS DeletedServizio, "
 sql = sql & "p.Deleted AS DeletedPratica "
 sql = sql & "FROM "
 sql = sql & "(((t_Pratica_Servizi AS ps "
 sql = sql & "INNER JOIN t_Pratiche AS p ON p.ID = ps.IdPratica) "
 sql = sql & "INNER JOIN t_Intestatari AS i ON i.ID = p.Id_Intestatario) "
 sql = sql & "LEFT JOIN "
 sql = sql & "(SELECT "
 sql = sql & " IdPratica, "
 sql = sql & " Sum(PrezzoVendita) AS TotVendita "
 sql = sql & " FROM t_Pratica_Servizi "
 sql = sql & " WHERE Deleted = False "
 sql = sql & " GROUP BY IdPratica"
 sql = sql & ") AS s "
 sql = sql & "ON s.IdPratica = p.ID) "
 sql = sql & "LEFT JOIN "
 sql = sql & "(SELECT "
 sql = sql & " IdPratica, "
 sql = sql & " Sum(Importo) AS TotIncassi "
 sql = sql & " FROM t_IncassiPratica "
 sql = sql & " WHERE Deleted = False "
 sql = sql & " GROUP BY IdPratica"
 sql = sql & ") AS ic "
 sql = sql & "ON ic.IdPratica = p.ID "
 sql = sql & ") AS q "
 sql = sql & "WHERE 1=1 "
 sql = sql & "AND q.DeletedServizio = False "
 sql = sql & "AND q.DeletedPratica = False "

 '========================================================
 ' SOLO CON COMMISSIONE
 '========================================================
 If soloConCommissione Then
  sql = sql & "AND q.CommissioneVenditore <> 0 "
 End If

 '========================================================
 ' NUMERO
 ' SE PRESENTE, HA PRIORITA' SU TUTTO
 '========================================================
 If Len(Numero) > 0 Then
  sql = sql & "AND q.Numero LIKE '" & base.LikeText(Numero) & "' "
  sql = sql & "ORDER BY q.DataPartenza DESC, q.IdPratica DESC, q.IdPraticaServizio DESC;"
  SearchSql = sql
  Exit Function
 End If

 '========================================================
 ' RICERCA ANAGRAFICA
 '========================================================
 If Len(ricercaAnagrafica) > 0 Then
  sql = sql & "AND q.Intestatario LIKE '" & base.LikeText(ricercaAnagrafica) & "' "

  If cercaPartecipanti Then
   sql = sql & "OR q.IdPratica IN ("
   sql = sql & " SELECT pp.IdPratica "
   sql = sql & " FROM t_Pratica_Partecipanti AS pp "
   sql = sql & " INNER JOIN t_Partecipanti AS pa ON pa.ID = pp.IdPartecipante "
   sql = sql & " WHERE pa.Deleted = False "
   sql = sql & " AND pa.NomeCompleto LIKE '" & base.LikeText(ricercaAnagrafica) & "'"
   sql = sql & " ) "
  End If

 End If

 '========================================================
 ' DATA PARTENZA DAL / AL
 '========================================================
 If Not IsNull(DataPartenzaDal) And Nz(DataPartenzaDal, vbNullString) <> vbNullString Then
  sql = sql & "AND q.DataPartenza >= #" & Format$(CDate(DataPartenzaDal), "yyyy\/mm\/dd") & "# "
 End If

 If Not IsNull(DataPartenzaAl) And Nz(DataPartenzaAl, vbNullString) <> vbNullString Then
  sql = sql & "AND q.DataPartenza <= #" & Format$(CDate(DataPartenzaAl), "yyyy\/mm\/dd") & "# "
 End If

 '========================================================
 ' STATO PROVVIGIONE
 '========================================================
 Select Case statoProvvigioneFiltro
  Case 1 ' Non liquidabili
   sql = sql & "AND q.StatoProvvigione = 'Non liquidabile' "
  Case 2 ' Liquidabili
   sql = sql & "AND q.StatoProvvigione = 'Liquidabile' "
  Case 3 ' Liquidate
   sql = sql & "AND q.StatoProvvigione = 'Liquidata' "
 End Select

 '========================================================
 ' ORDER BY
 '========================================================
 sql = sql & "ORDER BY q.DataPartenza DESC, q.IdPratica DESC, q.IdPraticaServizio DESC;"

 SearchSql = sql
End Function
