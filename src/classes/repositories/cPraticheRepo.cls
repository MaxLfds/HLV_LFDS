VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPraticheRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Pratiche"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cPratica
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID = [pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted = False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cPratica: Set x = New cPratica
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function
'========================================================
' TOTALI PRATICA BY ID
'========================================================
Public Function GetTotaliPratica(ByVal IdPratica As Long) As cPraticaTotali
 Dim t As New cPraticaTotali
 On Error GoTo EH

 If IdPratica <= 0 Then
  Set GetTotaliPratica = t
  Exit Function
 End If

 Dim rs As DAO.Recordset
 Dim sql As String

 sql = ""
 sql = sql & "SELECT "
 sql = sql & "Nz (s.TotAcquisto, 0) AS TotAcquisto, "
 sql = sql & "Nz (s.TotVendita, 0) AS TotVendita, "
 sql = sql & "Nz (s.TotMargine, 0) AS TotMargine, "
 sql = sql & "Nz (s.TotCommVend, 0) AS TotCommVend, "
 sql = sql & "Nz (s.TotCommAz, 0) AS TotCommAz, "
 sql = sql & "Nz(i.TotIncassi, 0) As TotIncassi "
 sql = sql & "FROM "
 sql = sql & "("
 sql = sql & "SELECT "
 sql = sql & "IdPratica, "
 sql = sql & "Sum(PrezzoAcquisto) AS TotAcquisto, "
 sql = sql & "Sum(PrezzoVendita) AS TotVendita, "
 sql = sql & "Sum(Margine) AS TotMargine, "
 sql = sql & "Sum(CommissioneVenditore) AS TotCommVend, "
 sql = sql & "Sum(CommissioneAzienda) As TotCommAz "
 sql = sql & "FROM "
 sql = sql & "t_Pratica_Servizi "
 sql = sql & "WHERE "
 sql = sql & "Deleted = False "
 sql = sql & "AND IdPratica = [pID] "
 sql = sql & "Group BY "
 sql = sql & "idPratica"
 sql = sql & ") AS s "
 sql = sql & "LEFT JOIN ("
 sql = sql & "SELECT "
 sql = sql & "IdPratica, "
 sql = sql & "Sum(Importo) As TotIncassi "
 sql = sql & "FROM "
 sql = sql & "t_IncassiPratica "
 sql = sql & "WHERE "
 sql = sql & "Deleted = False "
 sql = sql & "AND IdPratica = [pID] "
 sql = sql & "Group BY "
 sql = sql & "idPratica"
 sql = sql & ") AS i ON s.IdPratica = i.IdPratica;"

 Set rs = base.OpenSnapshot(sql, "pID", IdPratica)

 If Not rs.EOF Then
  t.TotAcquisto = Nz(rs!TotAcquisto, 0@)
  t.TotVendita = Nz(rs!TotVendita, 0@)
  t.TotMargine = Nz(rs!TotMargine, 0@)
  t.TotCommVend = Nz(rs!TotCommVend, 0@)
  t.TotCommAz = Nz(rs!TotCommAz, 0@)
  t.TotIncassi = Nz(rs!TotIncassi, 0@)
 End If

 t.Residuo = t.TotVendita - t.TotIncassi

 rs.Close
 Set rs = Nothing

 Set GetTotaliPratica = t
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Err.Raise Err.Number, "cPraticheRunner.GetTotaliPratica", Err.Description
End Function
'========================================================
' NUMERO PARTECIPANTI BY ID
'========================================================
Public Function GetNumeroPartecipanti(ByVal IdPratica As Long) As Long
 On Error GoTo EH

 Dim sql As String

 sql = "SELECT COUNT(*) " & _
       "FROM t_Pratica_Partecipanti " & _
       "WHERE Deleted = False AND IdPratica = [pIDPratica];"

 GetNumeroPartecipanti = ExecScalarLong(sql, "pIDPratica", IdPratica)
 Exit Function

EH:
 Err.Raise Err.Number, "cPraticheRepo.GetNumeroPartecipanti", Err.Description
End Function
'========================================================
' SEARCH SQL (per ListBox)
'========================================================
Public Function SearchSql(ByVal ricercaAnagrafica As String, ByVal cercaPartecipanti As Boolean, ByVal Destinazione As String, ByVal NumeroDolphin As String, ByVal DataPartenzaDal As Variant, _
 ByVal DataPartenzaAl As Variant, ByVal completataFiltro As Long, ByVal preventivoFiltro As Long, ByVal dolphinFiltro As Long, ByVal daIncassareFiltro As Long, ByVal saldoDa As Variant, _
 ByVal saldoA As Variant, ByVal IncludeDeleted As Boolean, ByVal NumeroPratica As String) As String

 Dim sql As String

 ricercaAnagrafica = Trim$(Nz(ricercaAnagrafica, vbNullString))
 Destinazione = Trim$(Nz(Destinazione, vbNullString))
 NumeroDolphin = Trim$(Nz(NumeroDolphin, vbNullString))
 NumeroPratica = Trim$(Nz(NumeroPratica, vbNullString))

 sql = ""
 sql = sql & "SELECT * FROM ( "
 sql = sql & "SELECT "
 sql = sql & "p.ID, "
 sql = sql & "p.Deleted AS Deleted, "
 sql = sql & "i.Denominazione AS Intestatario, "
 sql = sql & "p.Destinazione, "
 sql = sql & "p.DataPartenza AS Partenza, "
 sql = sql & "Nz(p.NumeroPratica, p.NumeroPreventivo) AS Numero, "
 sql = sql & "p.NumeroDolphin AS Dolphin, "
 sql = sql & "p.Preventivo, "
 sql = sql & "IIf(p.Preventivo, 'Preventivo', 'Pratica') AS Tipo, "
 sql = sql & "p.Completata, "
 sql = sql & "IIf(p.Completata, 'Completata', 'Aperta') AS Stato, "
 sql = sql & "Nz(s.TotVendita,0) AS TotVero, "
 sql = sql & "Format(Nz (s.TotVendita, 0), '€ #,##0.00') AS Totale, "
 sql = sql & "Nz(ic.TotIncassi,0) AS IncVero, "
 sql = sql & "Format(Nz (ic.TotIncassi, 0), '€ #,##0.00') AS Incasso, "
 sql = sql & "Nz(s.TotVendita,0) - Nz(ic.TotIncassi,0) AS SalVero, "
 sql = sql & "Format(Nz(s.TotVendita, 0) - Nz (ic.TotIncassi, 0), '€ #,##0.00') AS Saldo "
 sql = sql & "FROM "
 sql = sql & "((t_Pratiche AS p "
 sql = sql & "INNER JOIN t_Intestatari AS i ON i.ID = p.Id_Intestatario) "
 sql = sql & "LEFT JOIN "
 sql = sql & "(SELECT "
 sql = sql & "IdPratica, "
 sql = sql & "Sum(PrezzoVendita) AS TotVendita "
 sql = sql & "FROM t_Pratica_Servizi "
 sql = sql & "WHERE Deleted = False "
 sql = sql & "GROUP BY IdPratica"
 sql = sql & ") AS s "
 sql = sql & "ON s.IdPratica = p.ID) "
 sql = sql & "LEFT JOIN "
 sql = sql & "(SELECT "
 sql = sql & "IdPratica, "
 sql = sql & "Sum(Importo) AS TotIncassi "
 sql = sql & "FROM t_IncassiPratica "
 sql = sql & "WHERE Deleted = False "
 sql = sql & "GROUP BY IdPratica"
 sql = sql & ") AS ic "
 sql = sql & "ON ic.IdPratica = p.ID "
 sql = sql & ") AS q "
 sql = sql & "WHERE 1=1 "

 '========================================================
 ' ELIMINATI / ATTIVI
 '========================================================
 If IncludeDeleted Then
  sql = sql & "AND q.Deleted = True "
 Else
  sql = sql & "AND q.Deleted = False "
 End If

 '========================================================
 ' NUMERO PRATICA / PREVENTIVO
 ' SE PRESENTE, HA PRIORITA' SU TUTTO
 '========================================================
 If Len(NumeroPratica) > 0 Then
  sql = sql & "AND q.Numero LIKE '" & base.LikeText(NumeroPratica) & "' "
  sql = sql & "ORDER BY q.Partenza DESC, q.ID;"
  SearchSql = sql
  Exit Function
 End If

 '========================================================
 ' RICERCA ANAGRAFICA (INTESTATARIO)
 '========================================================
 If Len(ricercaAnagrafica) > 0 Then
  sql = sql & "AND (q.Intestatario LIKE '" & base.LikeText(ricercaAnagrafica) & "' "

  If cercaPartecipanti Then
   sql = sql & "OR q.ID IN ("
   sql = sql & " SELECT pp.IdPratica "
   sql = sql & " FROM t_Pratica_Partecipanti AS pp "
   sql = sql & " INNER JOIN t_Partecipanti AS pa ON pa.ID = pp.IdPartecipante "
   sql = sql & " WHERE pa.Deleted = False "
   sql = sql & " AND pa.NomeCompleto LIKE '" & base.LikeText(ricercaAnagrafica) & "'"
   sql = sql & " ) "
  End If

  sql = sql & ") "
 End If

 '========================================================
 ' DESTINAZIONE
 '========================================================
 If Len(Destinazione) > 0 Then
  sql = sql & "AND q.Destinazione LIKE '" & base.LikeText(Destinazione) & "' "
 End If

 '========================================================
 ' NUMERO DOLPHIN TESTO
 '========================================================
 If Len(NumeroDolphin) > 0 Then
  sql = sql & "AND q.Dolphin LIKE '" & base.LikeText(NumeroDolphin) & "' "
 End If

 '========================================================
 ' DATA PARTENZA DAL / AL
 '========================================================
 If Not IsNull(DataPartenzaDal) And Nz(DataPartenzaDal, vbNullString) <> vbNullString Then
  sql = sql & "AND q.Partenza >= #" & Format$(CDate(DataPartenzaDal), "yyyy\/mm\/dd") & "# "
 End If

 If Not IsNull(DataPartenzaAl) And Nz(DataPartenzaAl, vbNullString) <> vbNullString Then
  sql = sql & "AND q.Partenza <= #" & Format$(CDate(DataPartenzaAl), "yyyy\/mm\/dd") & "# "
 End If

 '========================================================
 ' COMPLETATA
 '========================================================
 Select Case completataFiltro
  Case 2
   sql = sql & "AND q.Completata = False "
  Case 1
   sql = sql & "AND q.Completata = True "
 End Select

 '========================================================
 ' PREVENTIVO
 '========================================================
 Select Case preventivoFiltro
  Case 1
   sql = sql & "AND q.Preventivo = True "
  Case 2
   sql = sql & "AND q.Preventivo = False "
 End Select

 '========================================================
 ' DOLPHIN SI / NO
 '========================================================
 Select Case dolphinFiltro
  Case 1
   sql = sql & "AND Len(Trim(Nz(q.Dolphin,''))) > 0 "
  Case 2
   sql = sql & "AND Len(Trim(Nz(q.Dolphin,''))) = 0 "
 End Select

 '========================================================
 ' DA INCASSARE SI / NO
 '========================================================
 Select Case daIncassareFiltro
  Case 1
   sql = sql & "AND q.SalVero = 0 "
  Case 2
   sql = sql & "AND q.SalVero <> 0 "
 End Select

 '========================================================
 ' SALDO DA / A
 '========================================================
 If Not IsNull(saldoDa) And Nz(saldoDa, vbNullString) <> vbNullString Then
  sql = sql & "AND q.SalVero >= " & Replace(CStr(CCur(saldoDa)), ",", ".") & " "
 End If

 If Not IsNull(saldoA) And Nz(saldoA, vbNullString) <> vbNullString Then
  sql = sql & "AND q.SalVero <= " & Replace(CStr(CCur(saldoA)), ",", ".") & " "
 End If

 '========================================================
 ' ORDER BY
 '========================================================
 sql = sql & "ORDER BY q.Partenza DESC, q.ID;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cPratica) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Destinazione = base.u(x.Destinazione)
 x.Dolphin = base.u(x.Dolphin)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Pratiche", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 Dim run As New cPraticheRunner
 Dim runCont As New cContatoriRunner

 If x.IsNew Then

  If x.Preventivo Then
   If Len(Nz(x.NumeroPreventivo, "")) = 0 Then
    x.NumeroPreventivo = runCont.CreaNumeroPreventivo()
   End If
  Else
   If Len(Nz(x.NumeroPratica, "")) = 0 Then
    x.NumeroPratica = runCont.CreaNumeroPratica()
   End If
  End If

  Dim newId As Long
  newId = run.Insert(x)
  res.SetOk "Generale", "SAVE_OK", newId

 Else

  Dim xOld As cPratica
  Set xOld = Me.GetById(x.ID)

  If (Not xOld.Preventivo) And x.Preventivo Then
   res.SetFail "Pratiche", "INVALID_STATUS_CHANGE", x.ID
   Set Save = res
   Exit Function
  End If

  If xOld.Preventivo And (Not x.Preventivo) Then
   If Len(Nz(x.NumeroPratica, "")) = 0 Then
    x.NumeroPratica = runCont.CreaNumeroPratica()
   End If
  End If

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
' SAVE NOTE
'========================================================
Public Function SaveNote(ByVal x As cPratica) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPraticheRunner

 run.UpdateNote x
 res.SetOk "Generale", "SAVE_OK", x.ID

 Set SaveNote = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", x.ID, Array(vbCrLf, Err.Description)
 Set SaveNote = res
End Function
'========================================================
' SAVE DOLPHIN
'========================================================
Public Function SaveDolphin(ByVal x As cPratica) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPraticheRunner

 run.UpdateDolphin x
 res.SetOk "Generale", "SAVE_OK", x.ID

 Set SaveDolphin = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", x.ID, Array(vbCrLf, Err.Description)
 Set SaveDolphin = res
End Function
'========================================================
' SOFT DELETE
'========================================================
Public Function DeleteById(ByVal ID As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim x As cPratica
 Set x = GetById(ID, False)

 ' BLOCCO SE CI SONO INCASSI
 If PraticaHasIncassi(ID) Then
  res.SetFail "Pratiche", "DELETE_HAS_INCASSI", ID
  Set DeleteById = res
  Exit Function
 End If

 ' BLOCCO SE C'E' NUMERO DOLPHIN
 If Len(Trim$(Nz(x.Dolphin, vbNullString))) > 0 Then
  res.SetFail "Pratiche", "DELETE_HAS_DOLPHIN", ID
  Set DeleteById = res
  Exit Function
 End If

 ' BLOCCO SE COMPLETATA
 If Nz(x.Completata, False) = True Then
  res.SetFail "Pratiche", "DELETE_COMPLETATA", ID
  Set DeleteById = res
  Exit Function
 End If

 Dim run As New cPraticheRunner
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

 Dim run As New cPraticheRunner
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
Public Sub ValidazioneBase(ByVal x As cPratica, ByRef outMessage As String)
 outMessage = ""
 outMessage = outMessage & VLong(x.idIntestatario, "Intestatario obbligatorio.")
 outMessage = outMessage & VText(x.Destinazione, "Destinazione obbligatoria.")
 outMessage = outMessage & VDate(x.DataPartenza, "Data partenza obbligatoria.")
End Sub
'========================================================
' VALIDAZIONE DELETE
'========================================================
Public Sub VAlidazioneDelete(ByVal x As cPratica, ByRef outMessage As String)
 outMessage = ""
 outMessage = outMessage & VText(x.Dolphin, "Pratica già inserita nel gestionale, avvertire La Fabbrica dei Sogni.")
End Sub
'========================================================
' ELIMINA PARTECIPANTE DALLA PRATICA
'========================================================
Public Function EliminaPartecipante(ByVal IdPratica As Long, ByVal idPartecipante As Long) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 Dim run As New cPraticheRunner
 run.EliminaPartecipante IdPratica, idPartecipante

 res.SetOk "Generale", "DELETE_OK", IdPratica
 Set EliminaPartecipante = res
 Exit Function

EH:
 res.SetFail "Generale", "DB_ERROR", IdPratica, Array(vbCrLf, Err.Description)
 Set EliminaPartecipante = res
End Function
Public Function PraticaHasIncassi(ByVal IdPratica As Long) As Boolean
 Dim sql As String

 sql = "SELECT COUNT(*) FROM t_IncassiPratica WHERE Deleted = False AND IdPratica = [pIDPratica];"

 PraticaHasIncassi = base.Exists(sql, "pIDPratica", IdPratica)
End Function
'========================================================
' GESTISCE L'APERTA DA UTENTE
'========================================================
Public Sub SaveApertaDaUtente(ByVal ID As Long, ByVal utente As String)
 Dim run As New cPraticheRunner
 run.UpdateApertaDaUtente ID, utente
End Sub
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cPratica)
 x.ID = Nz(rs!ID, 0)
 x.idIntestatario = Nz(rs!Id_Intestatario, 0)
 x.NumeroPreventivo = Nz(rs!NumeroPreventivo, "")
 x.NumeroPratica = Nz(rs!NumeroPratica, "")
 x.DataPartenza = Nz(rs!DataPartenza)
 x.Destinazione = Nz(rs!Destinazione, "")
 x.TotalePratica = Nz(rs!TotalePratica, 0)
 x.CommissioniHlv = Nz(rs!CommissioniHlv, 0)
 x.CommissioniLfds = Nz(rs!CommissioniLfds, 0)
 x.Dolphin = Nz(rs!NumeroDolphin, "")
 x.Preventivo = Nz(rs!Preventivo, False)
 x.NotePratica = Nz(rs!NotePratica, "")
 x.ApertaDaUtente = Nz(rs!ApertaDaUtente, "")
 x.Completata = Nz(rs!Completata, False)
End Sub
