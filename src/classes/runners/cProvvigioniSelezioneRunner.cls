VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniSelezioneRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL_LIQ As String = "t_Provvigioni_Liquidazioni"
Private Const TBL_DET As String = "t_Provvigioni_LiquidazioniDettaglio"
Private Const TBL_SEL As String = "t_Provvigioni_Selezione"
Private Const TBL_SER As String = "t_Pratica_Servizi"

Public Function CreateFromSelection(ByVal DataPartenzaDal As Variant, ByVal DataPartenzaAl As Variant) As Long
 Dim tx As New cDbTransaction
 Dim rs As DAO.Recordset
 Dim sql As String
 Dim IdLiquidazione As Long
 Dim idDettaglio As Long
 Dim idPraticaServizio As Long
 Dim importoCommissione As Currency
 Dim ImportoTotale As Currency

 On Error GoTo EH

 '========================================================
 ' VALIDAZIONI MINIME
 '========================================================
 If IsNull(DataPartenzaDal) Or Nz(DataPartenzaDal, vbNullString) = vbNullString Then
  Err.Raise vbObjectError + 1000, "cProvvigioniLiquidazioniRunner.CreateFromSelection", "DataPartenzaDal obbligatoria."
 End If

 If IsNull(DataPartenzaAl) Or Nz(DataPartenzaAl, vbNullString) = vbNullString Then
  Err.Raise vbObjectError + 1001, "cProvvigioniLiquidazioniRunner.CreateFromSelection", "DataPartenzaAl obbligatoria."
 End If

 If Nz(DCount("*", TBL_SEL), 0) = 0 Then
  Err.Raise vbObjectError + 1002, "cProvvigioniLiquidazioniRunner.CreateFromSelection", "Nessuna provvigione selezionata."
 End If

 '========================================================
 ' CALCOLO TOTALE
 '========================================================
 ImportoTotale = Nz(DSum("CommissioneVenditore", _
  "q_ProvvigioniSelezionatePerLiquidazione"), 0)

 ' Se non hai una query salvata, sotto trovi alternativa con SQL inline.

 tx.BeginTrans

 '========================================================
 ' INSERT TESTATA
 '========================================================
 ExecNonQueryCreate _
  "INSERT INTO " & TBL_LIQ & " (" & _
  "DataPartenzaDal, DataPartenzaAl, DataLiquidazione, " & _
  "ImportoTotale, ImportoTotaleAcconti, ImportoNetto, " & _
  SqlAuditInsertFields() & _
  ") VALUES (" & _
  "[pDal], [pAl], [pDataLiq], " & _
  "[pTot], [pTotAcc], [pNetto], " & _
  SqlAuditInsertValues() & _
  ");", _
  "pDal", CDate(DataPartenzaDal), _
  "pAl", CDate(DataPartenzaAl), _
  "pDataLiq", Date, _
  "pTot", ImportoTotale, _
  "pTotAcc", 0, _
  "pNetto", ImportoTotale

 IdLiquidazione = GetLastIdentity()

 '========================================================
 ' RECUPERO RIGHE SELEZIONATE
 '========================================================
 sql = ""
 sql = sql & "SELECT "
 sql = sql & "ps.ID AS IdPraticaServizio, "
 sql = sql & "Nz(ps.CommissioneVenditore,0) AS CommissioneVenditore "
 sql = sql & "FROM " & TBL_SER & " AS ps "
 sql = sql & "INNER JOIN " & TBL_SEL & " AS sel ON sel.IdPraticaServizio = ps.ID "
 sql = sql & "WHERE ps.Deleted = False "
 sql = sql & "ORDER BY ps.ID;"

 Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

 Do While Not rs.EOF

  idPraticaServizio = Nz(rs!idPraticaServizio, 0)
  importoCommissione = Nz(rs!CommissioneVenditore, 0)

  '========================================================
  ' INSERT DETTAGLIO
  '========================================================
  ExecNonQueryCreate _
   "INSERT INTO " & TBL_DET & " (" & _
   "IdLiquidazione, IdPraticaServizio, CommissioneVenditore, " & _
   SqlAuditInsertFields() & _
   ") VALUES (" & _
   "[pIdLiq], [pIdPs], [pComm], " & _
   SqlAuditInsertValues() & _
   ");", _
   "pIdLiq", IdLiquidazione, _
   "pIdPs", idPraticaServizio, _
   "pComm", importoCommissione

  idDettaglio = GetLastIdentity()

  '========================================================
  ' UPDATE SERVIZIO
  '========================================================
  ExecNonQueryCreate _
   "UPDATE " & TBL_SER & " SET " & _
   "IdLiquidazioneDettaglio = [pIdDet], " & _
   SqlAuditUpdateSet() & _
   " WHERE ID = [pIdPs];", _
   "pIdDet", idDettaglio, _
   "pIdPs", idPraticaServizio

  rs.MoveNext
 Loop

 rs.Close
 Set rs = Nothing

 '========================================================
 ' PULIZIA TABELLA SELEZIONE
 '========================================================
 ExecNonQueryCreate "DELETE FROM " & TBL_SEL & ";"

 tx.Commit

 CreateFromSelection = IdLiquidazione
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 tx.Rollback
 Err.Raise Err.Number, "cProvvigioniLiquidazioniRunner.CreateFromSelection", Err.Description
End Function

