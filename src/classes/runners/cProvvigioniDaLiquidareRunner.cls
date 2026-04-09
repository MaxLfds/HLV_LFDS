VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cProvvigioniDaLiquidareRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Provvigioni_Liquidazioni"
Private Const TBL_DET As String = "t_Provvigioni_LiquidazioniDettaglio"
Private Const TBL_SEL As String = "t_Provvigioni_Selezione"
Private Const TBL_SER As String = "t_Pratica_Servizi"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cProvvigioniDaLiquidare) As Long
 Dim tx As New cDbTransaction
 Dim rs As DAO.Recordset
 Dim idDet As Long
 On Error GoTo EH
 tx.BeginTrans

 '========================================================
 ' TESTATA
 '========================================================
 ExecNonQueryCreate _
  "INSERT INTO " & TBL & _
  " (DataPartenzaDal, DataPartenzaAl, DataLiquidazione, ImportoTotale, ImportoTotaleAcconti, ImportoNetto, NumeroReport, DataInvioReport, " & _
  "NumeroFattura, DataFattura, ImportoFattura, DataPagamento, StatoLiquidazione, Note, " & SqlAuditInsertFields() & _
  ") VALUES (" & _
  "[pDal], [pAl], [pDataLiq], [pTot], [pTotAcc], [pNetto], [pNumRep], [pDataRep], [pNumFat], [pDataFat], [pImpFat], [pDataPag], [pStato], [pNote], " & SqlAuditInsertValues() & ");", _
  "pDal", x.DataPartenzaDal, "pAl", x.DataPartenzaAl, "pDataLiq", x.DataLiquidazione, "pTot", x.ImportoTotale, "pTotAcc", x.ImportoTotaleAcconti, "pNetto", x.ImportoNetto, "pNumRep", x.NumeroReport, "pDataRep", x.DataInvioReport, "pNumFat", x.NumeroFattura, "pDataFat", x.DataFattura, "pImpFat", x.ImportoFattura, "pDataPag", x.DataPagamento, "pStato", x.StatoLiquidazione, "pNote", x.Note

 Insert = GetLastIdentity()
 x.ID = Insert

 '========================================================
 ' DETTAGLI DA TABELLA SELEZIONE
 '========================================================
 Set rs = CurrentDb.OpenRecordset( _
  "SELECT ps.ID AS IdPraticaServizio, Nz(ps.CommissioneVenditore,0) AS CommissioneVenditore " & _
  "FROM " & TBL_SER & " AS ps " & _
  "INNER JOIN " & TBL_SEL & " AS sel ON sel.IdPraticaServizio = ps.ID " & _
  "WHERE ps.Deleted=False " & _
  "ORDER BY ps.ID;", dbOpenSnapshot)

 Do While Not rs.EOF

  ExecNonQueryCreate _
   "INSERT INTO " & TBL_DET & " (" & _
    "IdLiquidazione, IdPraticaServizio, CommissioneVenditore, " & _
    SqlAuditInsertFields() & _
   ") VALUES (" & _
    "[pLiq], [pPs], [pComm], " & _
    SqlAuditInsertValues() & _
   ");", _
   "pLiq", Insert, _
   "pPs", Nz(rs!idPraticaServizio, 0), _
   "pComm", Nz(rs!CommissioneVenditore, 0)

  idDet = GetLastIdentity()

  ExecNonQueryEdit _
   "UPDATE " & TBL_SER & " SET " & _
    "IdLiquidazioneDettaglio=[pDet], " & _
    SqlAuditUpdateSet() & " " & _
   "WHERE ID=[pPs] AND Deleted=False;", _
   "pDet", idDet, _
   "pPs", Nz(rs!idPraticaServizio, 0)

  rs.MoveNext
 Loop

 rs.Close
 Set rs = Nothing

 '========================================================
 ' PULIZIA SELEZIONE
 '========================================================
 CurrentDb.Execute "DELETE FROM " & TBL_SEL & ";", dbFailOnError

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 tx.Rollback
 Err.Raise Err.Number, "cProvvigioniDaLiquidareRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cProvvigioniDaLiquidare)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET DataPartenzaDal=[pDal], DataPartenzaAl=[pAl], DataLiquidazione=[pDataLiq], ImportoTotale=[pTot], ImportoTotaleAcconti=[pTotAcc], ImportoNetto=[pNetto], " & _
  "NumeroReport=[pNumRep], DataInvioReport=[pDataRep], NumeroFattura=[pNumFat], DataFattura=[pDataFat], ImportoFattura=[pImpFat], DataPagamento=[pDataPag], " & _
  "StatoLiquidazione=[pStato], Note=[pNote], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
  "pDal", x.DataPartenzaDal, "pAl", x.DataPartenzaAl, "pDataLiq", x.DataLiquidazione, "pTot", x.ImportoTotale, "pTotAcc", x.ImportoTotaleAcconti, "pNetto", x.ImportoNetto, _
  "pNumRep", x.NumeroReport, "pDataRep", x.DataInvioReport, "pNumFat", x.NumeroFattura, "pDataFat", x.DataFattura, "pImpFat", x.ImportoFattura, "pDataPag", x.DataPagamento, _
  "pStato", x.StatoLiquidazione, "pNote", x.Note, "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 tx.Rollback
 Err.Raise Err.Number, "cProvvigioniDaLiquidareRunner.Update", Err.Description
End Sub
'========================================================
' SOFT DELETE
'========================================================
Public Sub SoftDeleteById(ByVal ID As Long)
 SoftDeleteGeneric TBL, ID
End Sub

'========================================================
' RESTORE
'========================================================
Public Sub RestoreById(ByVal ID As Long)
 RestoreGeneric TBL, ID
End Sub
