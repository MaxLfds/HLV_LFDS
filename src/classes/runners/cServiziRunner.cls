VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cServiziRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Pratica_Servizi"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cServizio) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "INSERT INTO " & TBL & " ("
 sql = sql & "IdPratica, IdFornitore, IdTipoServizio, "
 sql = sql & "DescrizioneServizio, DataInizio, DataFine, NoteServizio, "
 sql = sql & "PrezzoAcquisto, PercentualeRicaricoApplicata, PrezzoVendita, Margine, "
 sql = sql & "IdRegimeCommissionaleVenditore, PercentualeCommissioneVenditore, "
 sql = sql & "CommissioneVenditore, CommissioneAzienda, Liquidato, IdLiquidazioneDettaglio, "
 sql = sql & SqlAuditInsertFields()
 sql = sql & ") VALUES ("
 sql = sql & "[pIdPratica], [pIdFornitore], [pIdTipoServizio], "
 sql = sql & "[pDescrizione], [pDataInizio], [pDataFine], [pNote], "
 sql = sql & "[pAcquisto], [pRicarico], [pVendita], [pMargine], "
 sql = sql & "[pIdRegime], [pPercComm], "
 sql = sql & "[pCommVend], [pCommAz], [pLiquidato], [pIdLiqDett], "
 sql = sql & SqlAuditInsertValues()
 sql = sql & ");"

 ExecNonQueryCreate _
 sql, _
  "pIdPratica", x.IdPratica, _
  "pIdFornitore", x.IdFornitore, _
  "pIdTipoServizio", x.IdTipoServizio, _
  "pDescrizione", NullIfEmpty(x.DescrizioneServizio), _
  "pDataInizio", NullIfEmptyDate(x.DataInizio), _
  "pDataFine", NullIfEmptyDate(x.DataFine), _
  "pNote", NullIfEmpty(x.NoteServizio), _
  "pAcquisto", x.PrezzoAcquisto, _
  "pRicarico", x.PercentualeRicaricoApplicata, _
  "pVendita", x.PrezzoVendita, _
  "pMargine", x.Margine, _
  "pIdRegime", x.IdRegimeCommissionaleVenditore, _
  "pPercComm", x.PercentualeCommissioneVenditore, _
  "pCommVend", x.CommissioneVenditore, _
  "pCommAz", x.CommissioneAzienda, _
  "pLiquidato", x.Liquidato, _
  "pIdLiqDett", NullIfZero(x.IdLiquidazioneDettaglio)

 Insert = GetLastIdentity()

 tx.Commit
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cServiziRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cServizio)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 Dim sql As String
 sql = "UPDATE " & TBL & " SET "
 sql = sql & "IdPratica=[pIdPratica], "
 sql = sql & "IdFornitore=[pIdFornitore], "
 sql = sql & "IdTipoServizio=[pIdTipoServizio], "
 sql = sql & "DescrizioneServizio=[pDescrizione], "
 sql = sql & "DataInizio=[pDataInizio], "
 sql = sql & "DataFine=[pDataFine], "
 sql = sql & "NoteServizio=[pNote], "
 sql = sql & "PrezzoAcquisto=[pAcquisto], "
 sql = sql & "PercentualeRicaricoApplicata=[pRicarico], "
 sql = sql & "PrezzoVendita=[pVendita], "
 sql = sql & "Margine=[pMargine], "
 sql = sql & "IdRegimeCommissionaleVenditore=[pIdRegime], "
 sql = sql & "PercentualeCommissioneVenditore=[pPercComm], "
 sql = sql & "CommissioneVenditore=[pCommVend], "
 sql = sql & "CommissioneAzienda=[pCommAz], "
 sql = sql & "Liquidato=[pLiquidato], "
 sql = sql & "IdLiquidazioneDettaglio=[pIdLiqDett], "
 sql = sql & SqlAuditUpdateSet() & " "
 sql = sql & "WHERE ID=[pID] AND Deleted=False;"

 ExecNonQueryEdit sql, _
  "pIdPratica", x.IdPratica, _
  "pIdFornitore", x.IdFornitore, _
  "pIdTipoServizio", x.IdTipoServizio, _
  "pDescrizione", NullIfEmpty(x.DescrizioneServizio), _
  "pDataInizio", NullIfEmptyDate(x.DataInizio), _
  "pDataFine", NullIfEmptyDate(x.DataFine), _
  "pNote", NullIfEmpty(x.NoteServizio), _
  "pAcquisto", x.PrezzoAcquisto, _
  "pRicarico", x.PercentualeRicaricoApplicata, _
  "pVendita", x.PrezzoVendita, _
  "pMargine", x.Margine, _
  "pIdRegime", x.IdRegimeCommissionaleVenditore, _
  "pPercComm", x.PercentualeCommissioneVenditore, _
  "pCommVend", x.CommissioneVenditore, _
  "pCommAz", x.CommissioneAzienda, _
  "pLiquidato", x.Liquidato, _
  "pIdLiqDett", NullIfZero(x.IdLiquidazioneDettaglio), _
  "pID", x.ID

 tx.Commit
 Exit Sub

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cServiziRunner.Update", Err.Description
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

'========================================================
' HELPERS
'========================================================
Private Function NullIfEmpty(ByVal Value As String) As Variant
 If Len(Trim$(Nz(Value, vbNullString))) = 0 Then
  NullIfEmpty = Null
 Else
  NullIfEmpty = Value
 End If
End Function

Private Function NullIfZero(ByVal Value As Long) As Variant
 If Value = 0 Then
  NullIfZero = Null
 Else
  NullIfZero = Value
 End If
End Function

Private Function NullIfEmptyDate(ByVal Value As Variant) As Variant
 If IsNull(Value) Then
  NullIfEmptyDate = Null
 ElseIf Nz(Value, vbNullString) = vbNullString Then
  NullIfEmptyDate = Null
 Else
  NullIfEmptyDate = Value
 End If
End Function
'========================================================
' APPLICA DEFAULT FORNITORE
'--------------------------------------------------------
' 1) Legge il default ricarico dal fornitore
' 2) Lo copia nel servizio
'========================================================
Public Sub ApplicaDefaultFornitore(ByVal x As cServizio)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub
 If x.IdFornitore <= 0 Then Exit Sub

 Dim repo As New cFornitoriRepo
 Dim f As cFornitore

 Set f = repo.GetById(x.IdFornitore)

 If f Is Nothing Then Exit Sub

 x.PercentualeRicaricoApplicata = Nz(f.DefaultCommission, 0)

 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.ApplicaDefaultFornitore", Err.Description
End Sub

'========================================================
' RICALCOLA DA ACQUISTO
'--------------------------------------------------------
' 1) Calcola vendita
' 2) Calcola margine
' 3) Calcola commissioni
'========================================================
Public Sub RicalcolaDaAcquisto(ByVal x As cServizio)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub

 x.PrezzoVendita = ArrotondaValuta(x.PrezzoAcquisto * (1 + (x.PercentualeRicaricoApplicata / 100)))
 x.Margine = ArrotondaValuta(x.PrezzoVendita - x.PrezzoAcquisto)

 RicalcolaCommissioni x
 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaDaAcquisto", Err.Description
End Sub

'========================================================
' RICALCOLA DA VENDITA
'--------------------------------------------------------
' 1) Calcola acquisto
' 2) Calcola margine
' 3) Calcola commissioni
'========================================================
Public Sub RicalcolaDaVendita(ByVal x As cServizio)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub

 If (1 + (x.PercentualeRicaricoApplicata / 100)) = 0 Then Exit Sub

 x.PrezzoAcquisto = ArrotondaValuta(x.PrezzoVendita / (1 + (x.PercentualeRicaricoApplicata / 100)))
 x.Margine = ArrotondaValuta(x.PrezzoVendita - x.PrezzoAcquisto)

 RicalcolaCommissioni x
 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaDaVendita", Err.Description
End Sub

'========================================================
' RICALCOLA DA MARGINE
'--------------------------------------------------------
' 1) Se base = ACQUISTO, calcola vendita e ricarico
' 2) Se base = VENDITA, calcola acquisto e ricarico
' 3) Calcola commissioni
'========================================================
Public Sub RicalcolaDaMargine(ByVal x As cServizio, ByVal baseCalcolo As String)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub

 Select Case UCase$(Trim$(baseCalcolo))

  Case "ACQUISTO"
   x.PrezzoVendita = ArrotondaValuta(x.PrezzoAcquisto + x.Margine)

   If x.PrezzoAcquisto <> 0 Then
    x.PercentualeRicaricoApplicata = ArrotondaPercentuale((x.Margine / x.PrezzoAcquisto) * 100)
   Else
    x.PercentualeRicaricoApplicata = 0
   End If

  Case "VENDITA"
   x.PrezzoAcquisto = ArrotondaValuta(x.PrezzoVendita - x.Margine)

   If x.PrezzoAcquisto <> 0 Then
    x.PercentualeRicaricoApplicata = ArrotondaPercentuale((x.Margine / x.PrezzoAcquisto) * 100)
   Else
    x.PercentualeRicaricoApplicata = 0
   End If

 End Select

 RicalcolaCommissioni x
 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaDaMargine", Err.Description
End Sub

'========================================================
' RICALCOLA DA RICARICO
'--------------------------------------------------------
' 1) Ricalcola in base al driver passato
'========================================================
Public Sub RicalcolaDaRicarico(ByVal x As cServizio, ByVal ultimoCampo As String)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub

 Select Case UCase$(Trim$(ultimoCampo))
  Case "ACQUISTO"
   RicalcolaDaAcquisto x

  Case "VENDITA"
   RicalcolaDaVendita x

  Case "MARGINE"
   If x.PrezzoAcquisto <> 0 Then
    x.PrezzoVendita = ArrotondaValuta(x.PrezzoAcquisto * (1 + (x.PercentualeRicaricoApplicata / 100)))
    x.Margine = ArrotondaValuta(x.PrezzoVendita - x.PrezzoAcquisto)
   ElseIf x.PrezzoVendita <> 0 Then
    RicalcolaDaVendita x
   End If

   RicalcolaCommissioni x
 End Select

 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaDaRicarico", Err.Description
End Sub

'========================================================
' RICALCOLA COMMISSIONI
'--------------------------------------------------------
' 1) Legge il regime commissionale venditore
' 2) Calcola commissione venditore
' 3) Calcola commissione azienda
' 4) Se manuale, non tocca commissione venditore
'========================================================
Public Sub RicalcolaCommissioni(ByVal x As cServizio)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub
 If x.IdRegimeCommissionaleVenditore <= 0 Then Exit Sub

 Dim repo As New cRegimiCommissioneVenditoreRepo
 Dim r As cRegimeCommissioneVenditore

 Set r = repo.GetById(x.IdRegimeCommissionaleVenditore)
 If r Is Nothing Then Exit Sub

 x.PercentualeCommissioneVenditore = Nz(r.PercentualeVenditore, 0)

 If Nz(r.Manuale, False) Then
  x.CommissioneAzienda = ArrotondaValuta(x.Margine - x.CommissioneVenditore)
  Exit Sub
 End If

 x.CommissioneVenditore = ArrotondaValuta(x.Margine * (x.PercentualeCommissioneVenditore / 100))
 x.CommissioneAzienda = ArrotondaValuta(x.Margine - x.CommissioneVenditore)

 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaCommissioni", Err.Description
End Sub

'========================================================
' RICALCOLA COMMISSIONE AZIENDA DA MANUALE
'--------------------------------------------------------
' 1) Usato quando la commissione venditore è editabile
'========================================================
Public Sub RicalcolaCommissioneAzienda(ByVal x As cServizio)
 On Error GoTo EH

 If x Is Nothing Then Exit Sub

 x.CommissioneAzienda = ArrotondaValuta(x.Margine - x.CommissioneVenditore)

 Exit Sub

EH:
 Err.Raise Err.Number, "cServiziRunner.RicalcolaCommissioneAzienda", Err.Description
End Sub

'========================================================
' HELPERS CALCOLO
'========================================================
Private Function ArrotondaValuta(ByVal Value As Currency) As Currency
 ArrotondaValuta = CCur(Round(Value, 2))
End Function

Private Function ArrotondaPercentuale(ByVal Value As Double) As Double
 ArrotondaPercentuale = Round(Value, 2)
End Function
