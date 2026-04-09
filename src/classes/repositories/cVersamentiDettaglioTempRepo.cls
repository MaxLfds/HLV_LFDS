VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cVersamentiDettaglioTempRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_VersamentiDettaglioTemp"
Private base As New cRepositoryBase

'========================================================
' PULISCI UTENTE
'========================================================
Public Sub PulisciUtente(ByVal utente As String)
 Dim run As New cVersamentiDettaglioTempRunner
 run.ClearUtente utente
End Sub

'========================================================
' ADD INCASSO
'========================================================
Public Sub AddIncasso(ByVal utente As String, ByVal idIncasso As Long)
 If idIncasso <= 0 Then Exit Sub
 If ExistsIncasso(utente, idIncasso) Then Exit Sub

 Dim run As New cVersamentiDettaglioTempRunner
 run.Insert utente, idIncasso
End Sub

'========================================================
' REMOVE INCASSO
'========================================================
Public Sub RemoveIncasso(ByVal utente As String, ByVal idIncasso As Long)
 If idIncasso <= 0 Then Exit Sub

 Dim run As New cVersamentiDettaglioTempRunner
 run.DeleteIncasso utente, idIncasso
End Sub

'========================================================
' EXISTS INCASSO
'========================================================
Public Function ExistsIncasso(ByVal utente As String, ByVal idIncasso As Long) As Boolean
 Dim sql As String

 sql = "SELECT TOP 1 ID FROM " & TBL & " WHERE Utente=[pUt] AND IdIncasso=[pInc];"
 ExistsIncasso = base.Exists(sql, "pUt", UCase$(Trim$(utente)), "pInc", idIncasso)
End Function

'========================================================
' HA INCASSI
'========================================================
Public Function HasIncassiUtente(ByVal utente As String) As Boolean
 Dim sql As String

 sql = "SELECT TOP 1 ID FROM " & TBL & " WHERE Utente=[pUt];"
 HasIncassiUtente = base.Exists(sql, "pUt", UCase$(Trim$(utente)))
End Function

'========================================================
' TOTALE UTENTE
'========================================================
Public Function GetTotaleUtente(ByVal utente As String) As Currency
 On Error GoTo EH

 Dim sql As String
 Dim rs As DAO.Recordset

 sql = "SELECT Sum(ip.Importo) AS TotSel " & _
       "FROM t_IncassiPratica AS ip " & _
       "INNER JOIN " & TBL & " AS vt ON vt.IdIncasso = ip.ID " & _
       "WHERE vt.Utente=[pUt];"
 Set rs = base.OpenSnapshot(sql, "pUt", UCase$(Trim$(utente)))

 If rs.EOF Then
  GetTotaleUtente = 0@
 Else
  GetTotaleUtente = Nz(rs!TotSel, 0@)
 End If

 rs.Close
 Set rs = Nothing
 Exit Function

EH:
 On Error Resume Next
 If Not rs Is Nothing Then rs.Close
 Set rs = Nothing
 Err.Raise Err.Number, "cVersamentiDettaglioTempRepo.GetTotaleUtente", Err.Description
End Function

'========================================================
' SYNC DA VERSAMENTO
'========================================================
Public Sub SyncDaVersamento(ByVal utente As String, ByVal idVersamento As Long)
 On Error GoTo EH

 PulisciUtente utente

 CurrentDb.Execute _
  "INSERT INTO " & TBL & " (Utente, IdIncasso) " & _
  "SELECT '" & Replace(UCase$(Trim$(utente)), "'", "''") & "', ip.ID " & _
  "FROM t_IncassiPratica AS ip " & _
  "WHERE ip.Deleted=False AND Nz(ip.IdVersamento,0)=" & idVersamento & ";", _
  dbFailOnError

 Exit Sub

EH:
 Err.Raise Err.Number, "cVersamentiDettaglioTempRepo.SyncDaVersamento", Err.Description
End Sub

'========================================================
' SEARCH SQL DA VERSARE
'========================================================
Public Function SearchSqlDaVersare(ByVal utente As String) As String
 Dim sql As String

 sql = "SELECT " & _
       "ip.ID AS IdIncasso, " & _
       "i.Denominazione AS Intestatario, " & _
       "p.DataPartenza, " & _
       "p.Destinazione, " & _
       "ip.DataIncasso, " & _
       "ip.Importo " & _
       "FROM (((t_IncassiPratica AS ip " & _
       "INNER JOIN t_Pratiche AS p ON p.ID = ip.IdPratica) " & _
       "INNER JOIN t_Intestatari AS i ON i.ID = p.Id_Intestatario) " & _
       "INNER JOIN t_MetodiPagamento AS mp ON mp.ID = ip.IdMetodoPagamento) " & _
       "WHERE ip.Deleted=False " & _
       "AND mp.Descrizione='CONTANTI' " & _
       "AND Nz(ip.IdVersamento,0)=0 " & _
       "AND ip.ID NOT IN (" & _
       " SELECT IdIncasso FROM " & TBL & " WHERE Utente='" & Replace(UCase$(Trim$(utente)), "'", "''") & "'" & _
       ") " & _
       "ORDER BY ip.DataIncasso, ip.ID;"

 SearchSqlDaVersare = sql
End Function

'========================================================
' SEARCH SQL SELEZIONATI
'========================================================
Public Function SearchSqlSelezionati(ByVal utente As String) As String
 Dim sql As String

 sql = "SELECT " & _
       "ip.ID AS IdIncasso, " & _
       "i.Denominazione AS Intestatario, " & _
       "p.DataPartenza, " & _
       "p.Destinazione, " & _
       "ip.DataIncasso, " & _
       "ip.Importo " & _
       "FROM ((t_IncassiPratica AS ip " & _
       "INNER JOIN " & TBL & " AS vt ON vt.IdIncasso = ip.ID) " & _
       "INNER JOIN t_Pratiche AS p ON p.ID = ip.IdPratica) " & _
       "INNER JOIN t_Intestatari AS i ON i.ID = p.Id_Intestatario " & _
       "WHERE vt.Utente='" & Replace(UCase$(Trim$(utente)), "'", "''") & "' " & _
       "ORDER BY ip.DataIncasso, ip.ID;"

 SearchSqlSelezionati = sql
End Function

