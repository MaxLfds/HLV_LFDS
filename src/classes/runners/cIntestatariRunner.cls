VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIntestatariRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Intestatari"

'========================================================
' INSERT
'========================================================
Public Function Insert(ByVal x As cIntestatario) As Long
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryCreate _
  "INSERT INTO " & TBL & " (" & _
   "Denominazione, Cognome, Nome, Via, CAP, Localita, Provincia, CodiceFiscale_PartitaIva, Privato, " & _
   SqlAuditInsertFields() & _
  ") VALUES (" & _
   "[pDen], [pCog], [pNom], [pVia], [pCap], [pLoc], [pProv], [pCfPi], [pPriv], " & _
   SqlAuditInsertValues() & _
   ");", _
  "pDen", x.Denominazione, _
  "pCog", x.Cognome, _
  "pNom", x.Nome, _
  "pVia", x.Via, _
  "pCap", x.Cap, _
  "pLoc", x.Localita, _
  "pProv", x.Provincia, _
  "pCfPi", x.CodiceFiscale_PartitaIva, _
  "pPriv", x.Privato

 Insert = GetLastIdentity()

 If x.Privato Then
  UpsertPartecipanteByIntestatario x.ID, x.Cognome, x.Nome
 End If

 tx.Commit
 Exit Function

EH:
 tx.Rollback
 Err.Raise Err.Number, "cIntestatariRunner.Insert", Err.Description
End Function
'========================================================
' UPDATE
'========================================================
Public Sub Update(ByVal x As cIntestatario)
 Dim tx As New cDbTransaction
 On Error GoTo EH
 tx.BeginTrans

 ExecNonQueryEdit _
  "UPDATE " & TBL & " SET " & _
   "Denominazione=[pDen], Cognome=[pCog], Nome=[pNom], Via=[pVia], CAP=[pCap], Localita=[pLoc], Provincia=[pProv], CodiceFiscale_PartitaIva=[pCfPi], Privato=[pPriv], " & _
   SqlAuditUpdateSet() & " " & _
  "WHERE ID=[pID] AND Deleted=False;", _
   "pDen", x.Denominazione, _
   "pCog", x.Cognome, _
   "pNom", x.Nome, _
   "pVia", x.Via, _
   "pCap", x.Cap, _
   "pLoc", x.Localita, _
   "pProv", x.Provincia, _
   "pCfPi", x.CodiceFiscale_PartitaIva, _
   "pPriv", x.Privato, _
   "pID", x.ID

 If x.Privato Then
  UpsertPartecipanteByIntestatario x.ID, x.Cognome, x.Nome
 End If

 tx.Commit
 Exit Sub

EH:
 tx.Rollback
 Err.Raise Err.Number, "cIntestatariRunner.Update", Err.Description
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
' PARTECIPANTE
'========================================================
Private Sub UpsertPartecipanteByIntestatario(ByVal idIntestatario As Long, ByVal Cognome As String, ByVal Nome As String)
 Cognome = UCase$(Trim$(Nz(Cognome, "")))
 Nome = UCase$(Trim$(Nz(Nome, "")))

 If idIntestatario = 0 Then Exit Sub
 If Len(Cognome) = 0 Or Len(Nome) = 0 Then Exit Sub

 Dim NomeCompleto As String
 NomeCompleto = Trim$(Cognome & " " & Nome)

 Dim idPartecipante As Long
 idPartecipante = ExecScalarLong("SELECT TOP 1 ID FROM t_Partecipanti WHERE IdIntestatario=[pIdIntestatario] ORDER BY ID DESC;", _
  "pIdIntestatario", idIntestatario)

 If idPartecipante = 0 Then
  ExecNonQueryCreate _
   "INSERT INTO t_Partecipanti (IdIntestatario, Cognome, Nome, NomeCompleto, " & _
   SqlAuditInsertFields() & _
   ") " & _
   "VALUES ([pIdIntestatario], [pCog], [pNom], [pNomeCompleto], " & SqlAuditInsertValues() & _
   ");", _
   "pIdIntestatario", idIntestatario, "pCog", Cognome, "pNom", Nome, "pNomeCompleto", NomeCompleto
 Else
  ExecNonQueryEdit _
   "UPDATE t_Partecipanti SET Cognome=[pCog], Nome=[pNom], NomeCompleto=[pNomeCompleto], Deleted=False, DeletedAt=Null, DeletedFrom=Null, ModifiedAt=[pNow], ModifiedFrom=[pUser] " & _
   "WHERE ID=[pID];", _
   "pCog", Cognome, "pNom", Nome, "pNomeCompleto", NomeCompleto, "pID", idPartecipante
 End If
End Sub
