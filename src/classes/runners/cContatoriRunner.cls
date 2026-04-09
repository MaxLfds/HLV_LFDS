VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cContatoriRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Contatori"

Public Function CreaNumeroPreventivo() As String
 CreaNumeroPreventivo = CreaNumeroDocumento("PRE")
End Function

Public Function CreaNumeroPratica() As String
 CreaNumeroPratica = CreaNumeroDocumento("PRA")
End Function

Private Function CreaNumeroDocumento(ByVal TipoDocumento As String) As String
 Dim tx As New cDbTransaction
 On Error GoTo EH

 Dim anno As Long
 Dim ultimoNumero As Long
 Dim sql As String

 anno = Year(Date)

 tx.BeginTrans

 ultimoNumero = Nz(DLookup("UltimoNumero", TBL, "TipoDocumento='" & Replace(TipoDocumento, "'", "''") & "' AND Anno=" & anno & " AND Deleted=False"), 0)

 If ultimoNumero = 0 Then
  ExecNonQueryCreate _
   "INSERT INTO " & TBL & " (" & _
    "TipoDocumento, Anno, UltimoNumero, " & _
    SqlAuditInsertFields() & _
   ") VALUES (" & _
    "[pTipo], [pAnno], 1, " & _
    SqlAuditInsertValues() & _
   ");", _
   "pTipo", TipoDocumento, _
   "pAnno", anno

  ultimoNumero = 1
 Else
  ultimoNumero = ultimoNumero + 1

  ExecNonQueryCreate _
   "UPDATE " & TBL & " SET " & _
    "UltimoNumero = [pUltimo], " & _
    SqlAuditUpdateSet() & _
   " WHERE TipoDocumento = [pTipo] " & _
    " AND Anno = [pAnno] " & _
    " AND Deleted = False;", _
   "pUltimo", ultimoNumero, _
   "pTipo", TipoDocumento, _
   "pAnno", anno
 End If

 tx.Commit

 CreaNumeroDocumento = TipoDocumento & "-" & anno & "-" & Format$(ultimoNumero, "00000")
 Exit Function

EH:
 On Error Resume Next
 tx.Rollback
 Err.Raise Err.Number, "cContatoriRunner.CreaNumeroDocumento", Err.Description
End Function
