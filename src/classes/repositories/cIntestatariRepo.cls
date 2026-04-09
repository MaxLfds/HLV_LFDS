VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cIntestatariRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Const TBL As String = "t_Intestatari"
Private base As New cRepositoryBase

'========================================================
' GET BY ID
'========================================================
Public Function GetById(ByVal ID As Long, Optional ByVal IncludeDeleted As Boolean = False) As cIntestatario
 Dim sql As String

 sql = "SELECT * FROM " & TBL & " WHERE ID=[pID] "

 If Not IncludeDeleted Then sql = sql & "AND Deleted=False "

 Dim rs As DAO.Recordset
 Set rs = base.OpenSnapshot(sql, "pID", ID)

 If rs.EOF Then
  Set GetById = Nothing
 Else
  Dim x As New cIntestatario
  Set x = New cIntestatario
  MapRecordToEntity rs, x
  Set GetById = x
 End If

 rs.Close
 Set rs = Nothing
End Function
'========================================================
' SEARCH SQL (per ListBox)
'========================================================
Public Function SearchSql(Optional ByVal filtro As String = vbNullString, Optional ByVal IncludeDeleted As Boolean = False) As String
 Dim sql As String
 Dim hasFilter As Boolean

 filtro = Nz(filtro, vbNullString)
 hasFilter = (Len(Trim$(filtro)) > 0)

 sql = "SELECT " & _
        "i.ID, " & _
        "i.Denominazione, " & _
        "(i.Via & ' - ' & i.Cap & ' ' & i.Localita & ' (' & i.Provincia & ')') AS Indirizzo, " & _
        "(i.CodiceFiscale_PartitaIva & ' ') AS [CF - PI], " & _
        "IIf(i.Privato=True, 'PRIVATO', 'DITTA') AS Tipo " & _
       "FROM " & TBL & " AS i " & _
       "WHERE 1=1 "

 If IncludeDeleted Then
  sql = sql & "AND i.Deleted=True "
 Else
  sql = sql & "AND i.Deleted=False "
 End If

 If hasFilter Then
  sql = sql & "AND i.Denominazione LIKE '" & base.LikeText(filtro) & "' "
 End If

 sql = sql & "ORDER BY i.Denominazione;"

 SearchSql = sql
End Function
'========================================================
' SAVE
'========================================================
Public Function Save(ByVal x As cIntestatario) As cOpResult
 Dim res As New cOpResult
 On Error GoTo EH

 ' NORMALIZZAZIONE
 x.Cognome = base.u(x.Cognome)
 x.Nome = base.u(x.Nome)

 ' VALIDAZIONE BASE
 Dim msg As String
 ValidazioneBase x, msg

 If Len(msg) > 0 Then
  res.SetFail "Intestatari", "VALIDATION_ERROR", x.ID, Array(vbCrLf, msg)
  Set Save = res
  Exit Function
 End If

 ' ANTI DUPLICATO
 If IntestatarioExists(x.Denominazione, IIf(x.IsNew, 0, x.ID)) Then
  res.SetFail "Intestatari", "DUPLICATE_DENOM", IIf(x.IsNew, 0, x.ID), Array(vbCrLf, x.Denominazione)
  Set Save = res
  Exit Function
 End If

 Dim run As New cIntestatariRunner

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

 Dim run As New cIntestatariRunner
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

 Dim run As New cIntestatariRunner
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
Public Sub ValidazioneBase(ByVal x As cIntestatario, ByRef outMessage As String)
 outMessage = ""

 If x.Privato Then
  outMessage = outMessage & VText(x.Cognome, "Cognome obbligatorio.")
  outMessage = outMessage & VText(x.Nome, "Nome obbligatiorio.")
 Else
  outMessage = outMessage & VText(x.Denominazione, "Denominazione obbligatoria.")
 End If

 outMessage = outMessage & VText(x.Via, "- Via obbligatoria.")
 outMessage = outMessage & VText(x.Cap, "- Cap obbligatorio.")
 outMessage = outMessage & VText(x.Localita, "- Località obbligatoria.")
 outMessage = outMessage & VText(x.Provincia, "- Provincia obbligatoria.")

 outMessage = outMessage & VCap(x.Cap)
 outMessage = outMessage & VProvincia(x.Provincia)

 outMessage = outMessage & VCfPiva(x.CodiceFiscale_PartitaIva)
End Sub
'========================================================
' ANTI DUPLICATO
'========================================================
Public Function IntestatarioExists(ByVal Denominazione As String, ByVal excludeId As Long) As Boolean
 Dim sql As String

 sql = "SELECT COUNT(*) AS Cnt FROM " & TBL & " WHERE Deleted = False AND UCase(Denominazione) = [pDen] "

 If excludeId > 0 Then
  sql = sql & "AND ID <> [pID];"
  IntestatarioExists = base.Exists(sql, "pDen", Denominazione, "pID", excludeId)
 Else
  sql = sql & ";"
  IntestatarioExists = base.Exists(sql, "pDen", Denominazione)
 End If
End Function
'========================================================
' MAPPING
'========================================================
Private Sub MapRecordToEntity(ByVal rs As DAO.Recordset, ByVal x As cIntestatario)
 x.ID = Nz(rs!ID, 0)
 x.Privato = Nz(rs!Privato, False)
 x.Denominazione = Nz(rs!Denominazione, "")
 x.Cognome = Nz(rs!Cognome, "")
 x.Nome = Nz(rs!Nome, "")
 x.Via = Nz(rs!Via, "")
 x.Cap = Nz(rs!Cap, "")
 x.Localita = Nz(rs!Localita, "")
 x.Provincia = Nz(rs!Provincia, "")
 x.CodiceFiscale_PartitaIva = Nz(rs!CodiceFiscale_PartitaIva, "")
End Sub
