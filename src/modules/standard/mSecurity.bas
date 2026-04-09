Attribute VB_Name = "mSecurity"
Option Compare Database
Option Explicit

Public Enum eLivelloUtente
 luFrontOffice = 1
 luBackOffice = 2
 luAdmin = 10
End Enum

Public Const MODALITA_FULL As String = "FULL"
Public Const MODALITA_LIMITED_INCASSI_NOTE As String = "LIMITED_INCASSI_NOTE"
Public Const MODALITA_READONLY As String = "READONLY"

Public Function IsFrontOffice() As Boolean
 IsFrontOffice = (gUtenteLivello = luFrontOffice)
End Function

Public Function IsBackOffice() As Boolean
 IsBackOffice = (gUtenteLivello = luBackOffice)
End Function

Public Function IsAdmin() As Boolean
 IsAdmin = (gUtenteLivello = luAdmin)
End Function

Public Function IsAtLeast(ByVal Livello As eLivelloUtente) As Boolean
 IsAtLeast = (gUtenteLivello >= Livello)
End Function

Public Function GetModalitaPratica(ByVal p As cPratica, ByVal utenteLock As String) As String

 '========================================================
 ' ADMIN = sempre pieno accesso
 '========================================================
 If IsAdmin() Then
  GetModalitaPratica = MODALITA_FULL
  Exit Function
 End If

 '========================================================
 ' COMPLETATA = sola visualizzazione
 '========================================================
 If Nz(p.Completata, False) = True Then
  GetModalitaPratica = MODALITA_READONLY
  Exit Function
 End If

 '========================================================
 ' LOCK DA ALTRO UTENTE = sola visualizzazione
 '========================================================
 If Len(Trim$(utenteLock)) > 0 Then
  If StrComp(utenteLock, gUtenteNomeCompleto, vbTextCompare) <> 0 Then
   GetModalitaPratica = MODALITA_READONLY
   Exit Function
  End If
 End If

 '========================================================
 ' FRONT OFFICE + DOLPHIN = modifica limitata
 '========================================================
 If IsFrontOffice() Then
  If Len(Trim$(Nz(p.Dolphin, vbNullString))) > 0 Then
   GetModalitaPratica = MODALITA_LIMITED_INCASSI_NOTE
   Exit Function
  End If
 End If

 '========================================================
 ' DEFAULT
 '========================================================
 GetModalitaPratica = MODALITA_FULL

End Function
