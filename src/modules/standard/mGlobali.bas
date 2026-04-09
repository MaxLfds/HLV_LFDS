Attribute VB_Name = "mGlobali"
Option Compare Database
Option Explicit

Public Const gUtenteName As String = "max"
'Public Const gUtenteLivello = luFrontOffice
Public Const gUtenteLivello = luAdmin
Public Const gUtenteNomeCompleto As String = "PALLOTTA MASSIMILIANO"
'Public gUtenteName As String
'Public gUtenteLivello As eLivelloUtente
'Public gUtenteNomeCompleto As String

Public Function CanApriPratica() As Boolean
 CanApriPratica = IsAtLeast(luFrontOffice)
End Function

Public Function CanModificaPratica() As Boolean
 CanModificaPratica = IsAtLeast(luBackOffice)
End Function

Public Function CanEliminaPratica() As Boolean
 CanEliminaPratica = IsAdmin()
End Function

Public Function CanGestisciUtenti() As Boolean
 CanGestisciUtenti = IsAdmin()
End Function

Public Function CanContabilizzaVersamento() As Boolean
 CanContabilizzaVersamento = IsAtLeast(luBackOffice)
End Function

Public Function LivelloUtenteToText(ByVal Livello As eLivelloUtente) As String
 Select Case Livello
  Case luFrontOffice
   LivelloUtenteToText = "FRONT OFFICE"
  Case luBackOffice
   LivelloUtenteToText = "BACK OFFICE"
  Case luAdmin
   LivelloUtenteToText = "ADMIN"
  Case Else
   LivelloUtenteToText = "SCONOSCIUTO"
 End Select
End Function

' ESEMPI
' pulsante elimina visibile solo admin
'Private Sub Form_Load()
'    Me.Elimina_cmd.Visible = CanEliminaPratica()
'End Sub
' blocco Modifica
'If Not CanModificaPratica() Then
'    ui.Show "Generale", "ACCESS_DENIED"
'    Exit Sub
'End If
' Funzione utile per mostrare il livello come testo

'Me.Livello_lbl.Caption = LivelloUtenteToText(gUserLevel)
