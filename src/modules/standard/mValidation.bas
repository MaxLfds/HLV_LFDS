Attribute VB_Name = "mValidation"
Option Compare Database
Option Explicit

'========================================================
' VALIDAZIONI CHE RITORNANO IL MESSAGGIO
'========================================================
Public Function VText(ByVal Value As String, ByVal message As String) As String
 If Len(Trim$(Nz(Value, vbNullString))) = 0 Then VText = message & vbCrLf
End Function

Public Function VLong(ByVal Value As Long, ByVal message As String) As String
 If Nz(Value, 0) = 0 Then VLong = message & vbCrLf
End Function

Public Function VDate(ByVal Value As Variant, ByVal message As String) As String
 If IsNull(Value) Or Nz(Value, 0) = 0 Or Len(Trim$(Nz(Value, vbNullString))) = 0 Then VDate = message & vbCrLf
End Function

Public Function VCap(ByVal Value As String, Optional ByVal message As String = "CAP non valido (5 cifre).") As String
 Value = Trim$(Nz(Value, vbNullString))
 If Len(Value) > 0 Then
  If (Not IsNumeric(Value)) Or Len(Value) <> 5 Then VCap = message & vbCrLf
 End If
End Function

Public Function VProvincia(ByVal Value As String, Optional ByVal message As String = "Provincia non valida.") As String
 Value = Trim$(Nz(Value, vbNullString))
 If Len(Value) > 0 Then
  If Len(Value) <> 2 Then VProvincia = message & vbCrLf
 End If
End Function

Public Function VEmail(ByVal Value As String, Optional ByVal message As String = "Email non valida.") As String
 Value = Trim$(Nz(Value, vbNullString))
 If Len(Value) > 0 Then
  If InStr(1, Value, "@") = 0 Or InStrRev(Value, ".") < InStr(1, Value, "@") Then VEmail = message & vbCrLf
 End If
End Function

Public Function VCfPiva(ByVal Value As String, Optional ByVal message As String = "Codice Fiscale / Partita IVA obbligatorio.") As String
If Len(Trim$(Nz(Value, vbNullString))) = 0 Then VCfPiva = message & vbCrLf
End Function

Public Function VCurrency(ByVal Value As Currency, ByVal message As String, Optional ByVal allowZero As Boolean = True) As String
 If allowZero Then
  If Value < 0 Then VCurrency = message & vbCrLf
 Else
  If Value <= 0 Then VCurrency = message & vbCrLf
 End If
End Function
Public Function VDouble(ByVal Value As Variant, ByVal message As String, Optional ByVal allowZero As Boolean = True) As String
 If Not IsNumeric(Value) Then
  VDouble = message & vbCrLf
  Exit Function
 End If

 Dim v As Double
 v = CDbl(Value)

 If Not allowZero Then
  If v = 0 Then
   VDouble = message & vbCrLf
   Exit Function
  End If
 End If
End Function
