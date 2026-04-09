Attribute VB_Name = "mNavigationArgs"
Option Compare Database
Option Explicit

Public Const NMnew As String = "new"
Public Const NMedit As String = "edit"
Public Const NMeditPratica As String = "EditPratica"

Public Const NMidPratica As String = "IdPratica"
Public Const NMidFornitore As String = "IdFornitore"
Public Const NMidCliente As String = "IdCliente"
Public Const NMidIntestatario As String = "IdIntestatario"
Public Const NMidPartecipante As String = "IdPartecipante"
Public Const NMidServizio As String = "IdServizio"
Public Const NMIdTipoServizio As String = "IdTipoServizio"
Public Const NMIdIncasso As String = "IdIncasso"
Public Const NMIdVersamento As String = "IdVersamento"
Public Const NMidUtente As String = "IdUtente"

Public Function CreaParametri(ParamArray argomenti() As Variant) As String
 On Error GoTo EH

 Dim i As Long
 Dim res As String
 Dim lastIndex As Long

 On Error Resume Next
 lastIndex = UBound(argomenti)
 If Err.Number <> 0 Then Exit Function
 On Error GoTo EH

 If lastIndex < 0 Then Exit Function

 ' primo parametro = mode
 res = "mode=" & CStr(argomenti(0))

 ' coppie chiave/valore
 i = 1
 Do While i <= lastIndex
  If i + 1 > lastIndex Then
   Err.Raise vbObjectError + 1000, "CreaParametri", "Parametri non a coppie chiave/valore."
  End If

  res = res & ";" & CStr(argomenti(i)) & "=" & CStr(argomenti(i + 1))
  i = i + 2
 Loop

 CreaParametri = res
 Exit Function

EH:
 Err.Raise Err.Number, "mNavigationArgs.CreaParametri", Err.Description
End Function

Public Function LeggiParametro(ByVal openArgs As Variant, ByVal chiave As String, Optional ByVal defaultValue As String = vbNullString) As String
 On Error GoTo EH

 Dim testo As String
 Dim parti() As String
 Dim coppia() As String
 Dim elemento As Variant

 testo = Nz(openArgs, vbNullString)
 If Len(testo) = 0 Then
  LeggiParametro = defaultValue
  Exit Function
 End If

 parti = Split(testo, ";")

 For Each elemento In parti
  If Len(CStr(elemento)) > 0 Then
   coppia = Split(CStr(elemento), "=")
   If UBound(coppia) >= 1 Then
    If StrComp(coppia(0), chiave, vbTextCompare) = 0 Then
     LeggiParametro = coppia(1)
     Exit Function
    End If
   End If
  End If
 Next elemento

 LeggiParametro = defaultValue
 Exit Function

EH:
 LeggiParametro = defaultValue
End Function

Public Function LeggiModo(ByVal openArgs As Variant, Optional ByVal valoreDefault As String = vbNullString) As String
 LeggiModo = LeggiParametro(openArgs, "mode", valoreDefault)
End Function

Public Function EsisteParametro(ByVal openArgs As Variant, ByVal nomeParametro As String) As Boolean
 EsisteParametro = (Len(LeggiParametro(openArgs, nomeParametro)) > 0)
End Function

