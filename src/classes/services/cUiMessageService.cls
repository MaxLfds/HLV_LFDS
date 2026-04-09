VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cUiMessageService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' Ritorna i dettagli messaggio: True se trovato
Public Function TryGetMessage(ByVal area As String, ByVal code As String, _
                              ByRef outTitle As String, ByRef outBody As String, _
                              ByRef outIcon As VbMsgBoxStyle, ByRef outButtons As VbMsgBoxStyle) As Boolean
    Dim db As DAO.Database: Set db = CurrentDb
    Dim qdf As DAO.QueryDef
    Dim rs As DAO.Recordset
    Dim sql As String

    sql = "SELECT Title, Body, Icon, Buttons " & _
          "FROM t_UiMessages " & _
          "WHERE Area=[pArea] AND Code=[pCode] AND IsActive=True;"

    Set qdf = db.CreateQueryDef("", sql)
    qdf.Parameters("[pArea]").Value = area
    qdf.Parameters("[pCode]").Value = code

    Set rs = qdf.OpenRecordset(dbOpenSnapshot)
    If rs.EOF Then
        TryGetMessage = False
    Else
        outTitle = Nz(rs!title, vbNullString)
        outBody = Nz(rs!body, vbNullString)
        outIcon = IconFromString(Nz(rs!icon, "INFO"))
        outButtons = ButtonsFromString(Nz(rs!buttons, "OK"))
        TryGetMessage = True
    End If

    rs.Close
    Set rs = Nothing
    Set qdf = Nothing
    Set db = Nothing
End Function

' Mostra il messaggio con fallback:
' 1) (area, code)
' 2) (Generale, code)
' 3) fallback testo tecnico
Public Function Show(ByVal area As String, ByVal code As String, _
                     ParamArray args() As Variant) As VbMsgBoxResult
    Dim title As String, body As String
    Dim icon As VbMsgBoxStyle, buttons As VbMsgBoxStyle
    Dim ok As Boolean

    ok = TryGetMessage(area, code, title, body, icon, buttons)
    If Not ok Then ok = TryGetMessage("Generale", code, title, body, icon, buttons)

    If ok Then
        body = FormatBody(body, args)
        Show = MsgBox(body, buttons Or icon, title)
    Else
        ' fallback ultimo (non rompiamo mai la UI)
        Show = MsgBox("Messaggio non configurato: [" & area & ":" & code & "]", vbExclamation, "Attenzione")
    End If
End Function

' Sostituisce {0},{1}... con args(n)
Public Function FormatBody(ByVal template As String, ParamArray args() As Variant) As String
    Dim s As String: s = template
    Dim i As Long

    ' Caso: mi hanno passato un solo argomento che è un array (es. res.Args)
    If (UBound(args) = 0) Then
        If IsArray(args(0)) Then
            Dim arr As Variant: arr = args(0)
            For i = LBound(arr) To UBound(arr)
                s = Replace(s, "{" & CStr(i) & "}", CStr(arr(i)))
            Next i
            FormatBody = s
            Exit Function
        End If
    End If

    ' Caso normale: ParamArray (arg1, arg2, ...)
    For i = LBound(args) To UBound(args)
        s = Replace(s, "{" & CStr(i) & "}", CStr(args(i)))
    Next i

    FormatBody = s
End Function

' -----------------------
' Helpers Icon/Buttons
' -----------------------
Private Function IconFromString(ByVal s As String) As VbMsgBoxStyle
    Select Case UCase$(Trim$(s))
        Case "INFO": IconFromString = vbInformation
        Case "EXCLAMATION": IconFromString = vbExclamation
        Case "CRITICAL": IconFromString = vbCritical
        Case "QUESTION": IconFromString = vbQuestion
        Case Else: IconFromString = vbInformation
    End Select
End Function

Private Function ButtonsFromString(ByVal s As String) As VbMsgBoxStyle
    Select Case UCase$(Trim$(s))
        Case "OK": ButtonsFromString = vbOKOnly
        Case "OKCANCEL": ButtonsFromString = vbOKCancel
        Case "YESNO": ButtonsFromString = vbYesNo
        Case "YESNOCANCEL": ButtonsFromString = vbYesNoCancel
        Case Else: ButtonsFromString = vbOKOnly
    End Select
End Function

Public Function ShowResult(ByVal res As cOpResult, Optional ByVal defaultArea As String = "Generale") As VbMsgBoxResult
    Dim area As String, code As String
    area = Trim$(Nz(res.area, vbNullString))
    code = Trim$(Nz(res.code, vbNullString))
    If Len(area) = 0 Then area = defaultArea

    If IsArray(res.args) Then
        ShowResult = ShowWithArgs(area, code, res.args)
    Else
        ShowResult = Show(area, code)
    End If
End Function

Private Function ShowWithArgs(ByVal area As String, ByVal code As String, ByVal argsArr As Variant) As VbMsgBoxResult
    Dim title As String, body As String
    Dim icon As VbMsgBoxStyle, buttons As VbMsgBoxStyle
    Dim ok As Boolean

    ok = TryGetMessage(area, code, title, body, icon, buttons)
    If Not ok Then ok = TryGetMessage("Generale", code, title, body, icon, buttons)

    If ok Then
        body = FormatBodyFromArray(body, argsArr)
        ShowWithArgs = MsgBox(body, buttons Or icon, title)
    Else
        ShowWithArgs = MsgBox("Messaggio non configurato: [" & area & ":" & code & "]", vbExclamation, "Attenzione")
    End If
End Function

Private Function FormatBodyFromArray(ByVal template As String, ByVal argsArr As Variant) As String
    Dim s As String: s = template
    Dim i As Long

    On Error GoTo SafeExit
    For i = LBound(argsArr) To UBound(argsArr)
        s = Replace(s, "{" & CStr(i) & "}", CStr(argsArr(i)))
    Next i

SafeExit:
    FormatBodyFromArray = s
End Function

Public Function Confirm(ByVal area As String, ByVal code As String, _
                        Optional ByVal args As Variant) As Boolean
    Dim res As VbMsgBoxResult

    If IsMissing(args) Then
        res = Show(area, code)
    ElseIf IsArray(args) Then
        res = ShowWithArgs(area, code, args)
    Else
        ' se passa un singolo valore, lo impacchetto
        res = ShowWithArgs(area, code, Array(args))
    End If

    Confirm = (res = vbYes)
End Function

Public Function ConfirmResult(ByVal resObj As cOpResult, Optional ByVal defaultArea As String = "Generale") As Boolean
    Dim area As String, code As String
    area = Trim$(Nz(resObj.area, vbNullString))
    code = Trim$(Nz(resObj.code, vbNullString))
    If Len(area) = 0 Then area = defaultArea

    If IsArray(resObj.args) Then
        ConfirmResult = (ShowWithArgs(area, code, resObj.args) = vbYes)
    Else
        ConfirmResult = (Show(area, code) = vbYes)
    End If
End Function

