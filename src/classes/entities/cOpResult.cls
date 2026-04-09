VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cOpResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Public ok As Boolean
Public area As String
Public code As String
Public entityId As Long
Public args As Variant   'Array() oppure Empty

Public Sub SetOk(ByVal area As String, ByVal code As String, Optional ByVal entityId As Long = 0)
    Me.ok = True
    Me.area = area
    Me.code = code
    Me.entityId = entityId
    Me.args = Empty
End Sub

Public Sub SetFail(ByVal area As String, ByVal code As String, _
                   Optional ByVal entityId As Long = 0, _
                   Optional ByVal args As Variant)
    Me.ok = False
    Me.area = area
    Me.code = code
    Me.entityId = entityId
    If IsMissing(args) Then
        Me.args = Empty
    Else
        Me.args = args
    End If
End Sub

