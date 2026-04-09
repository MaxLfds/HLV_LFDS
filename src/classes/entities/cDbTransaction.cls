VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDbTransaction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private mWs As DAO.Workspace
Private mStarted As Boolean
Private mCommitted As Boolean

Public Sub BeginTrans()
 If mStarted Then Exit Sub
 Set mWs = DAO.DBEngine.Workspaces(0)
 mWs.BeginTrans
 mStarted = True
End Sub

Public Sub Commit()
 If Not mStarted Then Exit Sub
 If mCommitted Then Exit Sub
 mWs.CommitTrans
 mCommitted = True
 mStarted = False
End Sub

Public Sub Rollback()
 On Error Resume Next
 If mStarted And Not mCommitted Then
  mWs.Rollback
  mStarted = False
 End If
End Sub

Private Sub Class_Terminate()
 ' Se esci per errore e ti "dimentichi" il rollback: lo fa lui.
 Rollback
End Sub
