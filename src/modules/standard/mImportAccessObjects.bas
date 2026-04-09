Attribute VB_Name = "mImportAccessObjects"
Option Compare Database
Option Explicit

Private Const IMPORT_ROOT As String = "\src\"

Public Sub ImportAllAccessObjects()
    On Error GoTo EH

    ImportFormsFromText
    ImportReportsFromText
    ImportQueriesFromText
    ImportMacrosFromText

    MsgBox "Import completato.", vbInformation
    Exit Sub

EH:
    MsgBox "Errore durante import: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub ImportFormsFromText()
    ImportFolderObjects CurrentProject.Path & IMPORT_ROOT & "forms\exported_txt\", acForm
End Sub

Private Sub ImportReportsFromText()
    ImportFolderObjects CurrentProject.Path & IMPORT_ROOT & "reports\", acReport
End Sub

Private Sub ImportQueriesFromText()
    ImportFolderObjects CurrentProject.Path & IMPORT_ROOT & "queries\", acQuery
End Sub

Private Sub ImportMacrosFromText()
    ImportFolderObjects CurrentProject.Path & IMPORT_ROOT & "macros\", acMacro
End Sub

Private Sub ImportFolderObjects(ByVal folderPath As String, ByVal objectType As AcObjectType)
    Dim fileName As String
    Dim objectName As String

    fileName = Dir(folderPath & "*.txt")
    Do While fileName <> ""
        objectName = Left$(fileName, Len(fileName) - 4)

        On Error Resume Next
        Application.DeleteObject objectType, objectName
        On Error GoTo 0

        Application.LoadFromText objectType, objectName, folderPath & fileName

        fileName = Dir()
    Loop
End Sub
