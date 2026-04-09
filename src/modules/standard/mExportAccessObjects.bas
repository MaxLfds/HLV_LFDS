Attribute VB_Name = "mExportAccessObjects"
Option Compare Database
Option Explicit

Public Sub ExportAllAccessObjects()
    On Error GoTo EH

    EnsureFolderStructure

    ExportModulesAsFiles
    ExportFormsAsText
    ExportReportsAsText
    ExportQueriesAsText
    ExportMacrosAsText
    ExportTableDefinitions
    ExportQueriesSql

    MsgBox "Export completato.", vbInformation

    Exit Sub

EH:
    MsgBox "Errore durante export: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub EnsureFolderStructure()
    Dim root As String
    root = SrcRootPath()

    CreateFolderIfMissing root
    CreateFolderIfMissing root & "forms"
    CreateFolderIfMissing root & "forms\exported_txt"
    CreateFolderIfMissing root & "forms\codebehind"
    CreateFolderIfMissing root & "reports"
    CreateFolderIfMissing root & "queries"
    CreateFolderIfMissing root & "macros"
    CreateFolderIfMissing root & "tables"
    CreateFolderIfMissing root & "classes"
    CreateFolderIfMissing root & "classes\entities"
    CreateFolderIfMissing root & "classes\repositories"
    CreateFolderIfMissing root & "classes\runners"
    CreateFolderIfMissing root & "classes\services"
    CreateFolderIfMissing root & "classes\ui"
    CreateFolderIfMissing root & "modules"
    CreateFolderIfMissing root & "modules\standard"
    CreateFolderIfMissing root & "modules\helpers"
End Sub

Private Sub CreateFolderIfMissing(ByVal folderPath As String)
    If Len(Dir(folderPath, vbDirectory)) = 0 Then
        MkDir folderPath
    End If
End Sub

Private Sub ExportModulesAsFiles()
    Dim vbComp As Object
    Dim targetPath As String
    Dim ext As String
    Dim fileName As String

    For Each vbComp In Application.VBE.ActiveVBProject.VBComponents
        Select Case vbComp.Type
            Case 1 ' Standard module
                targetPath = SrcRootPath() & "modules\standard\"
                ext = ".bas"

            Case 2 ' Class module
                targetPath = ResolveClassModuleFolder(vbComp.Name)
                ext = ".cls"

            Case 100 ' Form module
                targetPath = SrcRootPath() & "forms\codebehind\"
                ext = ".cls"

            Case Else
                targetPath = ""
        End Select

        If targetPath <> "" Then
            fileName = targetPath & vbComp.Name & ext
            Debug.Print fileName
            SafeKill fileName
            vbComp.Export fileName
        End If
    Next vbComp
End Sub

Private Function ResolveClassModuleFolder(ByVal className As String) As String
    Dim root As String
    root = SrcRootPath() & "classes\"

    Select Case True
        Case LCase$(className) Like "c*repo*"
            ResolveClassModuleFolder = root & "repositories\"

        Case LCase$(className) Like "c*runner*"
            ResolveClassModuleFolder = root & "runners\"

        Case LCase$(className) Like "c*service*"
            ResolveClassModuleFolder = root & "services\"

        Case Else
            ResolveClassModuleFolder = root & "entities\"
    End Select
End Function

Private Sub ExportFormsAsText()
    Dim ao As AccessObject
    Dim fileName As String

    For Each ao In CurrentProject.AllForms
        fileName = SrcRootPath() & "forms\exported_txt\" & ao.Name & ".txt"
        Debug.Print fileName
        SafeKill fileName
        Application.SaveAsText acForm, ao.Name, fileName
    Next ao
End Sub

Private Sub ExportReportsAsText()
    Dim ao As AccessObject
    Dim fileName As String

    For Each ao In CurrentProject.AllReports
        fileName = SrcRootPath() & "reports\" & ao.Name & ".txt"
        SafeKill fileName
        Application.SaveAsText acReport, ao.Name, fileName
    Next ao
End Sub

Private Sub ExportQueriesAsText()
    Dim ao As AccessObject
    Dim fileName As String

    For Each ao In CurrentData.AllQueries
        fileName = SrcRootPath() & "queries\" & ao.Name & ".txt"
        SafeKill fileName
        Application.SaveAsText acQuery, ao.Name, fileName
    Next ao
End Sub

Private Sub ExportMacrosAsText()
    Dim ao As AccessObject
    Dim fileName As String

    For Each ao In CurrentProject.AllMacros
        fileName = SrcRootPath() & "macros\" & ao.Name & ".txt"
        SafeKill fileName
        Application.SaveAsText acMacro, ao.Name, fileName
    Next ao
End Sub

Private Sub ExportTableDefinitions()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim f As Integer
    Dim fileName As String
    Dim fld As DAO.Field

    Set db = CurrentDb

    For Each tdf In db.TableDefs
        If Left$(tdf.Name, 4) <> "MSys" And Left$(tdf.Name, 1) <> "~" Then
            fileName = SrcRootPath() & "tables\" & tdf.Name & ".txt"
            SafeKill fileName

            f = FreeFile
            Open fileName For Output As #f

            Print #f, "TABLE: " & tdf.Name
            Print #f, String(50, "-")

            For Each fld In tdf.Fields
                Print #f, fld.Name & " | Type=" & fld.Type & " | Size=" & fld.Size & " | Required=" & fld.Required
            Next fld

            Close #f
        End If
    Next tdf

    Set tdf = Nothing
    Set db = Nothing
End Sub

Public Sub ExportQueriesSql()
    On Error GoTo EH

    Dim db As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim fileName As String
    Dim f As Integer

    Set db = CurrentDb

    For Each qdf In db.QueryDefs
        If Left$(qdf.Name, 1) <> "~" Then
            fileName = SrcRootPath() & "queries\" & qdf.Name & ".sql"
            SafeKillSql fileName

            f = FreeFile
            Open fileName For Output As #f
            Print #f, qdf.sql
            Close #f
        End If
    Next qdf

    MsgBox "Export SQL query completato.", vbInformation
    Exit Sub

EH:
    MsgBox "Errore export query SQL: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub SafeKill(ByVal fileName As String)
    On Error Resume Next
    Kill fileName
    On Error GoTo 0
End Sub

Private Sub SafeKillSql(ByVal fileName As String)
    On Error Resume Next
    Kill fileName
    On Error GoTo 0
End Sub

Private Function ProjectRootPath() As String
    Dim fso As Object
    Dim dbFolder As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    dbFolder = CurrentProject.Path
    
    ' CurrentProject.Path = ...\database\working
    ' ParentFolder = ...\database
    ' ParentFolder.ParentFolder = ...\AccessApp
    ProjectRootPath = fso.GetFolder(dbFolder).ParentFolder.ParentFolder.Path
End Function

Private Function SrcRootPath() As String
    SrcRootPath = ProjectRootPath() & "\src\"
End Function

