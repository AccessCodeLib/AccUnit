Attribute VB_Name = "modTypeLibCheck"
'---------------------------------------------------------------------------------------
' Module: modTypeLibCheck
'---------------------------------------------------------------------------------------
'
' Set TypeLib reference for AccUnit
'
'---------------------------------------------------------------------------------------
Option Compare Text
Option Explicit
Option Private Module

Private Const EXTENSION_KEY_APPFILE As String = "AppFile"

Public Property Get DefaultAccUnitLibFolder() As String
   Dim FilePath As String
   FilePath = modVbProject.CodeVBProject.FileName
   FilePath = VBA.Left(FilePath, VBA.InStrRev(FilePath, "\"))
   DefaultAccUnitLibFolder = FilePath & "lib"
End Property

' Run by the add-in installer in the installed add-in file (see ADDIN_PREPARE_PROCEDURE).
' The type library can only be replaced here, before the reference is set.
Public Sub PrepareInstalledAddIn()

   Dim ErrorMessage As String

   If Not TryUpdateOutdatedAccUnitFiles(ErrorMessage) Then
      ' MsgBox instead of Err.Raise: the installer does not handle errors of this procedure
      VBA.MsgBox ErrorMessage, vbExclamation, CurrentApplication.ApplicationName
   End If

   CheckAccUnitTypeLibFile

End Sub

' Replaces the AccUnit files in the configured folder if AccUnit.dll is older than the stored version.
Private Function TryUpdateOutdatedAccUnitFiles(ByRef ErrorMessage As String) As Boolean

   Dim LibPath As String

   LibPath = GetAccUnitLibPath(True)

On Error GoTo HandleErr
   If IsAccUnitDllOutdated(LibPath & ACCUNIT_DLL_FILE) Then
      AccUnitLoaderConfigProcedures.ExportAccUnitFiles
   End If
   TryUpdateOutdatedAccUnitFiles = True

   Exit Function

HandleErr:
   ErrorMessage = "The AccUnit files in '" & LibPath & "' could not be updated (" & Err.Description & ")." & vbNewLine & _
                  "Please close all other Access windows and install the add-in again."

End Function

Private Function IsAccUnitDllOutdated(ByVal AccUnitDllFilePath As String) As Boolean
   If FileTools.FileExists(AccUnitDllFilePath) Then
      IsAccUnitDllOutdated = Not CheckAccUnitDllVersion(AccUnitDllFilePath)
   End If
End Function

Public Sub CheckAccUnitTypeLibFile(Optional ByVal VBProjectRef As VBProject = Nothing, _
                                   Optional ByRef ReferenceFixed As Boolean, _
                                   Optional ByRef ReferenceFixedMessage As String)

   Dim LibPath As String
   Dim LibFile As String
   Dim ExportFile As Boolean
   Dim FileFixed As Boolean

   If VBProjectRef Is Nothing Then
      Set VBProjectRef = modVbProject.CodeVBProject
   End If

   LibPath = modTypeLibCheck.GetAccUnitLibPath(True)
   'LibPath = modTypeLibCheck.DefaultAccUnitLibFolder
   LibFile = LibPath & ACCUNIT_TYPELIB_FILE
   FileTools.CreateDirectory LibPath

   ExportFile = Not FileTools.FileExists(LibFile)
   If Not ExportFile Then
      If Not CheckAccUnitVersion(LibFile) Then
         ReferenceFixedMessage = ReferenceFixedMessage & vbNewLine & "New AccUnit dll version exists (please export form add-in)"
On Error Resume Next
         RemoveAccUnitTlbReference VBProjectRef
On Error GoTo 0
         ExportFile = True
      End If
   End If

   If ExportFile Then
      FileFixed = TryExportTlbFile(LibFile)
   End If

On Error Resume Next
   CheckMissingReference VBProjectRef, ReferenceFixed

   ReferenceFixed = ReferenceFixed Or FileFixed
   If VBA.Len(ReferenceFixedMessage) > 0 Then
      If VBA.Left$(ReferenceFixedMessage, 2) = VBA.vbNewLine Then
         ReferenceFixedMessage = VBA.Mid$(ReferenceFixedMessage, 3)
      End If
   End If

End Sub

Private Function GetAccUnitLibPath(Optional ByVal BackSlashAtEnd As Boolean = False) As String

   Dim LibPath As String

   'With AccUnitLoaderConfigProcedures.CurrentAccUnitConfiguration
   With New AccUnitConfiguration
On Error GoTo ErrMissingPath
      LibPath = .AccUnitDllPath
On Error GoTo 0
   End With

   If VBA.Len(LibPath) = 0 Then
      LibPath = modTypeLibCheck.DefaultAccUnitLibFolder
   End If

   If BackSlashAtEnd Then
      If VBA.Right(LibPath, 1) <> "\" Then
         LibPath = LibPath & "\"
      End If
   End If

   GetAccUnitLibPath = LibPath

   Exit Function

ErrMissingPath:
   Resume Next

End Function

' An existing file is locked while it is referenced. It is still usable, so this must not stop the caller.
Private Function TryExportTlbFile(ByVal LibFile As String) As Boolean

   Dim UsableFileExists As Boolean

   UsableFileExists = FileTools.FileExists(LibFile)

On Error GoTo HandleErr
   ExportTlbFile LibFile
   TryExportTlbFile = True

   Exit Function

HandleErr:
   If Not UsableFileExists Then
      Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
   End If

End Function

Private Sub ExportTlbFile(ByVal LibFile As String)
   With CurrentApplication.Extensions(EXTENSION_KEY_APPFILE)
      .CreateAppFile ACCUNIT_TYPELIB_FILE, LibFile
   End With
End Sub

Private Sub CheckMissingReference(ByVal VBProjectRef As VBProject, Optional ByRef ReferenceFixed As Boolean)

   Dim AccUnitRefExists As Boolean
   Dim ref As Object
   Dim RefName As String

   With VBProjectRef
      For Each ref In .References
On Error Resume Next
         RefName = ref.Name
         If Err.Number <> 0 Then
            Err.Clear
            RefName = vbNullString
         End If
On Error GoTo 0
         If RefName = "AccUnit" Then
            AccUnitRefExists = True
            Exit Sub
         End If
      Next
   End With

   AddAccUnitTlbReference VBProjectRef
   ReferenceFixed = True

End Sub

Private Sub AddAccUnitTlbReference(ByVal VBProjectRef As VBProject)
   VBProjectRef.References.AddFromFile GetAccUnitLibPath(True) & ACCUNIT_TYPELIB_FILE
End Sub

Private Sub RemoveAccUnitTlbReference(ByVal VBProjectRef As VBProject)

   Dim ref As Object
   Dim RefName As String

   For Each ref In VBProjectRef.References
On Error Resume Next
      RefName = ref.Name
      If Err.Number <> 0 Then
         Err.Clear
         RefName = vbNullString
      End If
On Error GoTo 0

      If ref.IsBroken Then
         VBProjectRef.References.Remove ref
      ElseIf RefName = "AccUnit" Then
         VBProjectRef.References.Remove ref
         Exit Sub
      End If
   Next

End Sub

Private Function CheckAccUnitVersion(ByVal AccUnitTlbFilePath As String) As Boolean

   Dim AccUnitDllPath As String

   AccUnitDllPath = VBA.Replace(AccUnitTlbFilePath, ".tlb", ".dll")

   If FileTools.FileExists(AccUnitDllPath) Then
      CheckAccUnitVersion = CheckAccUnitDllVersion(AccUnitDllPath)
      Exit Function
   End If

   CheckAccUnitVersion = CheckAccUnitTlbVersion(AccUnitTlbFilePath)

End Function

Private Function CheckAccUnitDllVersion(ByVal AccUnitDllFilePath As String) As Boolean

   Dim InstalledFileVersion As String
   Dim SourceTableFileVersion As String

   With New WinApiFileInfo
      InstalledFileVersion = .GetFileVersion(AccUnitDllFilePath)
   End With

   With CurrentApplication.Extensions(EXTENSION_KEY_APPFILE)
      SourceTableFileVersion = .GetStoredAppFileVersion(ACCUNIT_DLL_FILE)
   End With

   CheckAccUnitDllVersion = (CompareVersions(InstalledFileVersion, SourceTableFileVersion) >= 0)

End Function

Private Function CheckAccUnitTlbVersion(ByVal AccUnitTlbFilePath As String) As Boolean

   Dim InstalledFileVersion As String
   Dim SourceTableFileVersion As String

   InstalledFileVersion = VBA.Format(VBA.FileDateTime(AccUnitTlbFilePath), "yyyy\.mm\.dd")

   With CurrentApplication.Extensions(EXTENSION_KEY_APPFILE)
      SourceTableFileVersion = .GetStoredAppFileVersion(ACCUNIT_TYPELIB_FILE)
   End With

   CheckAccUnitTlbVersion = (CompareVersions(InstalledFileVersion, SourceTableFileVersion) >= 0)

End Function
