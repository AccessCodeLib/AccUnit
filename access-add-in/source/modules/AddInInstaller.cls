VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AddInInstaller"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: _codelib.addins.shared.AddInInstaller
'---------------------------------------------------------------------------------------
'
' Install Access add-in
'
' Author:
'     Josef Poetzl
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_codelib/addins/shared/AddInInstaller.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>_codelib/addins/shared/AddInConfiguration.cls</use>
'  <ref><name>DAO</name><major>5</major><minor>0</minor><guid>{00025E01-0000-0000-C000-000000000046}</guid></ref>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Database
Option Explicit

Private m_ConfigData As AddInConfiguration

Public Function InstallAddIn(ByVal AddInConfigData As AddInConfiguration, _
                    Optional ByVal CompileAddIn As Boolean = False, _
                    Optional ByRef CompletedMsg As String) As Boolean

   Dim AddInFileInstalled As Boolean

   Set m_ConfigData = AddInConfigData

   If CompileAddIn Then
      AddInFileInstalled = CreateAccde(GetSourceFileFullName, GetDestFileFullName)
      If AddInFileInstalled Then
         CompletedMsg = "Add-In was compiled and saved in '" + GetAddInLocation + "'."
      Else
         CompletedMsg = "Error! Compiled file was not created."
      End If
   Else
      DeleteAddInFiles
      AddInFileInstalled = TryFileCopy(GetSourceFileFullName, GetDestFileFullName)
      If AddInFileInstalled Then
         PrepareAddInFile GetDestFileFullName
         CompletedMsg = "Add-In was saved in '" + GetAddInLocation + "'."
      Else
         CompletedMsg = "Error! File was not copied."
      End If
   End If

   If AddInFileInstalled = True Then
      RegisterAddIn GetDestFileFullName()
   End If

   InstallAddIn = AddInFileInstalled

End Function

Private Property Get AddInName() As String
   AddInName = m_ConfigData.AddInRegPathName
End Property

Private Property Get AddInFileName() As String
   AddInFileName = m_ConfigData.FileName
End Property

Private Property Get MsgBoxTitle() As String
   MsgBoxTitle = "Install " & AddInName
End Property

Private Function GetSourceFileFullName()
   GetSourceFileFullName = CurrentDb.Name
End Function

Private Function GetDestFileFullName()
   GetDestFileFullName = GetAddInLocation & AddInFileName
End Function

Friend Function GetAddInLocation()
   GetAddInLocation = GetAppDataLocation & "Microsoft\AddIns\"
End Function

Private Function GetAppDataLocation()
   GetAppDataLocation = Environ("APPDATA") & "\"
End Function

Private Function DeleteAddInFiles()

   Dim DestFile As String

   DestFile = GetDestFileFullName()
   DeleteFile DestFile

End Function

Private Function DeleteFile(File2Delete)
   With CreateObject("Scripting.FileSystemObject")
      If .FileExists(File2Delete) Then
         .DeleteFile File2Delete, True
      End If
   End With
End Function

Private Function TryFileCopy(ByVal SourceFilePath As String, ByVal DestFilePath As String) As Boolean

On Error Resume Next

   With CreateObject("Scripting.FileSystemObject")
      If .FileExists(DestFilePath) Then
         .DeleteFile DestFilePath, True
      End If
      .CopyFile SourceFilePath, DestFilePath, True
   End With

   If Err.Number <> 0 Then
      Err.Clear
      TryFileCopy = False
   Else
      TryFileCopy = True
   End If

End Function

Friend Function CreateAccde(ByVal SourceFilePath As String, ByVal DestFilePath As String) As Boolean

   Dim FileToCompile As String
   Dim AccessApp As Access.Application

   DeleteAddInFiles

   FileToCompile = DestFilePath & ".accdb"
   If Not TryFileCopy(SourceFilePath, FileToCompile) Then
      Exit Function
   End If

   PrepareAddInFile FileToCompile

   Set AccessApp = CreateVisibleAccessApplication
   AccessApp.SysCmd 603, (FileToCompile), (DestFilePath)
   AccessApp.Quit acQuitSaveNone
   Set AccessApp = Nothing

   DeleteFile FileToCompile

   ' SysCmd 603 raises no error if compiling fails, it just creates no file
   CreateAccde = FileExists(DestFilePath)

End Function

' Runs the configured prepare procedure inside the add-in file (own Access instance),
' e.g. to set references that are needed to compile the add-in.
Private Sub PrepareAddInFile(ByVal AddInFilePath As String)

   Dim AccessApp As Access.Application
   Dim ErrNumber As Long
   Dim ErrSource As String
   Dim ErrDescription As String

   If Len(m_ConfigData.PrepareProcedure) = 0 Then
      Exit Sub
   End If

   Set AccessApp = CreateVisibleAccessApplication

On Error GoTo HandleErr

   AccessApp.OpenCurrentDatabase AddInFilePath
   AccessApp.Run m_ConfigData.PrepareProcedure
   AccessApp.CloseCurrentDatabase
   AccessApp.Quit acQuitSaveNone

   Exit Sub

HandleErr:
   ErrNumber = Err.Number
   ErrSource = Err.Source
   ErrDescription = Err.Description
   QuitAccessApplication AccessApp
   Err.Raise ErrNumber, "AddInInstaller.PrepareAddInFile->" & ErrSource, ErrDescription

End Sub

Private Function CreateVisibleAccessApplication() As Access.Application

   Dim AccessApp As Access.Application

   Set AccessApp = CreateObject("Access.Application")
   AccessApp.Visible = True
   Set CreateVisibleAccessApplication = AccessApp

End Function

Private Sub QuitAccessApplication(ByVal AccessApp As Access.Application)
' cleanup after an error: the instance may already be gone
On Error Resume Next
   AccessApp.Quit acQuitSaveNone
End Sub

Private Function FileExists(ByVal FilePath As String) As Boolean
   With CreateObject("Scripting.FileSystemObject")
      FileExists = .FileExists(FilePath)
   End With
End Function


'##################################################
' Register Menu Add-In

Private Function RegisterAddIn(AddInFile)

   Dim AddInDb As DAO.Database
   Dim rst As DAO.Recordset
   Dim ItemValue As Variant
   Dim wsh As Object

   Set AddInDb = DBEngine.OpenDatabase(AddInFile)

   Set wsh = CreateObject("WScript.Shell")
   Set rst = AddInDb.OpenRecordset("select Subkey, ValName, Type, Value from USysRegInfo where ValName > '' Order By ValName", 8) 'dbOpenForwardOnly=8
   Do While Not rst.EOF
        ItemValue = rst.Fields("Value").Value
        If Len(ItemValue) > 0 Then
        If InStr(1, ItemValue, "|ACCDIR") > 0 Then
            ItemValue = AddInDb.Name
        End If
        End If
        RegisterMenuAddInItem wsh, rst.Fields("Subkey").Value, rst.Fields("ValName").Value, rst.Fields("Type").Value, ItemValue
        rst.MoveNext
   Loop
   rst.Close

   AddInDb.Close

End Function

Private Function RegisterMenuAddInItem(wsh, ByVal SubKey, ByVal ItemValName, ByVal RegType, ByVal ItemValue)
    Dim RegName
    RegName = GetRegistryPath(SubKey)
    With wsh
        If Len(ItemValName) > 0 Then
            RegName = RegName & "\" & ItemValName
        End If
        .RegWrite RegName, ItemValue, GetRegTypeString(RegType)
    End With
End Function

Private Function GetRegTypeString(ByVal RegType)
    Select Case RegType
        Case 1
            GetRegTypeString = "REG_SZ"
        Case 4
            GetRegTypeString = "REG_DWORD"
        Case 0
            GetRegTypeString = vbNullString
        Case Else
            Err.Raise vbObjectError, "GetRegTypeString", "RegType not supported"
    End Select
End Function

Private Function GetRegistryPath(SubKey)
    GetRegistryPath = Replace(SubKey, "HKEY_CURRENT_ACCESS_PROFILE", HkeyCurrentAccessProfileRegistryPath())
End Function

Private Function HkeyCurrentAccessProfileRegistryPath()
    HkeyCurrentAccessProfileRegistryPath = "HKCU\SOFTWARE\Microsoft\Office\" & Access.Application.Version & "\Access"
End Function
