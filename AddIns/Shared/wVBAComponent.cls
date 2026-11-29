VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "wVBAComponent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private omComponent As VBComponent

Public Function Export(ByVal ovComponent As VBComponent) As epdReturnCode

  Set omComponent = ovComponent
  
    'Create the Save As full path
  Dim slSaveAsName      As String
  zzSafeExportComponent = zzFileFullName(slSaveAsName, ovWorkbook, ovSourceObject)
  If zzSafeExportComponent <> eReturnCodeSuccess Then Exit Function

  'If the file already exists then delete it.  GIT HUB will track the changes
  If cUtility.FileExists(slSaveAsName) Then
    Call Kill(slSaveAsName)
  End If

  'Export the component
  Call ovSourceObject.Export(slSaveAsName)
  
End Function

Private Sub Class_Terminate()
  Set omComponent = Nothing
End Sub
