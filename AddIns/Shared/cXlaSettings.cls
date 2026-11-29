VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cXlaSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Private Declare PtrSafe Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
#Else
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
#End If

'String buffer for API calls
Private Const lmcnBufferBytes As Long = 1024
Private rmStringBuffer As String * lmcnBufferBytes

Public Property Let LastToolbarVersion(ByVal svVersion As String)

  Call SetIniParam("Toolbar", "LastVersion", svVersion)
  
End Property

Public Property Get LastToolbarVersion() As String

  LastToolbarVersion = GetIniParam("Toolbar", "LastVersion")
  
End Property

Public Property Get ShowTechSupportToolbar() As Boolean

  ShowToolbar = Utility.ToBool(GetIniParam("Toolbar", "TechSupport"))
  
End Property

Public Property Get ShowTechSupportToolbarIan() As Boolean

  ShowToolbar = Utility.ToBool(GetIniParam("Toolbar", "TechSupportIan"))
  
End Property

Public Property Let ShowToolbar(ByVal bvShow As Boolean)

  Call SetIniParam("Preferences", "ShowLegacyToolbar", bvShow)
  
End Property

Public Property Get ShowToolbar() As Boolean

  ShowToolbar = Utility.ToBool(GetIniParam("Preferences", "ShowLegacyToolbar", True))
  
End Property

Public Property Get WaitForDrillDownSeconds() As Integer

  WaitForDrillDownSeconds = Utility.ToInt(GetIniParam("Preferences", "WaitForDrillDownSeconds", "8"))
  
End Property

Private Function GetIniParam(ByVal svSection As String, _
                             ByVal svEntry As String, _
                             Optional ByVal svDefault As String = "", _
                             Optional ByVal svIniFile As String = spcIniFile) _
                             As String

  'Access the ini file
  Dim llValid As Long
  llValid = GetPrivateProfileString(svSection, svEntry, "", rmStringBuffer, lmcnBufferBytes, INIFilePath(svIniFile))
  
  'Return the value
  If llValid > 0 Then
    GetIniParam = Left$(rmStringBuffer, llValid)
  Else
    GetIniParam = svDefault
  End If
  
End Function

Private Function SetIniParam(ByVal svSection As String, _
                             ByVal svEntry As String, _
                             ByVal vvValue As Variant, _
                             Optional ByVal svIniFile As String = spcIniFile) _
                             As Long
  
  If WritePrivateProfileString(svSection, svEntry, Utility.ToString(vvValue), INIFilePath(svIniFile)) <> 1 Then
    SetIniParam = -1
  End If

End Function

Private Function INIFilePath(Optional ByVal svIniFile As String = spcIniFile, _
                             Optional ByVal bvRoaming As Boolean = True) _
                             As String
'Use the current user application data folder if no path is specified.

  'If a path is already specified, return it as-is
  If InStr(1, svIniFile, "\", vbBinaryCompare) Then
    INIFilePath = svIniFile
    Exit Function
  End If
  
  'Put a path in front of it, either roaming or local
  INIFilePath = Utility.QualifyFilePath(svIniFile, zzIniFileFolder(bvRoaming))
  
End Function

Private Function zzIniFileFolder(ByVal bvRoaming As Boolean) As String

 zzIniFileFolder = Utility.GetSpecialFolderLocation(IIf(bvRoaming, eSpecialFolderAppDataCurrentUser, eSpecialFolderAppDataCurrentUserLocal)) & "\icVisions"
 
End Function

