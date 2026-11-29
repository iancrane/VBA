VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cUtility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private smModule As String

Private Const MAX_PATH = 260

'Special Folders    ------------------------------------------------------------------------------------------
Public Enum epdSpecialFolder
  eSpecialFolderAppDataAllUsers = &H23
  eSpecialFolderAppDataCurrentUser = &H1A
  eSpecialFolderAppDataCurrentUserLocal = &H1C    'Non-roaming, e.g. C:\Documents and Settings\username\Local Settings\Application Data
  eSpecialFolderDesktop = &H0
  eSpecialFolderCommonDesktop = &H19
  eSpecialFolderProgramFiles = &H26
End Enum

#If VBA7 Then

  'Retrieves a pointer to the ITEMIDLIST structure of a special folder.
  Private Declare PtrSafe Function API_SHGetSpecialFolderLocation Lib "shell32" Alias "SHGetSpecialFolderLocation" _
                                        (ByVal hWndOwner As LongPtr, _
                                         ByVal nFolder As Long, _
                                         ppidl As LongPtr) _
                                         As Long
  
  'Converts an item identifier list to a file system path.
  Private Declare PtrSafe Function API_SHGetPathFromIDList Lib "shell32" Alias "SHGetPathFromIDList" _
                                        (pidl As LongPtr, _
                                         ByVal pszPath As String) _
                                         As Long
  
  'Frees the task memory
  Private Declare PtrSafe Sub API_CoTaskMemFree Lib "ole32" Alias "CoTaskMemFree" (ByVal pv As Any)
  
  Private Declare PtrSafe Sub API_Sleep Lib "kernel32" Alias "Sleep" (ByVal lvMilliseconds As LongPtr)
  Private Declare PtrSafe Function API_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

#Else

  'Retrieves a pointer to the ITEMIDLIST structure of a special folder.
  Private Declare Function API_SHGetSpecialFolderLocation Lib "shell32" Alias "SHGetSpecialFolderLocation" _
                                        (ByVal hWndOwner As Long, _
                                         ByVal nFolder As Long, _
                                         ppidl As Long) _
                                         As Long
  
  'Converts an item identifier list to a file system path.
  Private Declare Function API_SHGetPathFromIDList Lib "shell32" Alias "SHGetPathFromIDList" _
                                        (pidl As Long, _
                                         ByVal pszPath As String) _
                                         As Long
  
  'Frees the task memory
  Private Declare Sub API_CoTaskMemFree Lib "ole32" Alias "CoTaskMemFree" (ByVal pv As Long)
  
  Private Declare Sub API_Sleep Lib "kernel32" Alias "Sleep" (ByVal lvMilliseconds As Long)
  Private Declare Function API_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

#End If

Public Function ConvertParamArray(ByVal vvaParamArray As Variant, _
                                  ByRef vraParameters As Variant, _
                                  ByRef vrErrorMessage As Variant) _
                                  As Boolean
  
  On Error GoTo HandleErr
  
  'After the infamous VBA Security Microsoft Update of 2019, we can no longer pass
  'a missing ParamArray ByVal. As a workaround, the XLA now checks for this and passes
  'null instead. We look for that here and return an empty array (since a missing array also
  'can't be passed ByVal anymore)
  If IsNull(vvaParamArray) Then
    vraParameters = Array()
    ConvertParamArray = True
    Exit Function
  End If
  
  'Allocate the space needed to accomodate the elements of the passed array
  Dim ilnParam As Integer
  ilnParam = UBound(vvaParamArray)
  Dim vlaParams() As Variant
  ReDim Preserve vlaParams(0 To ilnParam)
    
  'Copy the parameters from the ParamArray into our variant array
  Dim slProblem  As String
  Dim iliParam   As Integer
  For iliParam = 0 To ilnParam
  
    'Exit with an error message if this parameter is invalid
    If zzIsValidArgument(vvaParamArray(iliParam), slProblem) = False Then
      vrErrorMessage = "#PARAMETER " & iliParam + 1 & ":" & slProblem
      Exit Function
    End If
    
    'Copy this parameter into the variant array
    vlaParams(iliParam) = vvaParamArray(iliParam)
    
  Next iliParam

  'Return the variant array and the success code
  vraParameters = vlaParams
  ConvertParamArray = True
  Exit Function
  
HandleErr:
  
  vrErrorMessage = Err.Description
  Exit Function
  
End Function

Private Function zzIsValidArgument(ByVal vvArg As Variant, ByRef srProblem As String) As Boolean
  
  If IsMissing(vvArg) Then
    srProblem = "Missing argument"
    zzIsValidArgument = False
    Exit Function
  End If
  
  'It's OK if it's not an error
  If VarType(vvArg) <> vbError Then
    zzIsValidArgument = True
    Exit Function
  End If
  
  'Cast the error variant to an error number
  Dim llError As Long
  llError = CLng(vvArg)
  
  'Create as intelligent of a message as possible
  'based on what we know about the error number
  Select Case llError
    Case 448:   srProblem = "Missing argument"
    Case 2023:  srProblem = "Invalid cell reference"
    Case 2029:  srProblem = "Invalid cell reference or function name"
    Case Else:  srProblem = "Error number " & llError
  End Select

End Function

Public Function ErrInfoList(ParamArray vvaParams() As Variant) As String
'Do not use error handling in this function!

  Dim iliParam      As Integer
  Dim ilnParam      As Integer
  Dim slInfoList    As String
  
  'Dig out the underlying paramarray (if it got wrapped going through an interface).
  Dim vlaParams     As Variant
  If IsArray(vvaParams(0)) Then
    vlaParams = vvaParams(0)
  Else
    vlaParams = vvaParams
  End If
  
  'Get the number of arguments
  ilnParam = UBound(vvaParams)
  
  'Iterate through the list of params assembling the Var=Value pairs
  For iliParam = 0 To ilnParam Step 2
  
    'Add this variable name to the param list
    slInfoList = slInfoList & "," & ToString(vvaParams(iliParam)) & "="
    
    'Add the value if it is there.  I can't use error handling
    'because it clears the error condition; so I have to do this
    'preemptive check of an odd number of params
    If iliParam < ilnParam Then
      slInfoList = slInfoList & Quote(ToString(vvaParams(iliParam + 1)))
    Else
      slInfoList = slInfoList & Quote("<Unmatched parameter!>")
    End If
    
  Next iliParam
    
  'Strip the leading separator if present and return the result
  ErrInfoList = LTrimStr(slInfoList, ",")
  Exit Function
  
End Function

Public Function ExtractExt(ByVal svFullPath As String) As String
'Returns the portion of the file name following the dot.

  Dim ilLastDot   As Integer    'Position of the right-most dot
  Dim ilLastSlash As Integer    'Position of the right-most slash
  
  'Get the position of the right-most dot
  ilLastDot = InStrReverse(svFullPath, ".")
  
  'Get out if there is no dot
  If ilLastDot = 0 Then
    Exit Function
  End If
  
  'Get the position of the right-most slash
  ilLastSlash = InStrReverse(svFullPath, "\")
  
  'If there is a slash, then make sure the dot follows it
  'otherwise you could get faked out by a file spec like "C:\DirWithDot.whatever\subdir"
  If ilLastSlash > 0 Then
    If ilLastSlash > ilLastDot Then
      Exit Function
    End If
  End If
  
  'Return the extension (the text to the right of the last dot)
  ExtractExt = Mid$(svFullPath, ilLastDot + 1)

End Function

Public Function ExtractFileName(ByVal svFile As String, _
                                Optional ByVal bvIncludeExtension As Boolean = True _
                                ) As String
'Returns a file name without the path.  Optionally drops the extension.

  Dim lliPos      As Long
  Dim slFileName  As String
  
  'Find the last slash
  lliPos = InStrRev(svFile, "\")
  
  If lliPos > 0 Then
    'If found, return the rest
    slFileName = Mid$(svFile, lliPos + 1)
  ElseIf Mid$(svFile, 2, 1) = ":" Then
    'If there is a drive spec, strip it
    slFileName = Mid$(svFile, 3)
  Else
    'Otherwise just return the file as passed
    slFileName = svFile
  End If
  
  'Remove the extension if requested
  If Not bvIncludeExtension Then
    slFileName = RTrimChar(Left$(slFileName, Len(slFileName) - Len(ExtractExt(slFileName))), ".")
  End If
  
  'Return the result
  ExtractFileName = slFileName
  
End Function

Public Function ExtractPath(ByVal svFullPath As String, _
                            Optional ByRef srFileName As String = "", _
                            Optional ByVal svSeparator As String = "\" _
                            ) As String
'This function takes a full path and returns the
'path part of it, and returns the file name part of it
'in the ByRef parameter.  If there is no path, "." is returned

  Dim ili As Integer
  
  'Return "." (meaning the current directory) if nothing passed in
  If IsBlank(svFullPath) Then
    ExtractPath = "."
    Exit Function
  End If
  
  'Remove the quotes if it is a quoted path (could come in via the command line)
  svFullPath = UnQuote(svFullPath)
  
  'If svFullPath specifies a path then return it unchanged
  If Right$(svFullPath, 1) = svSeparator Then
    ExtractPath = svFullPath
    Exit Function
  End If
  
  'Find the file name portion
  For ili = Len(svFullPath) To 1 Step -1
    If Mid$(svFullPath, ili, 1) = svSeparator Then
      'Return the file name and the path
      srFileName = Mid$(svFullPath, ili + 1)
      ExtractPath = Left$(svFullPath, ili)
      Exit Function
    End If
  Next ili
  
  'Must be a file name only.  Return "." for the current directory
  srFileName = svFullPath
  ExtractPath = "."

End Function

Public Function FileExists(ByVal svPath As String) As Boolean

  On Error GoTo HandleErr
  
  FileExists = (Dir(svPath) <> "")
  
HandleErr:
  Exit Function

End Function

Public Function GetTickCount() As Long
  GetTickCount = API_GetTickCount()
End Function

Public Function GetSpecialFolderLocation(ByVal evFolder As epdSpecialFolder, _
                                         Optional ByVal lvhWnd As Long = 0&) _
                                         As String
'Returns the path to a special folder (without a trailing backslash)
  
  'Get the PIDL for the special folder location
  #If VBA7 Then
  Dim llPIDL As LongPtr
  #Else
  Dim llPIDL As Long
  #End If
  
  If API_SHGetSpecialFolderLocation(lvhWnd, evFolder, llPIDL) <> eReturnCodeSuccess Then
    Exit Function
  End If

  'Allocate space for the path to be returned
  Dim slPath  As String
  slPath = Space$(MAX_PATH)
  
  'Convert the PIDL to a path
  If API_SHGetPathFromIDList(ByVal llPIDL, slPath) <> 0 Then
    'Trim the unused space from the buffer
    GetSpecialFolderLocation = Left$(slPath, InStr(slPath, vbNullChar) - 1)
  End If
  
  'Free the resources used by the API
  Call API_CoTaskMemFree(ByVal llPIDL)

End Function

Public Function HandleUnexpectedError(ByVal svModule As String, _
                                      ByVal svProcedure As String, _
                                      Optional ByVal svState As String) As Long

  'Skip the slew of errors caused by pasting a value that causes updates with circular references
  If Err.Number = 440 Then
    Exit Function
  End If
  
  'Notify the user.  Do this first in case LR is so broken that trying to log the error would crash us
  Call MsgBox("An unexpected error occurred in " & svProcedure & "." & vbCrLf & vbCrLf & "Error " & Err.Number & vbCrLf & Err.Description, vbInformation)
  
  'Log the error
#If IsLibertyReports Then
  HandleUnexpectedError = LRLogError(svModule, svProcedure, "HandleUnexpectedError", Err.Number, ErrInfoList("Description", Err.Description, "State", svState))
#ElseIf IsOfficeConnector Then
  HandleUnexpectedError = OCLogError(svModule, svProcedure, "HandleUnexpectedError", Err.Number, ErrInfoList("Description", Err.Description, "State", svState))
#Else
  HandleUnexpectedError = -1
  Debug.Print spcAppTitle & "." & svModule & "." & svProcedure & vbTab & Err.Description & vbTab & svState
#End If

End Function

Public Function InStrReverse(svText As String, _
                             ByVal svMatch As String) _
                             As Long

  Dim iliChar As Integer
  Dim ilnMatchChars As Integer
  
  'Figure out the length of the string to match
  ilnMatchChars = Len(svMatch)
  
  'Search the text for the match working backwards
  For iliChar = Len(svText) To 1 Step -1
    'If the match string is found, return the position where it was found
    If StrComp(Mid(svText, iliChar, ilnMatchChars), svMatch, vbTextCompare) = 0 Then
      InStrReverse = iliChar
      Exit Function
    End If
  Next iliChar
  
End Function

Public Function IsBlank(ByVal vvText As Variant) As Boolean
'This function takes a variant and returns True if the value is blank.
'Null and whitespace-only values are considered blank.
'vvText is a variant so it can handle Null values.

  If IsNull(vvText) Then
    IsBlank = True
  ElseIf IsEmpty(vvText) Then
    IsBlank = True
  ElseIf IsMissing(vvText) Then
    IsBlank = True
  ElseIf Len(Trim$(vvText)) = 0 Then
    IsBlank = True
  ElseIf Left$(vvText, 1) = vbNullChar Then
    IsBlank = True
  Else
    IsBlank = False
  End If
  
End Function

Public Function IsEmpty(ParamArray vvaParams() As Variant) As Boolean

  Dim vlParam As Variant
  
  For Each vlParam In vvaParams
    If VBA.IsEmpty(vlParam) Then
      IsEmpty = True
      Exit Function
    End If
  Next vlParam
  
End Function

Public Function IsMemberOfCollection(ByVal nvCollection As VBA.Collection, _
                                     vvIndex As Variant, _
                                     Optional ByRef vrItem As Variant _
                                     ) As Boolean
'This function tests a collection to see if the passed index is a
'member.  If so, the member is returned via the optional byref
'parameter.  Either way, a boolean is returned indicating whether
'or not the index corresponds to a valid member of the collection.

'vvIndex is ByVal in spirit, but passed by reference for performance.

  On Error GoTo HandleErr
  
  'This will raise an error if the item is not in the collection
  Set vrItem = nvCollection(vvIndex)
  
  'No error, so it is a member
  IsMemberOfCollection = True
  GoTo ExitFunction

TryIntrinsicType:

  'Maybe the item is in the collection, but is of an intrinsic type (not an object)
  vrItem = nvCollection(vvIndex)
  
  'No error, so it is a member
  IsMemberOfCollection = True
  
ExitFunction:

  Exit Function

HandleErr:

  If Err.Number = 13 Then   'Type mismatch
    Resume TryIntrinsicType
  Else
    IsMemberOfCollection = False
    Resume ExitFunction
  End If
  
End Function

Public Function LTrimStr(ByVal svText As String, _
                         Optional ByVal svTextToTrim As String = "" _
                         ) As String
'Returns a copy of the passed string minus the left-most character.
'If the optional svTextToTrim is passed, then svText is only trimmed if the
'begining of svText matches svTextToTrim.  In that case, Len(svTextToTrim)
'characters are trimmed from svText.

'This function replaces LTrimChar.
 
  Dim llnTrimChars As String
  
  'Get the length of the text to trim
  llnTrimChars = Len(svTextToTrim)
  
  'If svTextToTrim is passed, then make sure svText starts with that char before
  'trimming.  This function could be enhanced to allow for multiple
  'character svTextToTrim, but that is not currently supported.
  If llnTrimChars Then
    If StrComp(Left$(svText, llnTrimChars), svTextToTrim, vbTextCompare) <> 0 Then
      LTrimStr = svText
      Exit Function
    End If
  Else
    'If nothing was passed, then trim just the left-most character
    llnTrimChars = 1
  End If
  
  'Trim the fat, baby
  LTrimStr = Mid$(svText, (llnTrimChars + 1))
  
End Function

Public Function QualifyFilePath(ByVal svFile As String, _
                                Optional ByVal svPath As String = "" _
                                ) As String
'Takes a filename and an optional directory and returns the full path.
'If the directory is omitted, then the current directory is used.

  On Error GoTo HandleErr
  
  'Just return the file if it is already fully qualified
  If Mid$(svFile, 2, 2) = ":\" Then
    QualifyFilePath = svFile
    Exit Function
  ElseIf Left$(svFile, 2) = "\\" Then
    QualifyFilePath = svFile
    Exit Function
  End If
  
  'If the file is in the current directory of some drive, then
  'return the current directory on that drive plus the rest of the
  'file's path info
  If Mid$(svFile, 2, 1) = ":" Then
    QualifyFilePath = QualifyFilePath(Mid$(svFile, 3), CurDir(Left$(svFile, 1)))
    Exit Function
  End If
  
  'If the path is omitted, then use the current directory
  If IsBlank(svPath) Then
    svPath = CurDir$()
  ElseIf svPath = "." Then
    svPath = CurDir$()
  End If

  'Make sure that the directory spec ends with a slash
  If Right$(svPath, 1) <> "\" Then
    svPath = svPath & "\"
  End If
  
  'Return the fully-qualified path
  QualifyFilePath = svPath & svFile
  Exit Function
  
HandleErr:
  
  Call HandleUnexpectedError(smModule, "QualifyFilePath", ErrInfoList("svFile", svFile, "svPath", svPath))
  Exit Function

End Function

Public Function Quote(ByVal vvText As Variant, _
                      Optional ByVal svQuoteChar As String = """" _
                      ) As String
'Returns the passed string enclosed in quote characters.  The optional
'svQuoteChar determines the quote character to be used.  All occurrences
'of svQuoteChar in the original string are converted to double occurrences.
'The reciprocal of this function is the UnQuote function.
  
  Dim slText As String
  
  'Make sure the text is a safe string value
  slText = ToString(vvText)
  
  'Escape quotes and enclose in quotes
  Quote = svQuoteChar & Replace(slText, svQuoteChar, svQuoteChar & svQuoteChar) & svQuoteChar
 
End Function

Public Function Replace(ByVal svText As String, _
                        ByVal svSearchText As String, _
                        ByVal svReplaceText As String _
                        ) As String
                        
  Dim ilPos As Integer
  Dim slResult As String
  
  slResult = svText
  
  Do
  
    ilPos = InStr(ilPos + 1, slResult, svSearchText)
    If ilPos = 0 Then
      Exit Do
    End If
    
    slResult = zzReplaceStr(slResult, ilPos, Len(svSearchText), svReplaceText)
    
    ilPos = ilPos + Len(svReplaceText) - 1
    
  Loop

  Replace = slResult

End Function

Public Function RTrimChar(ByVal svText As String, _
                          Optional ByVal svChar As String = "" _
                          ) As String
'Returns a copy of the passed string minus the right-most character.
'If the optional svChar is passed, then svText is only trimmed if the
'right-most character matches svChar.

  Dim llnChars As Long
  
  'If svChar is passed, then make sure svText ends with that char before
  'trimming.  This function could be enhanced to allow for multiple
  'character svChar, but that is not currently supported.
  If Not IsBlank(svChar) Then
    If StrComp(Right$(svText, 1), svChar, vbTextCompare) <> 0 Then
      RTrimChar = svText
      Exit Function
    End If
  End If
  
  llnChars = Len(svText)
  
  If llnChars < 2 Then
    RTrimChar = ""
  Else
    RTrimChar = Left$(svText, llnChars - 1)
  End If
  
End Function

Public Sub Sleep(ByVal lvMiliseconds)
  Call API_Sleep(lvMiliseconds)
End Sub

Public Function ToBool(ByVal vvValue As Variant) As Boolean

  'This checks for lotsa bad initial values
  If IsBlank(vvValue) Then
    ToBool = False
    Exit Function
  End If
  
  'Look for things that are false.
  'Anything that is not false is true, and that's no bool-shit!
  Select Case UCase$(vvValue)
    Case "FALSE", "NO", "UNCHECKED", "N", "F", "0"
      ToBool = False
    Case Else
      ToBool = True
  End Select
  
End Function

Public Function ToInt(ByVal vvValue As Variant) As Integer
'Safely converts any data value to an integer.
'Invalid inputs return zero.

  On Error GoTo HandleErr
  
  If Not IsMissing(vvValue) Then
    ToInt = CInt(vvValue)
  End If
  
Exit Function
HandleErr:

  ToInt = CInt(0)
  Exit Function
  
End Function

Public Function ToLong(ByVal vvValue As Variant) As Long
'Safely converts any data value to a long.
'Invalid inputs return zero.

  On Error GoTo HandleErr
  
  If Not IsMissing(vvValue) Then
    ToLong = CLng(vvValue)
  End If
  
Exit Function
HandleErr:

  ToLong = 0&
  Exit Function
  
End Function

Public Function ToString(ByVal vvValue As Variant) As String

  If IsMissing(vvValue) Then
    ToString = ""
  Else
    ToString = vvValue & ""
  End If
  
End Function

Public Function UnQuote(ByVal svText As String, _
                        Optional ByVal svQuoteChar As String = """" _
                        ) As String
'Returns a copy of the passed string without beginning and ending quote
'characters.  If the beginning or ending quote character is missing, the
'string is returned unchanged.  Double occurrences of svQuoteChar within
'the string are converted to single occurrences.
'The reciprocal of this function is the Quote function.
                        
  Dim llLen As Long
  
  'If the string is blank, get out
  If IsBlank(svText) Then
    Exit Function
  End If
  
  'If either the first or last character is not equal to the svQuoteChar
  'then we assume the string is not quoted and we return the original string.
  If StrComp(svQuoteChar, Left(svText, 1), vbTextCompare) <> 0 Or _
     StrComp(svQuoteChar, Right(svText, 1), vbTextCompare) <> 0 Then
    UnQuote = svText
    Exit Function
  End If
    
  'If size is less than three, then the returned string must be blank.
  llLen = Len(svText)
  If llLen < 3 Then
    UnQuote = ""
    Exit Function
  End If
    
  'Remove the first and last characters.
  UnQuote = Mid(svText, 2, llLen - 2)
  
  'Convert double occurrences of svQuoteChar to single occurrences.
  UnQuote = Replace(UnQuote, svQuoteChar & svQuoteChar, svQuoteChar)
  
End Function

Private Function zzReplaceStr(ByVal svText As String, _
                              ByVal ivStart As Integer, _
                              ByVal ivLength As Integer, _
                              ByVal svReplaceWith As String _
                              ) As String
                           
  Dim slResult As String
  
  If ivStart > 1 Then
    slResult = Left(svText, ivStart - 1)
  End If
  
  slResult = slResult & svReplaceWith
  
  If ivStart + ivLength - 1 < Len(svText) Then
    slResult = slResult & Mid(svText, ivStart + ivLength)
  End If
  
  zzReplaceStr = slResult

End Function

Public Sub Trace(svModule As String, svProcedure As String, Optional svInfo As String = "")

#If IsLibertyReports Then
  Call LRTrace(svModule, svProcedure)
  
#ElseIf IsOfficeConnector Then
  Call OCTrace(svModule, svProcedure)

#Else
  Debug.Print spcAppTitle & "." & svModule & "." & svProcedure & " - " & svInfo
'  call Trace(spcAddInTitle
#End If

End Sub

Private Sub Class_Initialize()
  smModule = TypeName(Me)
End Sub
