VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private smModule As String

Private nmEvents                      As New VBA.Collection
Private omOwner                       As cIEventsOwner

Public Function Initialize(ByVal ovOwner As cIEventsOwner) As epdReturnCode
  
  On Error GoTo HandleErr
  
  Set omOwner = ovOwner
  Exit Function
  
HandleErr:
  
  Initialize = Err.Number
  Exit Function
  
End Function

Public Function Raise(ByVal ovWorkbook As Excel.Workbook, ByRef svEventName As String) As epdReturnCode
  
  On Error GoTo HandleErr
  
  'Increment the recursion counter and exit if recursing detected
  Raise = zzIncrementEventCounter(svEventName)
  If Raise <> eReturnCodeSuccess Then
    Exit Function
  End If

  'Execute the event procedure in the calling workbook
  Raise = zzRaiseEvent(ovWorkbook, svEventName)
  
ExitFunction:
  
  'Decrement the recursion counter
  Call zzDecrementEventCounter(svEventName)
  Exit Function
  
HandleErr:
  
  Raise = zzTraceErr("Raise", "svEventName=" & svEventName & ", Error$=" & Error$)
  Resume ExitFunction
  
End Function

Private Function zzRaiseEvent(ByVal ovWorkbook As Excel.Workbook, _
                              ByRef svEventName As String, _
                              Optional lvOperationReturnCode As Variant, _
                              Optional brNotImplemented As Boolean) _
                              As epdReturnCode

'lvOperationReturnCode is actually a variant so we can use IsMissing to test for it.

  On Error GoTo HandleErr
  
  'Construct a qualified macro reference
  Dim slMacro As String
  slMacro = QualifyMacro(svEventName, ovWorkbook)
  
  'Call it with zero or one arguments depending on if lvOperationReturnCode was passed
  If IsMissing(lvOperationReturnCode) Then
    zzRaiseEvent = omOwner.ToLong(Application.Run(slMacro))
  Else
    zzRaiseEvent = omOwner.ToLong(Application.Run(slMacro, lvOperationReturnCode))
  End If

  Exit Function
  
HandleErr:

  Select Case Err.Number
    
    'The macro exists but requires a different number of arguments than what we passed.
    'Set brNotImplemented so the caller knows to retry with different arguments.
    Case 449, 450
      brNotImplemented = True
    
    'Could be that the macro doesn't exist, or there could have been a different error
    'whose code we would like to return, but nearly all Excel errors return 1004 as the
    'number and descriptions vary by version of Excel and scenario, so I'm kind of stuck
    'just assuming any 1004 is related to our macro existing and matching the call.
    Case 1004
      brNotImplemented = True
    
    'Otherwise return the error code
    Case Else
      zzRaiseEvent = Err.Number
    
  End Select

  Exit Function
  
End Function

Public Function RaiseAfter(ByVal ovWorkbook As Excel.Workbook, ByRef svEventName As String, ByVal lvOperationReturnCode As Long) As epdReturnCode
  
  On Error GoTo HandleErr
  
  'First try to call the event procedure without passing lvOperationReturnCode
  'Execute the event procedure in the calling workbook
  Dim blIsNotImplemented As Boolean
  RaiseAfter = zzRaiseEvent(ovWorkbook, svEventName, , blIsNotImplemented)
  
  'If that didn't work, try it again, this time passing along the Before event's return value
  If blIsNotImplemented Then
    RaiseAfter = zzRaiseEvent(ovWorkbook, svEventName, lvOperationReturnCode)
  End If
  
  Exit Function
  
HandleErr:
  
  RaiseAfter = zzTraceErr("RaiseAfter", "svEventName=" & svEventName & ", lvOperationReturnCode=" & lvOperationReturnCode & ", blIsNotImplemented=" & blIsNotImplemented & ", Error$=" & Error$)
  Exit Function
  
End Function

Private Function zzDecrementEventCounter(svEventName As String) As epdReturnCode

  Dim olEvent As cEvent
  
  'Reference the event object
  Call zzSafeGetEvent(olEvent, svEventName)

  'Decrement the call stack counter
  olEvent.Count = olEvent.Count - 1
  
  'Restore prompts if we've popped the entire stack
  If olEvent.Count < 1 Then
    olEvent.SuppressPrompts = False
  End If
  
End Function

Private Function zzIncrementEventCounter(svEventName As String) As epdReturnCode

  Dim olEvent As cEvent
  
  'Get a reference to this event object
  Call zzSafeGetEvent(olEvent, svEventName)
  
  'If the counter value exceeds a threshold, we're likely recursing and so we prompt to let the user cancel
  If (olEvent.Count > 0) And (olEvent.SuppressPrompts = False) Then
    If vbCancel = MsgBox("It appears that you triggered the " & svEventName & " event " & _
                         "from within the event itself.  " & vbCrLf & vbCrLf & _
                         "If so, then continuing may lead to an error." & vbCrLf & vbCrLf & _
                         "Do you want to continue?", vbOKCancel Or vbExclamation Or vbDefaultButton2) Then
      Call MsgBox("It is recommended that you either delete and recreate the " & svEventName & " macro, or edit the macro to remove any calls that would trigger the " & svEventName & " event.", vbInformation)
      olEvent.SuppressPrompts = True
      zzIncrementEventCounter = eReturnCodeCancel
      Exit Function
    End If
    
  End If
  
  'Increment the counter value
  olEvent.Count = olEvent.Count + 1
  
End Function

Private Function zzSafeGetEvent(ByRef orEvent As cEvent, svEventName As String) As epdReturnCode

  On Error GoTo HandleErr
  
  'Get the existing instance if there is one
  Set orEvent = nmEvents(svEventName)
  Exit Function
  
HandleErr:
  
  'Add a new instance for the specified event and return that
  Set orEvent = New cEvent
  Call nmEvents.Add(orEvent, svEventName)
  Exit Function
  
End Function

Private Function zzTraceErr(svProc As String, svMessage As String) As epdReturnCode

  zzTraceErr = eReturnCodeFailed
  
  On Error Resume Next
  Call omOwner.Trace(smModule, svProc, svMessage)
  
End Function

Private Sub Class_Initialize()
  smModule = TypeName(Me)
End Sub

Private Sub Class_Terminate()
  Set nmEvents = Nothing
  Set omOwner = Nothing
End Sub


