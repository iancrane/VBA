Attribute VB_Name = "basDrillDown"
Option Explicit
Private Const smcModule As String = "basDrillDown"

#If IsLibertyReports Then

  Private Const smcProductPrefix As String = "LR"

#Else

  Private Const smcProductPrefix As String = "OC"

#End If

Private bmCalcFinished          As Boolean
Private bmDrillingDown          As Boolean
Private smDDCell                As String
Private vmRefreshAction         As Variant
Private bmDrillDownsInitialized As Boolean
Private emLastResult            As epdReturnCode
Private nmDrillDownValues       As VBA.Collection
Private nmWorksheetWrappers     As VBA.Collection

Private Prefs As New cXlaSettings

Public Sub InitDrillDowns()

  On Error GoTo HandleErr
  
  'Wrap all of the worksheets
  Call zzWrapWorksheets
  Exit Sub
  
HandleErr:

  Call zzLogError("InitDrillDowns")
  Exit Sub

End Sub

Private Sub zzWrapWorksheets()

  'Reset the worksheets collection
  Set nmWorksheetWrappers = New VBA.Collection
  
  'Iterate all open workbooks, adding the worksheets for each
  Dim olWorkbook As Excel.Workbook
  For Each olWorkbook In Application.Workbooks
    Call zzWrapWorksheetsForWorkbook(olWorkbook)
  Next olWorkbook

End Sub

Private Sub zzWrapWorksheetsForWorkbook(ByVal ovWorkbook As Excel.Workbook)

  'Skip add-ins
  If ovWorkbook.IsAddin Then
    Exit Sub
  End If

  'Iterate the worksheets, wrapping each one in turn and adding to the collection
  Dim olWorksheet As Excel.Worksheet
  For Each olWorksheet In ovWorkbook.Worksheets
    Call zzWrapWorksheet(olWorksheet)
  Next olWorksheet

End Sub

Private Sub zzWrapWorksheet(ByVal ovWorksheet As Excel.Worksheet)
  
  'Wrap the passed worksheet so the wrapper can sink its events
  Dim olWrapper As New cDDWorksheetWrapper
  Call olWrapper.Initialize(ovWorksheet)
  
  'Add the wrapper to the collection
  Call nmWorksheetWrappers.Add(olWrapper)
  Call zzTrace("zzWrapWorksheet", ovWorksheet.Name)

  'This proves that at least one worksheet got wrapped and this workbook is ready to respond to double-click events
  bmDrillDownsInitialized = True

End Sub

#If IsLibertyReports Then

Public Function LRDrillDown(DisplayValue As Variant, _
                            RefreshAction As Variant, _
                            ParamArray DestinationSourcePairs() As Variant) As Variant
                            
#Else

Public Function OCDrillDown(DisplayValue As Variant, _
                            RefreshAction As Variant, _
                            ParamArray DestinationSourcePairs() As Variant) As Variant
Attribute OCDrillDown.VB_Description = "Copies values to another location and optionally refreshes details on the destination worksheet."
Attribute OCDrillDown.VB_ProcData.VB_Invoke_Func = " \n17"

#End If

'RefreshAction:
'   True / False - Refresh or not
'   String       - Assume a macro and run it

  'Don't pass to OC until the required arguments have been evaluated by Excel
  If Utility.IsEmpty(DisplayValue, RefreshAction) Then
    Exit Function
  End If
  
  On Error GoTo HandleErr
  
  'Do the drill down
#If IsLibertyReports Then
  LRDrillDown = zzDrillDown(DisplayValue, RefreshAction, DestinationSourcePairs)
#Else
  OCDrillDown = zzDrillDown(DisplayValue, RefreshAction, DestinationSourcePairs)
#End If

HandleErr:
  
  Exit Function
                            
End Function

Private Function zzDrillDown(vvValue As Variant, _
                             vvRefreshAction As Variant, _
                             ByVal vvaParameters As Variant) As Variant

  On Error GoTo HandleErr
  
  'By default, return the passed value
  zzDrillDown = vvValue
  
  'Make sure drilldowns have been initialized. This catches the case where someone types the first drilldown formula into a new workbook.
  If Not bmDrillDownsInitialized Then
    Call InitDrillDowns
  End If
  
  'If we're not drilling down, then it could be that the forumla is being entered on a new worksheet.
  'This is our chance to capture that event and add the worksheet to the collection so a subsequent
  'double-click will work as expected.  Either way, exit the function because we're not actually drilling down now.
  If bmDrillingDown = False Then
    Call zzEnsureSheetIsWrapped
    Exit Function
  End If
  
  'Exit if this DrillDown function is from a cell other than the one initiating the drill-down event
  If StrComp(zzFullCellAddress(Application.Caller), smDDCell, vbTextCompare) <> 0 Then
    Exit Function
  End If
  
  'Process the parameters, returning an error message if appropriate
  Dim slErrorMessage As String
  emLastResult = zzDrillDownEx(vvValue, vvRefreshAction, vvaParameters, slErrorMessage)
  If emLastResult <> eReturnCodeSuccess Then
    zzDrillDown = zzFnErrorRet(slErrorMessage)
  End If
  
ExitFunction:
  
  'We've evaluated the target DrillDown function, so clear the wait loop flag
  bmCalcFinished = True
  Exit Function
  
HandleErr:

  zzDrillDown = zzFnErrorRet(Err.Description)
  Call zzLogError("zzDrillDown")
  Resume ExitFunction

End Function

Private Function zzDrillDownEx(vvValue As Variant, _
                               vvRefreshAction As Variant, _
                               ByVal vvaParameters As Variant, _
                               ByRef srErrorMessage As String) As epdReturnCode
  
  On Error GoTo HandleErr
    
  'Process the parameters
  If zzProcessDrillDownParameters(vvaParameters, srErrorMessage) <> eReturnCodeSuccess Then
    zzDrillDownEx = eReturnCodeFailed
    Exit Function
  End If
  
  'Store the refresh action and worksheet name
  vmRefreshAction = vvRefreshAction
  Exit Function
  
HandleErr:

  zzDrillDownEx = zzFnErrorRet(Err.Description)
  Call zzLogError("zzDrillDownEx")
  Exit Function
                            
End Function

Private Function zzEnsureSheetIsWrapped() As epdReturnCode

  On Error GoTo HandleErr
  
  Dim sheet As Excel.Worksheet
  Set sheet = zzGetUnwrappedSheet()
  If sheet Is Nothing Then
    Call zzTrace("zzEnsureSheetIsWrapped", "Sheet is already wrapped")
    Exit Function
  End If

  Call zzWrapWorksheet(sheet)
  Exit Function

HandleErr:
  zzEnsureSheetIsWrapped = zzLogError("zzEnsureSheetIsWrapped")
  Exit Function
  
End Function

Private Function zzGetUnwrappedSheet() As Excel.Worksheet

  On Error GoTo HandleErr
  
  'Reference the potentially new sheet brought to our attention via user interaction
  Dim newSheet As Excel.Worksheet
  Set newSheet = Application.Caller.Worksheet
  
  'Iterate the collection of wrappers to see if the new sheet has already been wrapped
  If zzIsWrapped(newSheet) Then
    Set zzGetUnwrappedSheet = Nothing  'Doubt that this is actually required
  Else
    Set zzGetUnwrappedSheet = newSheet
  End If
  
  Exit Function
  
HandleErr:
  
  Call zzTrace("zzGetUnwrappedSheet", "Caller was not a worksheet")
  Set zzGetUnwrappedSheet = Nothing 'Doubt that this is actually required
  
End Function

Private Function zzIsWrapped(ByVal ovWorksheet As Excel.Worksheet) As Boolean

  Dim wrapper As cDDWorksheetWrapper
  For Each wrapper In nmWorksheetWrappers
    If wrapper.XLObject Is ovWorksheet Then
      zzIsWrapped = True
      Exit Function
    End If
  Next wrapper
  
End Function

Private Function zzFnErrorRet(svDescription As String) As String
  zzFnErrorRet = "#" & smcProductPrefix & "DrillDown - " & svDescription
End Function

Private Function zzProcessDrillDownParameters(ByVal vvaParameters As Variant, ByRef srErrorMessage As String) As epdReturnCode

  'The count of the parameters, adjusting for the zero-based array index
  Dim ilnParameters As Integer
  ilnParameters = UBound(vvaParameters) + 1
  
  'Make sure there is at least one parameter
  If ilnParameters < 1 Then
    srErrorMessage = "No Destination specified"
    zzProcessDrillDownParameters = eReturnCodeFailed
    Exit Function
  End If
  
  'Make sure the parameters are matched pairs
  If (ilnParameters Mod 2) = 1 Then
    srErrorMessage = "Mismatched Destination/Source pairs"
    zzProcessDrillDownParameters = eReturnCodeFailed
    Exit Function
  End If
  
  'Clear any previous parameters
  Set nmDrillDownValues = Nothing
  
  'Add the new parameters to the module-level collection for the procedure that executes the drill down action
  Dim iliParameter As Integer
  For iliParameter = LBound(vvaParameters) To UBound(vvaParameters) - 1 Step 2
    
    'Add this Parameter=Value pair to the collection
    zzProcessDrillDownParameters = zzProcessDrillDownParameter(vvaParameters, iliParameter, srErrorMessage)
    If zzProcessDrillDownParameters <> eReturnCodeSuccess Then
      Exit Function
    End If
    
  Next iliParameter
  
End Function

Private Function zzProcessDrillDownParameter(ByVal vvaParameters As Variant, _
                                             ByVal iviParameter As Integer, _
                                             ByRef srErrorMessage As String) As epdReturnCode
  Dim destination As Excel.Range
  
  'Convert the destination into a range if it's currently passed as a literal value
  zzProcessDrillDownParameter = zzGetRange(destination, vvaParameters, iviParameter, False, srErrorMessage)
  If zzProcessDrillDownParameter <> eReturnCodeSuccess Then
    Exit Function
  End If
    
  'Create a new instance of the drill down parameter class
  Dim olParameter As New cDDParameter
  With olParameter
    Set .DestinationRange = destination
    Let .SourceValue = vvaParameters(iviParameter + 1)
  End With
  
  'Add it to the collection
  Call zznDrillDownValues.Add(olParameter)
  
End Function

Private Function zzGetRange(ByRef target As Variant, _
                            ByVal vvaParameters As Variant, _
                            ByVal index As Integer, _
                            ByVal isSource As Boolean, _
                            ByRef srErrorMessage As String) As epdReturnCode
                            
'This routine addresses Bug 45 - Drilldown function can lead to many extraneous recalculations; http://www.event1support.com/tracker/show_bug.cgi?id=45

  On Error GoTo HandleErr
  
  'Use the destination range directly if passed, otherwise interpret it as a Range key
  If TypeOf vvaParameters(index) Is Excel.Range Then
    Set target = vvaParameters(index)
  Else
    Set target = Application.Range(vvaParameters(index))
  End If
  
  Exit Function

HandleErr:

  'Special case for Source, which can actually just be a literal value, otherwise report an error
  If isSource Then
    target = vvaParameters(index)
  Else
  
    'Figure out the ordinal position of the argument for messaging so we can describe which argument the user should be concerned about --
    '  Add 2 to account for the first two function arguments that are not in the array
    '  and 1 more to convert the zero-based array to 1-based human counter value
    srErrorMessage = "invalid " & IIf(isSource, "Source", "Destination") & " specified for argument " & index + 3
    zzGetRange = eReturnCodeFailed
  
  End If
  
  Exit Function

End Function

Public Sub WorksheetDoubleClick(ByVal ovClickedCell As Excel.Range, _
                                ByRef brCancel As Boolean)
                                
  On Error GoTo HandleErr
  
  'Make sure that the clicked cell's formula contains a DrillDown function
  If Not zzIsDrillDownCell(ovClickedCell) Then
    Call zzTrace("WorksheetDoubleClick", "Ignoring non-drilldown cell")
    Exit Sub
  End If
  
  'Make sure the calling workbook doesn't already have its own VBA DrillDown - many were originally sold that way.
  If zzIsDrillDownInternal(ovClickedCell.Parent.Parent) Then
    Call zzTrace("WorksheetDoubleClick", "Deferring to workbook's internal " & smcProductPrefix & "DrillDown implementation")
    Exit Sub
  End If
  
  'Set user feedback and execute the drill down
  Call zzWorksheetDoubleClickUI(ovClickedCell, brCancel)
  Exit Sub
  
HandleErr:
  Call Utility.HandleUnexpectedError(smcModule, "WorksheetDoubleClick", zzModuleState)
  Exit Sub

End Sub

Private Function zzIsDrillDownCell(ByVal ovCell As Excel.Range) As Boolean

  
  On Error GoTo HandleErr
  
  'Start by getting the formula.  This can generate a runtime error if the cell is merged.
  Dim slFormula As String
  slFormula = ovCell.Formula
  
  'Return True if it contains the drilldown function
  zzIsDrillDownCell = (InStr(1, slFormula, smcProductPrefix & "DrillDown(", vbTextCompare) <> 0)
  
HandleErr:

  Call zzTrace("zzIsDrillDownCell", slFormula)
  Exit Function
  
End Function

Private Function zzIsDrillDownInternal(ByVal ovWorkbook As Excel.Workbook) As Boolean
  
  On Error GoTo HandleErr
  
  'Try to call DrillDown in the workbook itself
  Call Application.Run("'" & ovWorkbook.Name & "'!" & smcProductPrefix & "DrillDown", "DrillDownTest", False, "TestArg1", "TestArg2")
  
  'No error means the workbook has its own implememntation of DrillDown
  zzIsDrillDownInternal = True
  Exit Function
  
HandleErr:
  
  'Error means the workbook itself doesn't have an internal implementation of DrillDown, so return False
  Exit Function
  
End Function

Private Sub zzWorksheetDoubleClickUI(ByVal ovClickedCell As Excel.Range, _
                                     ByRef brCancel As Boolean)

  Application.Cursor = xlWait
  Call zzWorksheetDoubleClickEx(ovClickedCell, brCancel)
  Application.Cursor = xlDefault

End Sub

Private Sub zzExecuteDrillDown(ByVal ovClickedCell As Excel.Range)

  On Error GoTo HandleErr
  
  'Get a reference to the source worksheet (where the DrillDown function was double clicked)
  Dim olSourceWorksheet As Excel.Worksheet
  Set olSourceWorksheet = ovClickedCell.Parent
  
  'Try to prevent redundant calculations - and keep track if we did
  Dim blReEnableCalculations As Boolean
  Call zzTryToPreventRedundantCalculations(blReEnableCalculations, olSourceWorksheet)
  
  'Poke in the destination parameters and refresh the details
  Call zzExecuteDrillDownEx(olSourceWorksheet.Parent)
  
  'Restore the original calculation state on the source sheet
  If blReEnableCalculations Then
    olSourceWorksheet.EnableCalculation = True
  End If

  Exit Sub
  
HandleErr:
  
  Call zzLogError("zzExecuteDrillDown")
  Exit Sub
  
End Sub

Private Sub zzTryToPreventRedundantCalculations(ByRef brReEnable As Boolean, ByVal ovSourceWorksheet As Excel.Worksheet)
'Try to turn off calculations for the source sheet so we don't have multiple passes
'of redundant calculations as a result of poking the parameter values into the
'destination sheet's cells (because those cells are passed to this function as
'input values, misleading Excel to believe that the formulas are dependent and
'need to be recalculated.  This is extra bad since typcially many DrillDown formulas
'will all point to the same cells on the destination sheet.  Turning off calculations
'on the source sheet fixes that, as long as the source is not also the destination,
'in which case we have to allow the redundant recalcs to happen so any formulas in
'the detail query recalculate as needed.

  On Error GoTo HandleErr
  
  'Check the initial state of the source worksheet - if it is already disabled
  'then we sure don't want to enable it when done.
  If ovSourceWorksheet.EnableCalculation = False Then
    Exit Sub
  End If
  
  'Iterate the collection of destination parameters and bail out if
  'any of them are on the source worksheet.
  Dim iliParameter As Integer
  For iliParameter = 1 To zznDrillDownValues.Count
    If zzIsParameterDestinationOnSheet(zznDrillDownValues(iliParameter), ovSourceWorksheet) Then
      Call zzTrace("zzTryToPreventRedundantCalculations", "Parameter " & iliParameter & " is on the source sheet.")
      Exit Sub
    End If
  Next iliParameter
  
  'OK, disable the worksheet and notify the caller that it needs to be re-enabled
  brReEnable = True
  ovSourceWorksheet.EnableCalculation = False
  Exit Sub
  
HandleErr:
  
  Call zzLogError("zzTryToPreventRedundantCalculations")
  Exit Sub
  
End Sub

Private Function zzIsParameterDestinationOnSheet(ByVal ovDDParameter As cDDParameter, ByVal ovSheet As Excel.Worksheet) As Boolean
  
  On Error GoTo HandleErr
  
  zzIsParameterDestinationOnSheet = (ovDDParameter.DestinationRange.Parent Is ovSheet)
  Exit Function
  
HandleErr:
  
  Call zzLogError("zzIsParameterDestinationOnSheet")
  Exit Function
  
End Function

Private Sub zzExecuteDrillDownEx(ByVal ovWorkbook As Excel.Workbook)
                                 
  On Error GoTo HandleErr
    
  'Set parameter values for target worksheet
  If zzAssignParameterValuesToDestinationRanges <> eReturnCodeSuccess Then
    Exit Sub
  End If
  
  'Get reference to destination worksheet
  Dim olSheet  As Excel.Worksheet
  Set olSheet = zznDrillDownValues(1).DestinationRange.Worksheet
  
  'Update back link to it
  Call zzUpdateBackLink(olSheet, Application.Selection)
  
  'Activate the worksheet
  olSheet.Activate
  
  'Refresh the worksheet
  Call zzExecuteRefreshAction(ovWorkbook, olSheet)
  
  'Clean up
  Set olSheet = Nothing
  Exit Sub
  
HandleErr:
  Call Utility.HandleUnexpectedError(smcModule, "zzExecuteDrillDownEx", zzModuleState)
  Exit Sub

End Sub

Private Function zzExecuteRefreshAction(ByVal ovWorkbook As Excel.Workbook, ByVal ovSheet As Excel.Worksheet) As epdReturnCode

  If IsError(vmRefreshAction) Then
    Call MsgBox("The Refresh Action argument is not valid.  No action will be taken.", vbInformation)
    zzExecuteRefreshAction = eReturnCodeFailed
    Exit Function
  End If
  
  'If not auto-refreshing, bail out now
  If vmRefreshAction = False Then
    Call zzTrace("zzExecuteDrillDown", "No refresh action specified")
    Exit Function
  End If
  
  ovSheet.EnableCalculation = False
  zzExecuteRefreshAction = zzExecuteRefreshActionEx(ovWorkbook, ovSheet)
  ovSheet.EnableCalculation = True

End Function

Private Function zzExecuteRefreshActionEx(ByVal ovWorkbook As Excel.Workbook, ByVal ovSheet As Excel.Worksheet) As epdReturnCode

  If TypeName(vmRefreshAction) = "String" Then
    Call zzExecuteRefreshActionMacro(ovWorkbook)
  Else
    Call zzTrace("zzExecuteRefreshActionEx", "Refreshing queries")
    Call zzRefreshQueries(ovSheet)
  End If

End Function

Private Function zzExecuteRefreshActionMacro(ByVal ovWorkbook As Excel.Workbook) As epdReturnCode

  On Error GoTo TryUnqualified
  
  Call zzTrace("zzExecuteRefreshActionMacro", "Running " & vmRefreshAction)
  Call Application.Run("'" & ovWorkbook.Name & "'!" & vmRefreshAction)
  Exit Function
  
TryUnqualified:
  
  On Error GoTo HandleErr
  
  Call Application.Run(vmRefreshAction)
  Exit Function
  
HandleErr:
  
  zzExecuteRefreshActionMacro = zzLogError("zzExecuteRefreshActionMacro")
  Exit Function
  
End Function

Private Function zzFullCellAddress(ByVal ovCell As Excel.Range) As String

  zzFullCellAddress = "[" & ovCell.Worksheet.Parent.Name & "]!'" & ovCell.Worksheet.Name & "'!" & ovCell.Address

End Function

Private Function zzWorksheetKey(ByVal ovSheet As Excel.Worksheet) As String

  zzWorksheetKey = ovSheet.Parent.Name & vbTab & ovSheet.Name

End Function

Private Function zznDrillDownValues() As VBA.Collection

  If nmDrillDownValues Is Nothing Then
    Set nmDrillDownValues = New VBA.Collection
  End If
  
  Set zznDrillDownValues = nmDrillDownValues

End Function

Private Function zzRefreshQueries(ByVal ovWorksheet As Excel.Worksheet) As Long

  On Error GoTo HandleErr

  Dim olQuery As QueryTable
  
  For Each olQuery In ovWorksheet.QueryTables
    Call olQuery.Refresh(False)
  Next olQuery
  
ExitFunction:
  Set olQuery = Nothing
  Exit Function
  
HandleErr:
  zzRefreshQueries = Utility.HandleUnexpectedError(smcModule, "zzRefreshQueries", zzModuleState)
  Resume ExitFunction

End Function

Private Function zzAssignParameterValuesToDestinationRanges() As epdReturnCode

  On Error GoTo HandleErr

  Dim ili      As Integer
 
  'Iterate the collection of parameters and set the target values.
  For ili = 1 To zznDrillDownValues.Count
    
    'Process the parameter, bailing out on error so we don't see a bunch of repeat messages
    zzAssignParameterValuesToDestinationRanges = zzSetParameter(zznDrillDownValues(ili))
    If zzAssignParameterValuesToDestinationRanges <> eReturnCodeSuccess Then
      Exit Function
    End If
    
  Next ili

  Exit Function
  
HandleErr:
  zzAssignParameterValuesToDestinationRanges = Utility.HandleUnexpectedError(smcModule, "zzAssignParameterValuesToDestinationRanges", zzModuleState)
  Exit Function

End Function

Private Function zzSetParameter(ByVal ovParam As cDDParameter) As epdReturnCode

  On Error GoTo HandleErr

  Call zzTrace("zzSetParameter", "Set " & ovParam.DestinationRange.Address & " to '" & ovParam.SourceValue & "'")
  ovParam.DestinationRange.Value = ovParam.SourceValue
  Exit Function
  
HandleErr:
  zzSetParameter = Utility.HandleUnexpectedError(smcModule, "zzSetParameter", zzModuleState)
  Exit Function

End Function

Private Sub zzUpdateBackLink(ByVal ovWorksheet As Excel.Worksheet, _
                             ByVal ovTarget As Excel.Range)
                             
  On Error GoTo HandleErr
  
  Dim olBackLink As Excel.Range
  Set olBackLink = ovWorksheet.Range("BackLink")
  
  Call ovWorksheet.Hyperlinks.Add(olBackLink, "", "'" & ovTarget.Worksheet.Name & "'!" & ovTarget.Address, "Go back to " & ovTarget.Worksheet.Name, "« Back")
  
HandleErr:
  Exit Sub

End Sub

Private Function zzWaitForCalculation() As epdReturnCode

  'How long should we wait before prompting the user to break the loop?
  Dim waitUntil As Long
  waitUntil = zzGetNewDrillDownCompletionDeadline()
  
  'Sleep Loop until Excel is done calculating or the timeout occurs and the user opts to cancel waiting
  While (Application.CalculationState <> xlDone) Or (bmCalcFinished = False)
    
    If zzUserCancelsWaiting(waitUntil) Then
      zzWaitForCalculation = eReturnCodeCancel
      Exit Function
    End If
    
    Call Utility.Sleep(100)
    
  Wend

End Function

Private Function zzGetNewDrillDownCompletionDeadline() As Long
  zzGetNewDrillDownCompletionDeadline = Utility.GetTickCount + (Prefs.WaitForDrillDownSeconds * 1000)
End Function

Private Function zzUserCancelsWaiting(ByRef lrCompletionDeadline As Long) As Boolean

  'Wait until the deadline to prompt
  If Utility.GetTickCount < lrCompletionDeadline Then
    Exit Function
  End If
  
  Dim slPoundRefMessage As String
  Call zzCheckForPoundRefs(slPoundRefMessage)
  
  'Allow the user to keep waiting or opt out
  If vbYes = MsgBox("Excel is taking a long time to finish calculations. " & slPoundRefMessage & "Do you want to keep waiting?", vbYesNo Or vbDefaultButton2 Or vbQuestion) Then
    lrCompletionDeadline = zzGetNewDrillDownCompletionDeadline()
    DoEvents  'This allows Excel to redraw so the message goes away
  Else
    zzUserCancelsWaiting = True
  End If
  
End Function

Private Function zzCheckForPoundRefs(ByRef srMessage)

  Dim sheetName As String
  If zzPoundRefExists(sheetName) Then
    srMessage = vbCrLf & vbCrLf & "This may be caused by #REF cells on the " & sheetName & " sheet or elsewhere in the workbook." & vbCrLf & vbCrLf
  End If
  
End Function

Private Function zzPoundRefExists(ByRef srSheetName) As Boolean

  Dim sheet As Excel.Worksheet
  
  For Each sheet In ActiveWorkbook.Worksheets
    If zzPoundRefExistsInWorksheet(sheet) Then
      srSheetName = sheet.Name
      zzPoundRefExists = True
      Exit Function
    End If
  Next sheet

End Function

Private Function zzPoundRefExistsInWorksheet(ByVal ovSheet As Excel.Worksheet) As Boolean
  zzPoundRefExistsInWorksheet = (zzWorksheetPoundRefCount(ovSheet) > 0)
End Function

Private Function zzWorksheetPoundRefCount(ByVal ovSheet As Excel.Worksheet) As Long

  On Error GoTo HandleErr
  
  zzWorksheetPoundRefCount = ovSheet.UsedRange.Find("#REF!", LookIn:=xlFormulas, LookAt:=xlPart).Count
  
HandleErr:
  Exit Function
End Function

Private Sub zzWorksheetDoubleClickEx(ByVal ovClickedCell As Excel.Range, _
                                     ByRef brCancel As Boolean)

  On Error GoTo HandleErr
  
  'Cancel the default action of the double click, which is to switch to edit mode.
  brCancel = True
  
  'Evaluate the DrillDown function so that parameter values get stored.
  bmDrillingDown = True
  bmCalcFinished = False
  
  smDDCell = zzFullCellAddress(ovClickedCell)
  Call zzTrace("zzWorksheetDoubleClickEx", "Drilling down on " & smDDCell)
  Call ovClickedCell.Dirty
  
  'If the wait loop was canceled, also assign cancel to emLastResult
  'otherwise emLastResult indicates if all of the function parameters were valid
  'so don't just blindly assign emLastResult = zzWaitForCalculation()
  If zzWaitForCalculation() <> eReturnCodeSuccess Then
    emLastResult = eReturnCodeCancel
  End If
  
  'Clear
  smDDCell = ""
  bmDrillingDown = False
  
  'Execute the drill-down
  If emLastResult = eReturnCodeSuccess Then
    Call zzExecuteDrillDown(ovClickedCell)
  End If
  
  Exit Sub
  
HandleErr:
  Call Utility.HandleUnexpectedError(smcModule, "zzWorksheetDoubleClickEx", zzModuleState)
  Exit Sub

End Sub

Private Function zzModuleState() As String
  zzModuleState = Utility.ErrInfoList("bmDrillDownsInitialized", bmDrillDownsInitialized, "bmCalcFinished", bmCalcFinished, "bmDrillingDown", bmDrillingDown, "smDDCell", smDDCell, "vmRefreshAction", IIf(IsError(vmRefreshAction), "Error", vmRefreshAction))
End Function

Private Function zzLogError(ByVal svProcedure As String) As Long

  #If IsLibertyReports Then
    zzLogError = LRLogError(smcModule, svProcedure, "zzLogError", Err.Number, "Description=" & Err.Description & ", State=" & zzModuleState)
  #Else
    zzLogError = OCLogError(smcModule, svProcedure, "zzLogError", Err.Number, "Description=" & Err.Description & ", State=" & zzModuleState)
  #End If

End Function

Private Sub zzTrace(svProcedure As String, _
                    svMessage As String)

  #If IsLibertyReports Then
    Call LRTrace(smcModule, svProcedure, svMessage)
  #Else
    Call OCTrace(smcModule, svProcedure, svMessage)
  #End If

End Sub



