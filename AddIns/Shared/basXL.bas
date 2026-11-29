Attribute VB_Name = "basXL"
Option Explicit

Public Function ColumnLetter(ByVal lvColumnNumber As Long) As String
'This function returns the column letter for a given column number.

  Dim llColumn As Long
  Dim slResult As String
  
  'Bail out if out of range.
  If lvColumnNumber <= 0& Then
    Exit Function
  End If
  
  'Function accepts 1-based column number but we need it to be 0-based.
  llColumn = lvColumnNumber - 1&
  
  'Determine least-significant column letter.
  slResult = Chr$(65& + (llColumn Mod 26&))
  
  'Elimniate a power of 26
  llColumn = (llColumn \ 26&)
  
  'Add most-significant column letter(s) by calling this function recurrsively.
  slResult = ColumnLetter(llColumn) & slResult
    
  'Return result
  ColumnLetter = slResult

End Function

Public Sub ResolvePendingManualCalculations()

  'If calculations are disabled but there are pending calculations, we tell Excel to perform a calculation
  'because we might have queries with parameters that depend on calculated values.
  If Application.Calculation <> xlCalculationManual Then Exit Sub
  If Application.CalculationState <> xlPending Then Exit Sub
  Call Application.Calculate
  
End Sub

Public Function PassedOrActiveWorkbook(Optional ByVal ovWorkbook As Excel.Workbook) As Excel.Workbook

  On Error GoTo HandleErr
  
  'Return the passed workbook (if one is passed)
  If Not ovWorkbook Is Nothing Then
    Set PassedOrActiveWorkbook = ovWorkbook
    Exit Function
  End If
  
  'For speed, assume Caller is a range and access the parent of it's worksheet
  'for the workbook from which the call originates.
  Set PassedOrActiveWorkbook = Application.Caller.Worksheet.Parent
  Exit Function
  
HandleErr:
  
  'We need *something* so use the active workbook -- this is what OC2 *used* to do in all cases.
  'The ActiveWorkbook will be the right one in most cases.  It could cause a problem
  'if a dependency in another open workbook causes a formula from there to be recalculated here.
  Set PassedOrActiveWorkbook = Application.ActiveWorkbook
  Exit Function

End Function

Public Function QualifyMacro(svMacroName As String, Optional ByVal ovWorkbook As Excel.Workbook) As String

  Dim slWorkbookName As String
  slWorkbookName = PassedOrActiveWorkbook(ovWorkbook).Name
  
  QualifyMacro = "'" & slWorkbookName & "'!" & svMacroName
  
End Function
