Attribute VB_Name = "basCommand"
Option Explicit

Public Const spcAddInTitle              As String = "icVisions Log Helper"
Public Const spcAppTitle                As String = "Log Helper"
Public Const spcAddInName               As String = "icLogHelper.xla"
Public Const spcAddInVersion            As String = "1.00.0000"    '**** Don't forget to update the custom workbook property to match via basDeveloper.UpdateVersionStamp ****

Public Enum epdReturnCode
  eReturnCodeSuccess = 0
  eReturnCodeFailed = -1
  eReturnCodeCancel = 32755
End Enum

Public Utility As New cUtility

Public Sub FormatActiveSheetForLog()

  Call zzFormatLogSheet(ActiveSheet)

End Sub

Public Sub PasteToNewLogSheet()

  Dim olSheet As Excel.Worksheet
  If PasteAndValidate(olSheet) = False Then Exit Sub
  
  Call zzFormatLogSheet(olSheet)
  Call zzSelectLastException

End Sub

Private Function PasteAndValidate(ByRef orSheet As Worksheet) As Boolean

  'Add a new worksheet to the active workbook
  Set orSheet = ActiveWorkbook.Worksheets.Add()
  
  'Paste the log to the worksheet
  orSheet.Range("A1").Select
  Call orSheet.Paste
  
  'We require a header and 1 row of data to make sure there aren't runtime errors for nonsense conditions
  With orSheet.usedRange.Cells
    If .Count < 24 Then
      Call MsgBox("Please copy log data to the clipboard before using this feature.", vbInformation)
      Exit Function
    End If
  End With
  
  PasteAndValidate = True
  
End Function

Private Sub zzFormatLogSheet(ByVal Sheet As Excel.Worksheet)

  Dim usedRange As Excel.Range
  Set usedRange = Sheet.usedRange
  
  'Start by autofitting column widths and applying an AutoFilter
  With usedRange
    .EntireColumn.AutoFit
    .AutoFilter
  End With

  Call zzFormatHeader
  Call zzFormatTimeColumn
  Call zzHideMachineColumns
  Call zzHighlightExceptions(usedRange)

End Sub

Private Function LogColumn(ByVal evColumn As epdLogColumn) As cLogColumn
  Set LogColumn = basLogStructure.Column(evColumn)
End Function

Private Function LogColumnRange(ByVal evColumn As epdLogColumn) As Excel.Range
  Set LogColumnRange = LogColumn(evColumn).Range
End Function

Private Sub zzFormatHeader()
'Make the top row bold and frozen
  
  Rows("1:1").Font.Bold = True
  
  With ActiveWindow
      .SplitColumn = 0
      .SplitRow = 1
  End With
  ActiveWindow.FreezePanes = True
  
End Sub

Private Sub zzFormatTimeColumn()
'Format the timestamp into standard time format with fractional seconds

  With LogColumnRange(eTime)
    .NumberFormat = "h:mm:ss;@"
    .ColumnWidth = 10.14
  End With
  
End Sub

Private Sub zzHideMachineColumns()
'Hide the Domain and Machine columns, as they're generally constant and identical on every row

  Dim slFrom  As String
  Dim slTo    As String
  
  slFrom = LogColumn(eDomain).Letter
  slTo = LogColumn(eMachine).Letter
  
  Range(slFrom & ":" & slTo).EntireColumn.Hidden = True

End Sub

Private Sub zzHighlightExceptions(usedRange As Excel.Range)

  Dim formulaPrefix As String
  formulaPrefix = ColumnFormulaPrefix(LogColumn(eType))
  
  With usedRange
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Exception", 192, True)     'Red - bold because it's important
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Warning", -16729106, True) 'Yellow/Orange - bold because it's hard to see
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Action", 13369344)         'Dark blue
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Prompt", 9907043)          'Purple
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Information", 32768)       'Dark green
    Call zzHighlightValue(.FormatConditions, formulaPrefix, "Trace", 5263440)           'Dark gray
  End With
  
End Sub

Private Function ColumnFormulaPrefix(Column As cLogColumn)

  Dim col As String
  col = Column.Letter
  
  ColumnFormulaPrefix = "=$" & col & "1:$" & col & "1="
  
End Function

Private Sub zzHighlightValue(ByVal conditions As Excel.FormatConditions, svFormulaPrefix As String, svValue As String, lvColor As Long, Optional bvBold As Boolean = False)
'Passing intrinsic value types byref for performance; treat as byval and do not update.

  With conditions.Add(Type:=xlExpression, Formula1:=svFormulaPrefix & Utility.Quote(svValue))
    .StopIfTrue = False
    With .Font
      .Color = lvColor
      .Bold = bvBold
    End With
  End With

End Sub

Private Function zzSelectLastException() As Long

  Dim lastExceptionCell As Range
  Set lastExceptionCell = LogColumnRange(eType).Find("Exception", LookIn:=xlValues, LookAt:=xlPart, SearchDirection:=xlPrevious)
  
  If lastExceptionCell Is Nothing Then Exit Function
  
  lastExceptionCell.Select
  
End Function

Private Function NewLogSheet() As Excel.Worksheet
  NewLogSheet = PassedOrActiveWorkbook.Worksheets.Add()
End Function
