VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cExcelLinks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private smModule As String

Private omOwner As cIExcelLinksOwner

Public Sub UpdateLinkToThisXLA(ByVal ovWorkbook As Excel.Workbook, ByVal ovOwner As cIExcelLinksOwner)
  
  On Error GoTo HandleErr
  
  'This operation is not valid for Add-Ins
  'We are only concerned about normal workbooks that reference the passed add-in
  If ovWorkbook.IsAddin Then
    Exit Sub
  End If
  
  'Get the array of Excel Links; exit if there are none
  Dim vlaLinks  As Variant
  vlaLinks = ovWorkbook.LinkSources(xlExcelLinks)
  If IsEmpty(vlaLinks) Then
    Exit Sub
  End If
  
  'This makes it so we don't have to pass these objects around everywhere
  'They get cleaned up in Class_Terminate
  Set omOwner = ovOwner
  
  'We are looking for references to this XLA, so we cache the name to make the string searches faster
  Dim slTargetXLA As String
  slTargetXLA = ThisWorkbook.Name
  
  'Look for a link to our add-in and update it if necessary
  Dim iliLink   As Integer
  For iliLink = LBound(vlaLinks) To UBound(vlaLinks)
  
    Call zzCheckAndUpdateLink(ovWorkbook, slTargetXLA, vlaLinks(iliLink))
    
  Next iliLink
  
HandleErr:

  Exit Sub
  
End Sub

Private Sub zzCheckAndUpdateLink(ByVal ovWorkbook As Excel.Workbook, ByVal svXLA As String, ByVal svLink As String)
  
  Call zzTrace("zzCheckAndUpdateLink", "Inspecting link '" & svLink & "'")
  
  'Skip it if our XLA is not referenced by svLink
  If Not zzLinkReferencesXLA(svXLA, svLink) Then
    Exit Sub
  End If
  
  'Validate and optionally fix the reference
  Call zzEnsureValidLinkReference(ovWorkbook, svXLA, svLink)

End Sub

Private Function zzLinkReferencesXLA(ByVal svXLA As String, ByVal svLink As String) As Boolean

  'Normalize the link reference by setting all slashes to backslashes.  This addresses issues
  'with online sources like SharePoint not being recognized because they use forward slashes.
  Dim slNormalizedPath As String
  slNormalizedPath = Replace$(svLink, "/", "\")
  
  'Return True if the stored link references our add-in
  zzLinkReferencesXLA = (InStr(1, slNormalizedPath, "\" & svXLA, vbTextCompare) > 0)

End Function

Private Sub zzEnsureValidLinkReference(ByVal ovWorkbook As Excel.Workbook, ByVal svXLA As String, ByVal svLink As String)

  'Figure out what the correct path to this XLA file should be
  Dim slCorrectPath   As String
  slCorrectPath = ThisWorkbook.Path & "\" & svXLA
  
  'Exit now if the link is OK
  If StrComp(svLink, slCorrectPath, vbTextCompare) = 0 Then
    Call zzTrace("zzCheckAndUpdateLink", "The link to " & svXLA & " is good.")
    Exit Sub
  End If

  'Fix the link to point to the correct file location
  Call zzUpdateLinkReferenceToXLA(ovWorkbook, svLink, slCorrectPath)

End Sub

Private Sub zzUpdateLinkReferenceToXLA(ByVal ovWorkbook As Excel.Workbook, _
                                       ByVal svFrom As String, _
                                       ByVal svTo As String)

  On Error GoTo HandleErr
  
  'Store the current DisplayAlerts setting and temporarily force it to False
  Dim blOriginalDisplayAlerts As Boolean
  blOriginalDisplayAlerts = Application.DisplayAlerts
  Application.DisplayAlerts = False
  
  'Make sure that multiple worksheets are not selected to prevent runtime errors.
  'This must be done after suppressing alerts or it can cause the message to be displayed per bug 220
  Call zzSelectSingleSheet(ovWorkbook)
  
  'Fix the link
  Call zzTrace("zzUpdateLinkReferenceToXLA", "Updating link from " & svFrom & " to " & svTo)
  Call ovWorkbook.ChangeLink(svFrom, svTo, xlLinkTypeExcelLinks)
  Call zzTrace("zzUpdateLinkReferenceToXLA", "Updating link completed")

ExitSub:

  'Restore the original DisplayAlerts setting
  Application.DisplayAlerts = blOriginalDisplayAlerts
  Exit Sub

HandleErr:

  Call omOwner.HandleUnexpectedError(smModule, "zzUpdateLinkReferenceToXLA", omOwner.ErrInfoList("svFrom", svFrom, "svTo", svTo))
  Resume ExitSub
  
End Sub

Private Sub zzSelectSingleSheet(ovWorkbook As Excel.Workbook)

  On Error GoTo HandleErr
  
  'Make sure that multiple worksheets are not selected to prevent runtime errors.
  Call zzTrace("zzSelectSingleSheet", "Ensuring a single sheet is selected.")
  Call ovWorkbook.ActiveSheet.Select
  Exit Sub
  
HandleErr:
  
  Call zzTrace("zzSelectSingleSheet", Error$)
  Exit Sub
  
End Sub

Private Function zzTrace(Procedure As String, Message As String) As Long
  zzTrace = omOwner.Trace(smModule, Procedure, Message)
End Function

Private Sub Class_Initialize()
  smModule = TypeName(Me)
End Sub

Private Sub Class_Terminate()
  Set omOwner = Nothing
End Sub
