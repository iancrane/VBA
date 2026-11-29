VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cToolbar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private smModule As String

Private Const smcToolbarVersion = "1.0"

Private Const smcAddinID As String = "icVisions Log Helper"

'Public Subs
Private Const smcActionPasteNewLog          As String = "PasteToNewLogSheet"

Public Function CreateToolbar() As Long
  
  On Error GoTo HandleErr
  
  'Destroy the existing toolbar if it is from an older version
  Call zzUpgradeToolbar
  
  Call zzCreateToolBar
  Call EnableToolBar(True)
  Exit Function
  
HandleErr:
  
  'Would like to trace here...
  CreateToolbar = Err.Number
  Exit Function
  
End Function

Public Sub DestroyToolbar(Optional ByVal svWhichToolbar As String = "")
  
  Call zzDestroyToolBar(svWhichToolbar)

End Sub

Public Sub EnableToolBar(ByVal bvEnable As Boolean)

  Dim iliButton As Integer
  Dim olToolbar As CommandBar
  
  'Get out if the toolbar does not exist
  If zzGetToolbar(olToolbar) = False Then
    Exit Sub
  End If
    
  'Set the Enabled state of every control on the toolbar
  With olToolbar.Controls
    For iliButton = 1 To .Count
      .Item(iliButton).Enabled = bvEnable
    Next iliButton
  End With
  
End Sub

Public Sub Reset()

  Call DestroyToolbar(smcAddinID)
  Call CreateToolbar

End Sub

Private Sub zzAddToolbarButton(ByVal ovParent As Object, _
                               ByVal svAction As String, _
                               Optional ByVal bvBeginGroup As Boolean = False, _
                               Optional ByVal lviInsertBefore As Long = -1, _
                               Optional ByRef orNewButton As CommandBarButton)

  Dim elStyle         As MsoButtonStyle
  Dim slCaption       As String
  Dim slToolTip       As String
  Dim olPic           As IPictureDisp
  Dim olMask          As IPictureDisp
  
  'Look up the propeties for the button
  If zzLookupButtonPropertiesByAction(svAction, slCaption, slToolTip, olPic, olMask, elStyle) = False Then
    Exit Sub
  End If
  
  'Create the new command button object
  Set orNewButton = zzNewButton(ovParent, lviInsertBefore)
  
  'Delegate the work to zzAddToolbarButtonEx
  Call zzAddToolbarButtonEx(svAction, slCaption, slToolTip, olPic, olMask, orNewButton, bvBeginGroup, elStyle)
  
End Sub

Private Sub zzAddToolbarButtonEx(ByVal svAction As String, _
                                 ByVal svCaption As String, _
                                 ByVal svToolTip As String, _
                                 ByVal ovPic As IPictureDisp, _
                                 ByVal ovMask As IPictureDisp, _
                                 ByVal ovButton As CommandBarButton, _
                                 ByVal bvBeginGroup As Boolean, _
                                 ByVal evStyle As MsoButtonStyle)
  
  'Now add the button and format it
  'Note that the Mask and Picture properties require Excel XP or above
  With ovButton
    .BeginGroup = bvBeginGroup
    .Caption = svCaption
    .OnAction = svAction
    .Style = evStyle
    .Tag = smcAddinID
    .TooltipText = svToolTip
    .Picture = ovPic
    .Mask = ovMask
  End With
  
End Sub

Private Sub zzAddToolbarButtons(ovToolbar As Object)

  'Add the standard toolbar buttons
  Call zzAddToolbarButton(ovToolbar, smcActionPasteNewLog, True)

End Sub

Private Sub zzCreateToolBar()

  'Skip this if the toolbars have already been created
  If zzToolBarExists(smcAddinID) Then
    Exit Sub
  End If
    
  'Create the toolbar
  Dim olToolbar As CommandBar
  Set olToolbar = Application.CommandBars.Add(smcAddinID, , , False)
  
  'Add the buttons to the toolbar
  Call zzAddToolbarButtons(olToolbar)
  
  'Place and show the toolbar
  olToolbar.Visible = True
  olToolbar.Position = msoBarTop
  
End Sub

Private Function zzDestroyLRToolbar(ByVal svWhichToolbar As String) As Long

  On Error GoTo HandleErr
    
  Dim olCommandBar As CommandBar
  
  'First, hide the LR toolbar so you don't see each button being removed
  Application.CommandBars.Item(smcAddinID).Visible = False
  
  'Next remove all LR buttons from wherever they may be
  For Each olCommandBar In Application.CommandBars
  
    'If no specific toolbar was passed, then remove the buttons (Remove All)
    'otherwise only remove the buttons if this is the specified toolbar
    'so user customizations are not obliterated
    If svWhichToolbar = "" Then
      Call zzRemoveToolbarButtons(olCommandBar)
    ElseIf olCommandBar.Name = svWhichToolbar Then
      Call zzRemoveToolbarButtons(olCommandBar)
    End If
    
  Next olCommandBar
  
  'Finally destroy the LR toolbar
  Application.CommandBars.Item(smcAddinID).Delete
  Exit Function
  
HandleErr:
  
  zzDestroyLRToolbar = Err.Number
  Exit Function

End Function

Private Function zzDestroyToolBar(ByVal svWhichToolbar As String)
'Delete the Liberty Reports toolbar if it exists

  On Error Resume Next
  
  Call zzDestroyLRToolbar(svWhichToolbar)
  
End Function

Private Function zzGetToolbar(orToolbar As CommandBar) As Boolean

  zzGetToolbar = zzToolBarExists(smcAddinID, orToolbar)

End Function

Private Function zzLookupButtonPropertiesByAction(ByVal svAction As String, _
                                                  Optional ByRef srCaption As String, _
                                                  Optional ByRef srToolTip As String, _
                                                  Optional ByRef orPic As IPictureDisp, _
                                                  Optional ByRef orMask As IPictureDisp, _
                                                  Optional ByRef erStyle As MsoButtonStyle) _
                                                  As Boolean
  
  
  'Lookup the action and return byref arguments
  Select Case svAction
    Case smcActionPasteNewLog
      erStyle = msoButtonIcon
      srCaption = "New Log Sheet"
      srToolTip = "Create New Log Sheet From Clipboard"
      Set orPic = frmPackrat.imgPasteNewLog.Picture
      Set orMask = frmPackrat.imgPasteNewLogMask.Picture
      
    Case Else
      Exit Function
      
  End Select
  
  'Return True to indicate success
  zzLookupButtonPropertiesByAction = True
  
End Function

Private Function zzNewButton(ByVal ovParent As Object, _
                             Optional ByVal lviInsertBefore As Long = -1) _
                             As CommandBarButton

  If lviInsertBefore > -1 Then
    Set zzNewButton = ovParent.Controls.Add(msoControlButton, , , lviInsertBefore, False)
  Else
    Set zzNewButton = ovParent.Controls.Add(msoControlButton, , , , False)
  End If
  
End Function

Private Function zzRemoveToolbarButton(ByVal ovCommandBar As CommandBar, _
                                       ByVal svAction As String) _
                                       As Long

  On Error GoTo HandleErr
  
  Dim slID As String    'Excel uses the caption as the ID
  
  'Translate the action to the caption
  If zzLookupButtonPropertiesByAction(svAction, srCaption:=slID) = False Then
    Exit Function
  End If
  
  'Delete the button if appropriate
  With ovCommandBar.Controls(slID)
  
    'This check prevents us from removing items from other toolbars
    If .Tag = smcAddinID Then
      Call .Delete
    End If
    
  End With
  
  Exit Function
  
HandleErr:
  
  zzRemoveToolbarButton = Err.Number
  Exit Function
  
End Function

Private Function zzRemoveToolbarButtons(ByVal ovCommandBar As CommandBar) As Long

  On Error GoTo HandleErr
    
  Call zzRemoveToolbarButton(ovCommandBar, smcActionPasteNewLog)
  Exit Function
  
HandleErr:
  
  zzRemoveToolbarButtons = Err.Number
  Exit Function
  
End Function

Private Function zzToolBarExists(ByVal svToolbar As String, _
                                 Optional ByRef orToolbar As CommandBar) _
                                 As Boolean
  
  On Error GoTo HandleErr
  
  Set orToolbar = Application.CommandBars(svToolbar)
  zzToolBarExists = True
  Exit Function
  
HandleErr:
  zzToolBarExists = False
  Exit Function
  
End Function

Private Sub zzUpgradeToolbar()
  
  'Destroy the old toolbar
  Call Me.DestroyToolbar
  
End Sub

Private Sub Class_Initialize()

  smModule = TypeName(Me)
  
End Sub

