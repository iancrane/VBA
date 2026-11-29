VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDDParameter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private vmValue   As Variant
Private omRange   As Excel.Range

Public Property Get SourceValue() As Variant
  SourceValue = vmValue
End Property

Public Property Let SourceValue(ByVal vvValue As Variant)
  vmValue = vvValue
End Property

Public Property Get DestinationRange() As Excel.Range
  Set DestinationRange = omRange
End Property

Public Property Set DestinationRange(ByVal ovRange As Excel.Range)

  'MergeCells only returns True if the range consists of a single merged area.
  'In such cases, only refer to the top-left cell as the destination
  'Otherwise the user could purposely be supplying a named range of multiple cells, which we want to respect.
  If Utility.ToBool(ovRange.MergeCells) Then
    Set omRange = ovRange.Cells(1, 1)
  Else
    Set omRange = ovRange
  End If
  
End Property

