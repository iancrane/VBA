VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cLogColumn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name   As String
Public Letter As String
Public Index  As Integer

Public Property Get Range()
  Set Range = Columns(Letter & ":" & Letter)
End Property

Public Sub SelectAll()
  Range.Select
End Sub
