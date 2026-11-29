VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDDWorksheetWrapper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private smModule As String

Private WithEvents omWorksheet As Excel.Worksheet
Attribute omWorksheet.VB_VarHelpID = -1

Public Sub Initialize(ByVal ovWorksheet As Excel.Worksheet)
  Set omWorksheet = ovWorksheet
End Sub

Public Function XLObject() As Excel.Worksheet
  Set XLObject = omWorksheet
End Function

Private Sub Trace(svProcedure As String, svInfo As String)

#If IsLibertyReports Then
  Call LRTrace(smModule, svProcedure, svInfo)
#Else
  Call OCTrace(smModule, svProcedure, svInfo)
#End If

End Sub

Private Sub Class_Initialize()
  smModule = TypeName(Me)
End Sub

Private Sub omWorksheet_BeforeDoubleClick(ByVal target As Excel.Range, Cancel As Boolean)
  Call Trace("BeforeDoubleClick", target.Address)
  Call WorksheetDoubleClick(target, Cancel)
End Sub

Private Sub Class_Terminate()
  Set omWorksheet = Nothing
End Sub


