Attribute VB_Name = "basLogStructure"
Option Explicit

Public Enum epdLogColumn
  eTime = 1
  eDomain = 2
  eMachine = 3
  eUser = 4
  eType = 5
  eApplication = 6
  eAssembly = 7
  eClass = 8
  eMethod = 9
  eLine = 10
  eMessage = 11
  eState = 12
End Enum

Private nmColumns As VBA.Collection

Public Function Column(ByVal evColumn As epdLogColumn) As cLogColumn
  Set Column = Columns(evColumn)
End Function

Private Property Get Columns() As VBA.Collection

  If nmColumns Is Nothing Then
    Call zzInitialize
  End If

  Set Columns = nmColumns
  
End Property

Private Sub zzInitialize()

  Set nmColumns = New VBA.Collection
  
  Call nmColumns.Add(NewColumn(eTime))
  Call nmColumns.Add(NewColumn(eDomain))
  Call nmColumns.Add(NewColumn(eMachine))
  Call nmColumns.Add(NewColumn(eUser))
  Call nmColumns.Add(NewColumn(eType))
  Call nmColumns.Add(NewColumn(eApplication))
  Call nmColumns.Add(NewColumn(eAssembly))
  Call nmColumns.Add(NewColumn(eClass))
  Call nmColumns.Add(NewColumn(eMessage))
  Call nmColumns.Add(NewColumn(eLine))
  Call nmColumns.Add(NewColumn(eMessage))
  Call nmColumns.Add(NewColumn(eState))
  
End Sub

Private Function NewColumn(ByVal evColumn As epdLogColumn) As cLogColumn
  
  Set NewColumn = New cLogColumn
  With NewColumn
  
    .Index = evColumn
    .Letter = Chr$(64 + .Index)
    
    Select Case evColumn
      Case epdLogColumn.eTime:        .Name = "Time"
      Case epdLogColumn.eDomain:      .Name = "Domain"
      Case epdLogColumn.eMachine:     .Name = "Machine"
      Case epdLogColumn.eUser:        .Name = "User"
      Case epdLogColumn.eType:        .Name = "Type"
      Case epdLogColumn.eApplication: .Name = "Application"
      Case epdLogColumn.eAssembly:    .Name = "Assembly"
      Case epdLogColumn.eClass:       .Name = "Class"
      Case epdLogColumn.eMethod:      .Name = "Method"
      Case epdLogColumn.eLine:        .Name = "Line"
      Case epdLogColumn.eMessage:     .Name = "Message"
      Case epdLogColumn.eState:       .Name = "State"
    End Select
  
  End With
  
End Function
