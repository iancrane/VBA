Attribute VB_Name = "basFunkyXL"
Public Function FirstName(fullName) As String

  Dim separator As Integer
  separator = InStr(1, fullName, " ")
  
  If separator < 1 Then
    FirstName = fullName
  Else
    FirstName = Left$(fullName, separator - 1)
  End If
  
End Function
