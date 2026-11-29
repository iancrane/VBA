Attribute VB_Name = "basCustomDocumentProperties"
Option Explicit

Public Function GetExistingValue(ByVal Workbook As Excel.Workbook, ByVal propertyName As String) As String

  On Error Resume Next
  GetExistingValue = Workbook.CustomDocumentProperties(propertyName).value
  
End Function

Public Function SetValue(ByVal Workbook As Excel.Workbook, ByVal propertyName As String, ByVal value) As Long

  On Error GoTo HandleErr
  
  Dim property As Office.DocumentProperty
  
  If PropertyExists(Workbook, propertyName, property) = False Then
    property = Workbook.CustomDocumentProperties.Add(propertyName)
  End If
  
  property.value = value
  Exit Function
  
HandleErr:
  
  SetValue = Err.Number
  Exit Function
  
End Function

Public Function PropertyExists(ByVal Workbook As Excel.Workbook, ByVal propertyName As String, ByRef property As Office.DocumentProperty) As Boolean

  On Error GoTo HandleErr
  
  property = Workbook.CustomDocumentProperties(propertyName)
  PropertyExists = True
  Exit Function
  
HandleErr:
  
  Exit Function
  
End Function
