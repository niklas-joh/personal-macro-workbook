Attribute VB_Name = "ExampleModule"
' ============================================================================
' EXAMPLE MODULE
' Purpose: Demonstrates VBA module structure for VS Code development
' Author: Your Name
' Date: 2025-01-08
' ============================================================================

Option Explicit

' ============================================================================
' PUBLIC PROCEDURES
' ============================================================================

Sub HelloWorld()
'
' Simple example procedure
'
    MsgBox "Hello from VS Code VBA development!", vbInformation, "Personal Macro Workbook"
End Sub

Function GetCurrentDateTime() As String
'
' Returns current date and time as formatted string
'
    GetCurrentDateTime = Format(Now, "yyyy-mm-dd hh:mm:ss")
End Function

Sub TestErrorHandling()
'
' Demonstrates error handling pattern
'
    On Error GoTo ErrorHandler
    
    ' Intentionally cause an error for demonstration
    Dim result As Double
    result = 1 / 0
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error occurred: " & Err.Description, vbCritical, "Error"
    Debug.Print "Error in TestErrorHandling: " & Err.Description
End Sub

' ============================================================================
' PRIVATE PROCEDURES
' ============================================================================

Private Sub PrivateHelper()
'
' Example private procedure
'
    Debug.Print "This is a private helper procedure"
End Sub
