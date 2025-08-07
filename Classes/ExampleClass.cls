VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExampleClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ============================================================================
' EXAMPLE CLASS
' Purpose: Demonstrates VBA class structure for VS Code development
' Author: Your Name
' Date: 2025-01-08
' ============================================================================

Option Explicit

' ============================================================================
' PRIVATE VARIABLES
' ============================================================================

Private m_Name As String
Private m_Value As Double
Private m_IsInitialized As Boolean

' ============================================================================
' CLASS EVENTS
' ============================================================================

Private Sub Class_Initialize()
    m_Name = "DefaultName"
    m_Value = 0
    m_IsInitialized = True
    Debug.Print "ExampleClass initialized"
End Sub

Private Sub Class_Terminate()
    Debug.Print "ExampleClass terminated"
End Sub

' ============================================================================
' PUBLIC PROPERTIES
' ============================================================================

Public Property Get Name() As String
    Name = m_Name
End Property

Public Property Let Name(ByVal value As String)
    If Len(value) > 0 Then
        m_Name = value
    Else
        Err.Raise vbObjectError + 1, "ExampleClass", "Name cannot be empty"
    End If
End Property

Public Property Get Value() As Double
    Value = m_Value
End Property

Public Property Let Value(ByVal value As Double)
    m_Value = value
End Property

Public Property Get IsInitialized() As Boolean
    IsInitialized = m_IsInitialized
End Property

' ============================================================================
' PUBLIC METHODS
' ============================================================================

Public Function GetInfo() As String
'
' Returns formatted information about the class instance
'
    GetInfo = "Name: " & m_Name & ", Value: " & m_Value
End Function

Public Sub Reset()
'
' Resets the class to default values
'
    m_Name = "DefaultName"
    m_Value = 0
    Debug.Print "ExampleClass reset to defaults"
End Sub

Public Function Calculate(ByVal multiplier As Double) As Double
'
' Performs a calculation with the stored value
'
    Calculate = m_Value * multiplier
End Function
