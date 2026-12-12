VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NumTextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents m_TextBox As MSForms.TextBox
Attribute m_TextBox.VB_VarHelpID = -1
Private m_AllowNegative As Boolean
Private m_AllowDecimalSeparator As Boolean

Public Property Set TextBox(ByVal objTextBox As MSForms.TextBox)
  Set m_TextBox = objTextBox
End Property

Public Property Get TextBox() As MSForms.TextBox
  Set TextBox = m_TextBox
End Property

Public Property Let AllowNegative(ByVal bAllow As Boolean)
  m_AllowNegative = bAllow
End Property

Public Property Get AllowNegative() As Boolean
  AllowNegative = m_AllowNegative
End Property

Public Property Let AllowDecimalSeparator(ByVal bAllow As Boolean)
  m_AllowDecimalSeparator = bAllow
End Property

Public Property Get AllowDecimalSeparator() As Boolean
  AllowDecimalSeparator = m_AllowDecimalSeparator
End Property


Public Property Get valueDouble() As Double
  valueDouble = ToNumber(m_TextBox.text)
End Property

Public Property Get ValueLong() As Long
  ValueLong = CLng(ToNumber(m_TextBox.text))
End Property


Public Property Let valueDouble(ByVal valueDouble As Double)
  m_TextBox.text = ToNumber(valueDouble)
End Property


Private Sub Class_Initialize()
  m_AllowNegative = False
  m_AllowDecimalSeparator = False
End Sub

Private Sub m_TextBox_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Dim sChar As String
  
  sChar = Chr(KeyAscii)
  

  ' Erlaubte Zeichen: Ziffern (0-9) und Backspace (8)
  If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then Exit Sub

  If sChar = Application.DecimalSeparator Then
    If m_AllowDecimalSeparator = False Then
      KeyAscii = 0
      Exit Sub
    End If
    If InStr(1, m_TextBox.text, Application.DecimalSeparator) = 0 Then Exit Sub
  End If

  If sChar = "-" Then
    If m_AllowNegative = True Then
      If m_TextBox.SelStart = 0 And InStr(1, m_TextBox.text, "-") = 0 Then Exit Sub
    End If
  End If

  ' Alle anderen Zeichen unterdrücken
  KeyAscii = 0
End Sub
