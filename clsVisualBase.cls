VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsVisualBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsVisualBase
' Author    : beededea
' Date      : 10/12/2026
' Purpose   :
'---------------------------------------------------------------------------------------

Option Explicit

Private m_Parent As IVisual
Private m_x As Long
Private m_y As Long
Private m_Width As Long
Private m_Height As Long
Private m_Visible As Boolean
Private m_Enabled As Boolean
Private m_Opacity As Long

Private Sub Class_Initialize()
    m_Visible = True
    m_Enabled = True
    m_Opacity = 100
End Sub

Public Property Get x() As Long
    x = m_x
End Property

Public Property Let x(ByVal Value As Long)
    m_x = Value
End Property

Public Property Get y() As Long
    y = m_y
End Property

Public Property Let y(ByVal Value As Long)
    m_y = Value
End Property

Public Property Get Width() As Long
    Width = m_Width
End Property

Public Property Let Width(ByVal Value As Long)
    m_Width = Value
End Property

Public Property Get Height() As Long
    Height = m_Height
End Property

Public Property Let Height(ByVal Value As Long)
    m_Height = Value
End Property

Public Property Get Visible() As Boolean
    Visible = m_Visible
End Property

Public Property Let Visible(ByVal Value As Boolean)
    m_Visible = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = m_Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    m_Enabled = Value
End Property

Public Property Get Opacity() As Long
    Opacity = m_Opacity
End Property
Public Property Let Opacity(ByVal Value As Long)
    If Value < 0 Or Value > 100 Then Err.Raise 5
    m_Opacity = Value
End Property

Public Property Get Parent() As IVisual
    Set Parent = m_Parent
End Property
Public Property Set Parent(ByVal Value As IVisual)
    Set m_Parent = Value
End Property

Public Function GetAbsoluteX() As Long
    GetAbsoluteX = m_X
    If Not m_Parent Is Nothing Then GetAbsoluteX = GetAbsoluteX + m_Parent.GetAbsoluteX
End Function

Public Function GetAbsoluteY() As Long
    GetAbsoluteY = m_Y
    If Not m_Parent Is Nothing Then GetAbsoluteY = GetAbsoluteY + m_Parent.GetAbsoluteY
End Function

Public Property Get EffectiveVisible() As Boolean
    EffectiveVisible = m_Visible
    If Not m_Parent Is Nothing Then EffectiveVisible = EffectiveVisible And m_Parent.EffectiveVisible
End Property

Public Property Get EffectiveEnabled() As Boolean
    EffectiveEnabled = m_Enabled
    If Not m_Parent Is Nothing Then EffectiveEnabled = EffectiveEnabled And m_Parent.EffectiveEnabled
End Property

Public Property Get EffectiveOpacity() As Double
    EffectiveOpacity = m_Opacity / 100#
    If Not m_Parent Is Nothing Then EffectiveOpacity = EffectiveOpacity * m_Parent.EffectiveOpacity
End Property

Public Function ContainsPoint(ByVal x As Long, ByVal y As Long) As Boolean
    Dim ax As Long, ay As Long
    ax = GetAbsoluteX
    ay = GetAbsoluteY
    ContainsPoint = (x >= ax And x < ax + m_Width And y >= ay And y < ay + m_Height)
End Function
