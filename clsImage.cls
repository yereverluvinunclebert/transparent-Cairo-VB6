VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IVisual

Private m_Base As clsVisualBase

Private Sub Class_Initialize()
    Set m_Base = New clsVisualBase
End Sub

' Forward properties to base

'========================
' Properties
'========================
Private Property Get IVisual_Parent() As IVisual
    Set IVisual_Parent = m_Base.Parent
End Property

Private Property Set IVisual_Parent(ByVal Value As IVisual)
    Set m_Base.Parent = Value
End Property

Public Property Get x() As Long: x = m_Base.x: End Property
Public Property Let x(ByVal v As Long): m_Base.x = v: End Property

Public Property Get y() As Long: y = m_Base.y: End Property
Public Property Let y(ByVal v As Long): m_Base.y = v: End Property

Public Property Get Width() As Long: Width = m_Base.Width: End Property
Public Property Let Width(ByVal v As Long): m_Base.Width = v: End Property

Public Property Get Height() As Long: Height = m_Base.Height: End Property
Public Property Let Height(ByVal v As Long): m_Base.Height = v: End Property

Public Property Set Parent(ByVal v As IVisual)
    Set m_Base.Parent = v
End Property

'========================
' Hook into base
'========================
Public Sub RenderSelf(ByVal hdc As Long)
    
    Dim x As Long
    Dim y As Long
    
    x = m_Base.GetAbsoluteX
    y = m_Base.GetAbsoluteY
    
    ' Your GDI+ draw here
    
End Sub

'========================
' Interface forwarding
'========================
Private Sub IVisual_Render(ByVal hdc As Long)
    ' Inject self render, then let base handle children
    RenderSelf hdc
    m_Base.RenderAll hdc
End Sub

Private Function IVisual_GetAbsoluteX() As Long
    IVisual_GetAbsoluteX = m_Base.GetAbsoluteX
End Function

Private Function IVisual_GetAbsoluteY() As Long
    IVisual_GetAbsoluteY = m_Base.GetAbsoluteY
End Function

Private Function IVisual_HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    Set IVisual_HitTest = m_Base.HitTestAll(x, y)
End Function

Private Sub IVisual_MouseDown(Button As Integer, Shift As Integer, x As Long, y As Long)
    
    Debug.Print "Image clicked at "; x; y
    
End Sub

