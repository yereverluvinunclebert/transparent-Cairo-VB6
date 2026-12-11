VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cImageGDIP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : cImageGDIP
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : A class that encapsulates the properties of an image.
'
' Usage     : An image is is written to an cGdipImageListimagelist (dictionary)
'             The image is extracted from the imageList when required
'             The resulting GDIP bitmap is passed to this class with other characteristics defined and that image is rendered upon the screen.
'---------------------------------------------------------------------------------------

Option Explicit

Implements IVisual

Private m_Parent As IVisual

' local member property holders for this class

Private mLeft As Long
Private mTop As Long
Private m_Height As Long
Private mWidth As Long
Private mIndex As Integer
Private mOpacity As Integer
Private mName As String
Private mVisible As Boolean
Private mEnabled As Boolean

Private mScaleSize As Single
Private mRotate As Single
Private mTooltip As String
Private mBitmap As Long
Private mRotationPointX As Long
Private mRotationPointY As Long

Private mBmpData As BitmapData
Private mScan0 As Long
Private mStride As Long
Private mLocked As Boolean

'Private mRefresh As Boolean ' function

' public mouseDown events for an object of this class
Public Event MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
Public Event MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Public Event MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

'---------------------------------------------------------------------------------------
' Procedure : Class_Initialize
' Author    : beededea
' Date      : 13/12/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Class_Initialize()

    On Error GoTo Class_Initialize_Error

     mLeft = 0
     mTop = 0
     m_Height = 0
     mWidth = 0
     mIndex = 0
     mOpacity = 100
     mName = vbNullString
     mVisible = True
     mEnabled = True
     mScaleSize = 1
     mRotate = 0
     mTooltip = vbNullString
     mBitmap = 0

    On Error GoTo 0
    Exit Sub

Class_Initialize_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Initialize of Class Module cImageGDIP"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Class_Terminate
' Author    : beededea
' Date      : 04/01/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Class_Terminate()
    On Error GoTo Class_Terminate_Error
    
    Call UnlockBitmap
      
    ' The image list owns the underlying GDI+ bitmap.
    ' This object merely borrows its handle.
    mBitmap = 0
    
    On Error GoTo 0
    Exit Sub

Class_Terminate_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Terminate of Class Module cImageGDIP"
End Sub
'---------------------------------------------------------------------------------------
' Property  : Index
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : property to store an index that may be useful (not a control array)
'---------------------------------------------------------------------------------------
'
Public Property Get index() As Integer
   On Error GoTo IndexGet_Error

   index = mIndex

   On Error GoTo 0
   Exit Property

IndexGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Index of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Index
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let index(ByVal newValue As Integer)
   On Error GoTo IndexLet_Error

    If mIndex <> newValue Then mIndex = newValue Else Exit Property
    
    If mIndex = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

IndexLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Index of Class Module cImageGDIP"
End Property
'
'---------------------------------------------------------------------------------------
' Property  : Left
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The image's X/Hoffset position
'---------------------------------------------------------------------------------------
'
Public Property Get Left() As Long
   On Error GoTo LeftGet_Error

   Left = mLeft

   On Error GoTo 0
   Exit Property

LeftGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Left of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Left
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Left(ByVal newValue As Long)
   On Error GoTo LeftLet_Error

    If mLeft <> newValue Then mLeft = newValue Else Exit Property
    
    If mLeft = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

LeftLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Left of Class Module cImageGDIP"
End Property


'
'---------------------------------------------------------------------------------------
' Property  : Top
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The image's Y/Voffset position
'---------------------------------------------------------------------------------------
'
Public Property Get Top() As Long
   On Error GoTo TopGet_Error

   Top = mTop

   On Error GoTo 0
   Exit Property

TopGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Top of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Top
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Top(ByVal newValue As Long)
   On Error GoTo TopLet_Error

    If mTop <> newValue Then mTop = newValue Else Exit Property
    
    If mTop = True Then
        
    Else
        
    End If

   On Error GoTo 0
   Exit Property

TopLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Top of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Enabled
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Enabled() As Boolean
   On Error GoTo EnabledGet_Error

   Enabled = mEnabled

   On Error GoTo 0
   Exit Property

EnabledGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Enabled of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Enabled
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Enabled(ByVal newValue As Boolean)
   On Error GoTo EnabledLet_Error

    If mEnabled <> newValue Then mEnabled = newValue Else Exit Property
    
    If mEnabled = True Then
    
    Else
    
    End If
    


   On Error GoTo 0
   Exit Property

EnabledLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Enabled of Class Module cImageGDIP"
End Property

'
'---------------------------------------------------------------------------------------
' Property  : Height
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Height() As Long
   On Error GoTo HeightGet_Error

   Height = m_Height

   On Error GoTo 0
   Exit Property

HeightGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Height of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Height
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Height(ByVal newValue As Long)
   On Error GoTo HeightLet_Error

    If m_Height <> newValue Then m_Height = newValue Else Exit Property
    
    If m_Height = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

HeightLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Height of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Width
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Width() As Long
   On Error GoTo WidthGet_Error

   Width = mWidth

   On Error GoTo 0
   Exit Property

WidthGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Width of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Width
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Width(ByVal newValue As Long)
   On Error GoTo WidthLet_Error

    If mWidth <> newValue Then mWidth = newValue Else Exit Property
    
    If mWidth = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

WidthLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Width of Class Module cImageGDIP"
End Property



'
'---------------------------------------------------------------------------------------
' Property  : Opacity
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Opacity() As Long
   On Error GoTo OpacityGet_Error

   Opacity = mOpacity

   On Error GoTo 0
   Exit Property

OpacityGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Opacity of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Opacity
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Opacity(ByVal newValue As Long)
   On Error GoTo OpacityLet_Error

    If mOpacity <> newValue Then mOpacity = newValue Else Exit Property
    
    If mOpacity = True Then
    
    Else
    
    End If
    


   On Error GoTo 0
   Exit Property

OpacityLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Opacity of Class Module cImageGDIP"
End Property




'---------------------------------------------------------------------------------------
' Property  : Name
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Name() As String
   On Error GoTo NameGet_Error

   Name = mName

   On Error GoTo 0
   Exit Property

NameGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Name of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Name
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Name(ByVal newValue As String)
   On Error GoTo NameLet_Error

    If mName <> newValue Then mName = newValue Else Exit Property
    


   On Error GoTo 0
   Exit Property

NameLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Name of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Function  : Refresh
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Function Refresh() As String
   On Error GoTo RefreshGet_Error

    Paint
    
   On Error GoTo 0
   Exit Function

RefreshGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Function Refresh of Class Module cImageGDIP"
End Function



'---------------------------------------------------------------------------------------
' Property  : Visible
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Visible() As Boolean
   On Error GoTo VisibleGet_Error

   Visible = mVisible

   On Error GoTo 0
   Exit Property

VisibleGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Visible of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Visible
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Visible(ByVal newValue As Boolean)
   On Error GoTo VisibleLet_Error

    If mVisible <> newValue Then mVisible = newValue Else Exit Property
    


   On Error GoTo 0
   Exit Property

VisibleLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Visible of Class Module cImageGDIP"
End Property





'---------------------------------------------------------------------------------------
' Property  : ScaleSize
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get ScaleSize() As Single
   On Error GoTo ScaleSizeGet_Error

   ScaleSize = mScaleSize

   On Error GoTo 0
   Exit Property

ScaleSizeGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property ScaleSize of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : ScaleSize
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let ScaleSize(ByVal newValue As Single)
   On Error GoTo ScaleSizeLet_Error

    If mScaleSize <> newValue Then mScaleSize = newValue Else Exit Property
    


   On Error GoTo 0
   Exit Property

ScaleSizeLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property ScaleSize of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Rotate
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Rotate() As Single
   On Error GoTo RotateGet_Error

   Rotate = mRotate

   On Error GoTo 0
   Exit Property

RotateGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Rotate of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Rotate
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Rotate(ByVal newValue As Single)
   On Error GoTo RotateLet_Error

    If mRotate <> newValue Then mRotate = newValue Else Exit Property
    


   On Error GoTo 0
   Exit Property

RotateLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Rotate of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Tooltip
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Tooltip() As String
   On Error GoTo TooltipGet_Error

   Tooltip = mTooltip

   On Error GoTo 0
   Exit Property

TooltipGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Tooltip of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Tooltip
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Tooltip(ByVal newValue As String)
   On Error GoTo TooltipLet_Error

    If mTooltip <> newValue Then mTooltip = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

TooltipLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Tooltip of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Bitmap
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The bitmap is the data that comprises the PNG image converted using GDI+
'---------------------------------------------------------------------------------------
'
Public Property Get bitmap() As Long
   On Error GoTo BitmapGet_Error

   bitmap = mBitmap

   On Error GoTo 0
   Exit Property

BitmapGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Bitmap of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Bitmap
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The bitmap is the data that comprises the PNG image converted using GDI+
'---------------------------------------------------------------------------------------
'
Public Property Let bitmap(ByVal newValue As Long)
   On Error GoTo BitmapLet_Error

    If mBitmap <> newValue Then mBitmap = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

BitmapLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Bitmap of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Scan0
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Scan0 values to calculate pointer used to determine Alpha transparency levels
'---------------------------------------------------------------------------------------
'
Public Property Get Scan0() As Long
   On Error GoTo Scan0Get_Error

   Scan0 = mScan0

   On Error GoTo 0
   Exit Property

Scan0Get_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Scan0 of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Scan0
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride determines the distance across the specific image row structure for the image type (24,32bpp)
'---------------------------------------------------------------------------------------
'
Public Property Let Scan0(ByVal newValue As Long)
   On Error GoTo Scan0Let_Error

    If mScan0 <> newValue Then mScan0 = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

Scan0Let_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Scan0 of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Stride
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride determines the distance across the specific image row structure for the image type (24,32bpp)
'---------------------------------------------------------------------------------------
'
Public Property Get Stride() As Long
   On Error GoTo StrideGet_Error

   Stride = mStride

   On Error GoTo 0
   Exit Property

StrideGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Stride of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Stride
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride values used to determine Alpha transparency levels
'---------------------------------------------------------------------------------------
'
Public Property Let Stride(ByVal newValue As Long)
   On Error GoTo StrideLet_Error

    If mStride <> newValue Then mStride = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

StrideLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Stride of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : Locked
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Locked() As Long
   On Error GoTo LockedGet_Error

   Locked = mLocked

   On Error GoTo 0
   Exit Property

LockedGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Locked of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Locked
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Locked(ByVal newValue As Long)
   On Error GoTo LockedLet_Error

    If mLocked <> newValue Then mLocked = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

LockedLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Locked of Class Module cImageGDIP"
End Property



'---------------------------------------------------------------------------------------
' Property  : RotationPointX
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get RotationPointX() As Long
   On Error GoTo RotationPointXGet_Error

   RotationPointX = mRotationPointX

   On Error GoTo 0
   Exit Property

RotationPointXGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointX of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : RotationPointX
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let RotationPointX(ByVal newValue As Long)
   On Error GoTo RotationPointXLet_Error

    If mRotationPointX <> newValue Then mRotationPointX = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

RotationPointXLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointX of Class Module cImageGDIP"
End Property


'---------------------------------------------------------------------------------------
' Property  : RotationPointY
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get RotationPointY() As Long
   On Error GoTo RotationPointYGet_Error

   RotationPointY = mRotationPointY

   On Error GoTo 0
   Exit Property

RotationPointYGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointY of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : RotationPointY
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let RotationPointY(ByVal newValue As Long)
   On Error GoTo RotationPointYLet_Error

    If mRotationPointY <> newValue Then mRotationPointY = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

RotationPointYLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointY of Class Module cImageGDIP"
End Property




'---------------------------------------------------------------------------------------
' Procedure : HitTest
' Author    : beededea
' Date      : 19/03/2026
' Purpose   : Called from the subclassed form on an intercepted Mouse event
'---------------------------------------------------------------------------------------
'
Public Function HitTest(ByVal x As Long, ByVal y As Long) As Boolean
    
    Dim lx As Long: lx = 0
    Dim ly As Long: ly = 0
    
    On Error GoTo HitTest_Error

    If Not mVisible Then Exit Function
    If Not mEnabled Then Exit Function
    
    ' Compare against the image bounds
     
    If x < mLeft Or x > mLeft + mWidth Then Exit Function
    If y < mTop Or y > mTop + m_Height Then Exit Function
    
    lx = x - mLeft
    ly = y - mTop
    
    ' alpha transparency test at the click point in the image
    
    If mLocked Then
        If GetAlphaAt(lx, ly) > 10 Then ' alpha threshold tweakable
            HitTest = True
        End If
    Else
        HitTest = True ' fallback
    End If

    On Error GoTo 0
    Exit Function

HitTest_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure HitTest of Class Module cImageGDIP"
End Function

'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseDown
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseDown
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseDown_Error

    RaiseEvent MouseDown(Button, Shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseDown_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseDown of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseMove
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseMove
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseMove_Error

    RaiseEvent MouseMove(Button, Shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseMove_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseMove of Class Module cImageGDIP"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseUp
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseUp
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseUp_Error

    RaiseEvent MouseUp(Button, Shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseUp_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseUp of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : ScreenToLocal
' Author    : beededea
' Date      : 19/03/2026
' Purpose   : convert screen from VB6 form to image coordinates
'---------------------------------------------------------------------------------------
'
Public Sub ScreenToLocal(ByVal x As Long, ByVal y As Long, ByRef lx As Single, ByRef ly As Single)
    On Error GoTo ScreenToLocal_Error

    lx = x - mLeft
    ly = y - mTop

    On Error GoTo 0
    Exit Sub

ScreenToLocal_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ScreenToLocal of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : LockBitmap
' Author    : beededea
' Date      : 25/03/2026
' Purpose   : for each image to be added to the hit test collection we lock the bitmap to allow alpha hit-testing
'             returns mScan0 and mStride (pointer and structure) later used in GetAlphaAt
'---------------------------------------------------------------------------------------
'
Public Sub LockBitmap()

    On Error GoTo LockBitmap_Error

    If mBitmap = 0 Then Exit Sub
    If mLocked Then Exit Sub
    
    Dim rct As RECT
    rct.Left = 0
    rct.Top = 0
    rct.Right = mWidth
    rct.Bottom = m_Height
    
    ' GdipBitmapLockBits gives you direct memory access to a bitmap’s pixel buffer
    ' use GDIP to lock the bitmap that comprises the image, obtain Scan0 and Stride values used to determine Alpha transparency levels
    If GdipBitmapLockBits(mBitmap, rct, ImageLockModeRead, _
                          PixelFormat32bppARGB, mBmpData) = 0 Then
                          
        ' a pointer to raw pixel data
        mScan0 = mBmpData.Scan0
        
        ' the distance across the specific image row structure for the image type (24,32bpp)
        mStride = mBmpData.Stride
        
        mLocked = True
        
    End If

    On Error GoTo 0
    Exit Sub

LockBitmap_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure LockBitmap of Class Module cImageGDIP"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : UnlockBitmap
' Author    : beededea
' Date      : 25/03/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub UnlockBitmap()

    On Error GoTo UnlockBitmap_Error

    If mLocked Then
        GdipBitmapUnlockBits mBitmap, mBmpData
        mLocked = False
    End If

    On Error GoTo 0
    Exit Sub

UnlockBitmap_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure UnlockBitmap of Class Module cImageGDIP"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetAlphaAt
' Author    : beededea
' Date      : 26/03/2026
' Purpose   : obtain the alpha transparency of an image at the point selected/clicked
'---------------------------------------------------------------------------------------
'
Private Function GetAlphaAt(ByVal x As Long, ByVal y As Long) As Byte

    Dim ptr As Long
    
    On Error GoTo GetAlphaAt_Error

    If x < 0 Or y < 0 Then Exit Function
    If x >= mWidth Or y >= m_Height Then Exit Function
    
    ' obtain a value using the pointer and stride to determine the location and structure of the memory location that holds the alpha transparency at that location
    ptr = mScan0 + (y * mStride) + (x * 4)
    
    ' Read raw memory directly and return the value of the transparency as a byte
    ' Alpha is the 4th byte (offset +3)
    CopyMemory GetAlphaAt, ByVal (ptr + 3), 1

    On Error GoTo 0
    Exit Function

GetAlphaAt_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure GetAlphaAt of Class Module cImageGDIP"

End Function

'---------------------------------------------------------------------------------------
' Procedure : W_Paint
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The paint event for the image using GDI+
'---------------------------------------------------------------------------------------
'
Private Sub Paint()
   
    On Error GoTo W_Paint_Error
        
    'draws the selected image bitmap onto the GDIP full screen
    Call GdipDrawImageRectI(gdipFullScreenBitmap, mBitmap, mLeft, mTop, mWidth, m_Height)
    
   On Error GoTo 0
   Exit Sub

W_Paint_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure W_Paint of Class Module cwOverlay"
End Sub
 

'---------------------------------------------------------------------------------------
' Stage 2 : IVisual interface implementation.
' Existing public properties and event dispatch remain unchanged.
' Parent-relative calculations are temporary until clsVisualBase is introduced.
'---------------------------------------------------------------------------------------

Private Property Get IVisual_Parent() As IVisual
    Set IVisual_Parent = m_Parent
End Property

Private Property Set IVisual_Parent(ByVal Value As IVisual)
    Set m_Parent = Value
End Property

Private Property Get IVisual_EffectiveVisible() As Boolean
    IVisual_EffectiveVisible = mVisible
    If Not m_Parent Is Nothing Then
        IVisual_EffectiveVisible = mVisible And m_Parent.EffectiveVisible
    End If
End Property

Private Property Get IVisual_EffectiveEnabled() As Boolean
    IVisual_EffectiveEnabled = mEnabled
    If Not m_Parent Is Nothing Then
        IVisual_EffectiveEnabled = mEnabled And m_Parent.EffectiveEnabled
    End If
End Property

Private Property Get IVisual_EffectiveOpacity() As Double
    IVisual_EffectiveOpacity = mOpacity / 100#
    If Not m_Parent Is Nothing Then
        IVisual_EffectiveOpacity = IVisual_EffectiveOpacity * m_Parent.EffectiveOpacity
    End If
End Property

Private Function IVisual_GetAbsoluteX() As Long
    IVisual_GetAbsoluteX = mLeft
    If Not m_Parent Is Nothing Then
        IVisual_GetAbsoluteX = mLeft + m_Parent.GetAbsoluteX
    End If
End Function

Private Function IVisual_GetAbsoluteY() As Long
    IVisual_GetAbsoluteY = mTop
    If Not m_Parent Is Nothing Then
        IVisual_GetAbsoluteY = mTop + m_Parent.GetAbsoluteY
    End If
End Function

Private Sub IVisual_Render(ByVal hdc As Long)
    ' Stage 5: connect the Canvas renderer to a GDI+ Graphics context.
    ' An HDC is not a GpGraphics handle. Existing Refresh/Paint remains in use.
    ' Do not silently report success for an unimplemented drawing operation.
    Err.Raise vbObjectError + 2001, "cImageGDIP.IVisual_Render", _
              "Hierarchical rendering is deferred until Stage 5."
End Sub

Private Function IVisual_HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Function
    If IVisual_EffectiveOpacity <= 0 Then Exit Function

    ' Translate host coordinates into the coordinate space used by legacy HitTest.
    ' Preserve the existing alpha test and Boolean public method.
    If HitTest(x - IVisual_GetAbsoluteX() + mLeft, _
               y - IVisual_GetAbsoluteY() + mTop) Then
        Set IVisual_HitTest = Me
    End If
End Function

Private Sub IVisual_MouseDown(Button As Integer, Shift As Integer, x As Long, y As Long)
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    Call RaiseMouseDown(Button, Shift, CSng(x - IVisual_GetAbsoluteX()), _
                       CSng(y - IVisual_GetAbsoluteY()))
End Sub

Private Sub IVisual_MouseMove(Button As Integer, Shift As Integer, x As Long, y As Long)
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    Call RaiseMouseMove(Button, Shift, CSng(x - IVisual_GetAbsoluteX()), _
                       CSng(y - IVisual_GetAbsoluteY()))
End Sub

Private Sub IVisual_MouseUp(Button As Integer, Shift As Integer, x As Long, y As Long)
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    Call RaiseMouseUp(Button, Shift, CSng(x - IVisual_GetAbsoluteX()), _
                     CSng(y - IVisual_GetAbsoluteY()))
End Sub
