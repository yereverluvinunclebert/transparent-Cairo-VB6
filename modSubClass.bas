Attribute VB_Name = "modSubClass"
'---------------------------------------------------------------------------------------
' Module    : modSubClass
' Author    : beededea
' Date      : 27/03/2026
' Purpose   : This module sub classes fullScreenForm to intercept mouse-move and mouse-down messages, performs hit-tests and raises events.
'---------------------------------------------------------------------------------------

Option Explicit

Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" _
    (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" _
    (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, _
     ByVal wParam As Long, ByVal lParam As Long) As Long

Public Const GWL_WNDPROC = -4

Private Const WM_MOUSEMOVE = &H200
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONUP = &H202
Private Const WM_CANCELMODE = &H1F
Private Const WM_CAPTURECHANGED = &H215
Private Const MK_LBUTTON = &H1
Private Const MK_RBUTTON = &H2
Private Const MK_SHIFT = &H4
Private Const MK_CONTROL = &H8
Private Const MK_MBUTTON = &H10

Private Declare Function GetCapture Lib "user32" () As Long

Public gPrevWndProc As Long
Public gFormHwnd As Long

Public gActiveVisual As IVisual

' Release only capture belonging to our window. Clear the reference first,
' because ReleaseCapture can synchronously send WM_CAPTURECHANGED.
Public Sub CancelVisualCapture(ByVal hwnd As Long)
    Set gActiveVisual = Nothing
    If GetCapture() = hwnd Then Call ReleaseCapture
End Sub

'---------------------------------------------------------------------------------------
' Procedure : SubclassProc
' Author    : beededea
' Purpose   : Dispatch host-client mouse coordinates through the visual hierarchy.
'---------------------------------------------------------------------------------------
Public Function SubclassProc(ByVal hwnd As Long, ByVal Msg As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long

    Dim x As Long, y As Long
    Dim button As Integer, shift As Integer
    Dim visual As IVisual
    Dim prevProc As Long

    prevProc = gPrevWndProc
    On Error GoTo SubclassProc_Error

    Select Case Msg
        Case WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP
            ' LPARAM contains two signed 16-bit client coordinates.
            x = lParam And &HFFFF&
            If x >= &H8000& Then x = x - &H10000
            y = (lParam And &H7FFF0000) \ &H10000
            If lParam < 0 Then y = y - &H8000&

            If (wParam And MK_LBUTTON) <> 0 Then button = button Or 1
            If (wParam And MK_RBUTTON) <> 0 Then button = button Or 2
            If (wParam And MK_MBUTTON) <> 0 Then button = button Or 4
            If (wParam And MK_SHIFT) <> 0 Then shift = shift Or 1
            If (wParam And MK_CONTROL) <> 0 Then shift = shift Or 2

            Select Case Msg
                Case WM_LBUTTONDOWN
                    If Not Root Is Nothing Then Set visual = Root.HitTest(x, y)
                    If Not visual Is Nothing Then
                        Set gActiveVisual = visual
                        Call SetCapture(hwnd)
                        If GetCapture() <> hwnd Then Set gActiveVisual = Nothing
                        button = 1
                        Call visual.MouseDown(button, shift, x, y)
                    End If

                Case WM_MOUSEMOVE
                    ' During capture, send movement to the original pressed visual.
                    If Not gActiveVisual Is Nothing Then
                        Set visual = gActiveVisual
                    ElseIf Not Root Is Nothing Then
                        Set visual = Root.HitTest(x, y)
                    End If
                    If Not visual Is Nothing Then Call visual.MouseMove(button, shift, x, y)

                Case WM_LBUTTONUP
                    ' MouseUp does not depend upon another successful hit test.
                    Set visual = gActiveVisual
                    If Not visual Is Nothing Then
                        Call CancelVisualCapture(hwnd)
                        button = 1
                        Call visual.MouseUp(button, shift, x, y)
                    End If
            End Select

        Case WM_CAPTURECHANGED
            ' Another window took capture. Do not reacquire it here.
            Set gActiveVisual = Nothing

        Case WM_CANCELMODE
            Call CancelVisualCapture(hwnd)
    End Select

ForwardMessage:
    On Error GoTo 0
    If prevProc <> 0 Then
        SubclassProc = CallWindowProc(prevProc, hwnd, Msg, wParam, lParam)
    End If
    Exit Function

SubclassProc_Error:
    ' Avoid displaying a modal dialog inside the window procedure.
    Debug.Print "SubclassProc: " & Err.Number & " - " & Err.Description
    Call CancelVisualCapture(hwnd)
    Resume ForwardMessage
End Function
