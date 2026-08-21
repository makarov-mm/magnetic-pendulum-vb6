Attribute VB_Name = "modRender"
Option Explicit

' Renders the basin-of-attraction fractal into a 32 bpp DIB
' and blits it into a PictureBox with StretchDIBits,
' one batch of scanlines at a time so the image builds up live.

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
End Type

Private Declare Function StretchDIBits Lib "gdi32" ( _
    ByVal hdc As Long, ByVal x As Long, ByVal y As Long, _
    ByVal dx As Long, ByVal dy As Long, _
    ByVal srcX As Long, ByVal srcY As Long, _
    ByVal srcW As Long, ByVal srcH As Long, _
    lpBits As Any, lpBitsInfo As BITMAPINFO, _
    ByVal wUsage As Long, ByVal dwRop As Long) As Long

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const DIB_RGB_COLORS As Long = 0
Private Const SRCCOPY As Long = &HCC0020

' Half-extent of the world region shown on screen, in magnet-circle units.
Public Const WorldHalf As Double = 2.2

Private mCancel As Boolean

Public Sub CancelRender()
    mCancel = True
End Sub

Public Sub GetMagnetColor(ByVal index As Long, _
                          ByRef r As Long, ByRef g As Long, ByRef b As Long)
    Select Case index
        Case 0: r = 231: g = 76: b = 60
        Case 1: r = 52: g = 152: b = 219
        Case 2: r = 241: g = 196: b = 15
        Case 3: r = 46: g = 204: b = 113
        Case 4: r = 155: g = 89: b = 182
        Case 5: r = 230: g = 126: b = 34
        Case Else: r = 70: g = 70: b = 70
    End Select
End Sub

' shrink = 1 renders at full resolution, 2 renders at half resolution
' and lets StretchDIBits scale it up (fast preview).
Public Sub RenderFractal(pic As PictureBox, field As CPendulumField, _
                         lbl As Label, ByVal shrink As Long)
    Dim w As Long, h As Long
    Dim pix() As Byte
    Dim bi As BITMAPINFO
    Dim s As Double
    Dim px As Long, py As Long
    Dim wx As Double, wy As Double
    Dim idx As Long, stp As Long, mag As Long
    Dim shade As Double
    Dim r As Long, g As Long, b As Long
    Dim i As Long, mx As Double, my As Double
    Dim sx As Single, sy As Single

    w = pic.ScaleWidth \ shrink
    h = pic.ScaleHeight \ shrink
    ReDim pix(0 To w * h * 4 - 1)

    With bi.bmiHeader
        .biSize = 40
        .biWidth = w
        .biHeight = -h          ' negative height = top-down DIB
        .biPlanes = 1
        .biBitCount = 32
        .biCompression = 0
    End With

    mCancel = False
    s = WorldHalf / (h / 2#)

    For py = 0 To h - 1
        wy = (py - h \ 2) * s
        For px = 0 To w - 1
            wx = (px - w \ 2) * s
            mag = field.Trace(wx, wy, stp)
            GetMagnetColor mag, r, g, b
            If mag >= 0 Then
                shade = 0.3 + 0.7 * (1# - stp / field.MaxSteps)
            Else
                shade = 0.4
            End If
            idx = (py * w + px) * 4
            pix(idx) = CByte(b * shade)
            pix(idx + 1) = CByte(g * shade)
            pix(idx + 2) = CByte(r * shade)
        Next

        If (py And 7) = 7 Or py = h - 1 Then
            StretchDIBits pic.hdc, 0, 0, pic.ScaleWidth, pic.ScaleHeight, _
                          0, 0, w, h, pix(0), bi, DIB_RGB_COLORS, SRCCOPY
            pic.Refresh
            lbl.Caption = "Rendering: " & ((py + 1) * 100 \ h) & "%"
            DoEvents
            If mCancel Then Exit For
        End If
    Next

    ' Draw the magnets on top.
    For i = 0 To field.MagnetCount - 1
        field.MagnetPos i, mx, my
        GetMagnetColor i, r, g, b
        sx = pic.ScaleWidth \ 2 + mx / (WorldHalf / (pic.ScaleHeight / 2#))
        sy = pic.ScaleHeight \ 2 + my / (WorldHalf / (pic.ScaleHeight / 2#))
        pic.FillStyle = 0
        pic.FillColor = RGB(r, g, b)
        pic.Circle (sx, sy), 5, vbWhite
        pic.FillStyle = 1
    Next

    ' Freeze the result so Cls restores it instead of wiping it.
    pic.Picture = pic.Image
    If mCancel Then
        lbl.Caption = "Stopped"
    Else
        lbl.Caption = "Done. Click the image to launch a pendulum."
    End If
End Sub
