VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CPendulumField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Damped pendulum bob swinging above a set of magnets.
' The bob moves in the XY plane at a fixed height above the table.
' Forces: linear spring toward the origin, viscous friction,
' and an inverse-square attraction to each magnet (softened by the height).
' Integration: classic fixed-step RK4.

Private Const PI As Double = 3.14159265358979

Private m_magX() As Double
Private m_magY() As Double
Private m_count As Long

Public Friction As Double
Public SpringK As Double
Public BobHeight As Double
Public Strength As Double
Public Dt As Double
Public MaxSteps As Long
Public CaptureRadius As Double

Private Sub Class_Initialize()
    Friction = 0.12
    SpringK = 0.35
    BobHeight = 0.25
    Strength = 1#
    Dt = 0.02
    MaxSteps = 1500
    CaptureRadius = 0.22
    m_count = 0
End Sub

' Place the magnets evenly on a unit circle.
Public Sub Init(ByVal count As Long)
    Dim i As Long
    Dim a As Double
    If count < 2 Then count = 2
    m_count = count
    ReDim m_magX(0 To count - 1)
    ReDim m_magY(0 To count - 1)
    For i = 0 To count - 1
        a = 2# * PI * i / count - PI / 2#
        m_magX(i) = Cos(a)
        m_magY(i) = Sin(a)
    Next
End Sub

Public Property Get MagnetCount() As Long
    MagnetCount = m_count
End Property

Public Sub MagnetPos(ByVal i As Long, ByRef x As Double, ByRef y As Double)
    x = m_magX(i)
    y = m_magY(i)
End Sub

Private Sub Accel(ByVal x As Double, ByVal y As Double, _
                  ByVal vx As Double, ByVal vy As Double, _
                  ByRef ax As Double, ByRef ay As Double)
    Dim i As Long
    Dim dx As Double, dy As Double
    Dim d2 As Double, f As Double
    Dim h2 As Double

    ax = -SpringK * x - Friction * vx
    ay = -SpringK * y - Friction * vy
    h2 = BobHeight * BobHeight
    For i = 0 To m_count - 1
        dx = m_magX(i) - x
        dy = m_magY(i) - y
        d2 = dx * dx + dy * dy + h2
        f = Strength / (d2 * Sqr(d2))
        ax = ax + f * dx
        ay = ay + f * dy
    Next
End Sub

Private Sub Deriv(ByVal x As Double, ByVal y As Double, _
                  ByVal vx As Double, ByVal vy As Double, _
                  ByRef dx As Double, ByRef dy As Double, _
                  ByRef dvx As Double, ByRef dvy As Double)
    dx = vx
    dy = vy
    Accel x, y, vx, vy, dvx, dvy
End Sub

Private Sub Rk4Step(ByRef x As Double, ByRef y As Double, _
                    ByRef vx As Double, ByRef vy As Double)
    Dim k1x#, k1y#, k1vx#, k1vy#
    Dim k2x#, k2y#, k2vx#, k2vy#
    Dim k3x#, k3y#, k3vx#, k3vy#
    Dim k4x#, k4y#, k4vx#, k4vy#
    Dim hd As Double

    hd = 0.5 * Dt
    Deriv x, y, vx, vy, k1x, k1y, k1vx, k1vy
    Deriv x + hd * k1x, y + hd * k1y, vx + hd * k1vx, vy + hd * k1vy, k2x, k2y, k2vx, k2vy
    Deriv x + hd * k2x, y + hd * k2y, vx + hd * k2vx, vy + hd * k2vy, k3x, k3y, k3vx, k3vy
    Deriv x + Dt * k3x, y + Dt * k3y, vx + Dt * k3vx, vy + Dt * k3vy, k4x, k4y, k4vx, k4vy

    x = x + Dt / 6# * (k1x + 2# * k2x + 2# * k3x + k4x)
    y = y + Dt / 6# * (k1y + 2# * k2y + 2# * k3y + k4y)
    vx = vx + Dt / 6# * (k1vx + 2# * k2vx + 2# * k3vx + k4vx)
    vy = vy + Dt / 6# * (k1vy + 2# * k2vy + 2# * k3vy + k4vy)
End Sub

' Returns the index of the nearest magnet, or -1 if none is close.
Private Function NearestMagnet(ByVal x As Double, ByVal y As Double, _
                               ByRef dist2 As Double) As Long
    Dim i As Long
    Dim dx As Double, dy As Double, d2 As Double
    Dim best As Long, bestD2 As Double

    best = -1
    bestD2 = 1E+30
    For i = 0 To m_count - 1
        dx = m_magX(i) - x
        dy = m_magY(i) - y
        d2 = dx * dx + dy * dy
        If d2 < bestD2 Then
            bestD2 = d2
            best = i
        End If
    Next
    dist2 = bestD2
    NearestMagnet = best
End Function

' Simulates a drop from rest at (x0, y0).
' Returns the index of the capturing magnet, or -1 if the bob
' did not settle within MaxSteps. settleStep receives the step count.
Public Function Trace(ByVal x0 As Double, ByVal y0 As Double, _
                      ByRef settleStep As Long) As Long
    Dim x As Double, y As Double, vx As Double, vy As Double
    Dim stp As Long
    Dim nearIdx As Long, prevIdx As Long, nearRun As Long
    Dim d2 As Double, speed2 As Double
    Dim cap2 As Double

    x = x0: y = y0: vx = 0#: vy = 0#
    prevIdx = -1
    nearRun = 0
    cap2 = CaptureRadius * CaptureRadius

    For stp = 1 To MaxSteps
        Rk4Step x, y, vx, vy
        speed2 = vx * vx + vy * vy
        nearIdx = NearestMagnet(x, y, d2)
        If d2 < cap2 And speed2 < 0.3 Then
            If nearIdx = prevIdx Then
                nearRun = nearRun + 1
            Else
                nearRun = 1
                prevIdx = nearIdx
            End If
            If nearRun >= 25 Then
                settleStep = stp
                Trace = nearIdx
                Exit Function
            End If
        Else
            nearRun = 0
            prevIdx = -1
        End If
    Next

    settleStep = MaxSteps
    Trace = -1
End Function

' Same simulation, but records the trajectory for drawing.
' pts is filled with x, y pairs; n receives the point count.
' Returns the capturing magnet index or -1.
Public Function TracePath(ByVal x0 As Double, ByVal y0 As Double, _
                          ByRef pts() As Double, ByRef n As Long) As Long
    Dim x As Double, y As Double, vx As Double, vy As Double
    Dim stp As Long
    Dim nearIdx As Long, prevIdx As Long, nearRun As Long
    Dim d2 As Double, speed2 As Double
    Dim cap2 As Double

    ReDim pts(0 To MaxSteps * 2 + 1)
    x = x0: y = y0: vx = 0#: vy = 0#
    pts(0) = x: pts(1) = y
    n = 1
    prevIdx = -1
    nearRun = 0
    cap2 = CaptureRadius * CaptureRadius
    TracePath = -1

    For stp = 1 To MaxSteps
        Rk4Step x, y, vx, vy
        pts(n * 2) = x
        pts(n * 2 + 1) = y
        n = n + 1
        speed2 = vx * vx + vy * vy
        nearIdx = NearestMagnet(x, y, d2)
        If d2 < cap2 And speed2 < 0.3 Then
            If nearIdx = prevIdx Then
                nearRun = nearRun + 1
            Else
                nearRun = 1
                prevIdx = nearIdx
            End If
            If nearRun >= 25 Then
                TracePath = nearIdx
                Exit Function
            End If
        Else
            nearRun = 0
            prevIdx = -1
        End If
    Next
End Function
