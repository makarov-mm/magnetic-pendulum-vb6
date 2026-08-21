VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "Magnetic Pendulum Fractal"
   ClientHeight    =   7440
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9840
   LinkTopic       =   "Form1"
   ScaleHeight     =   496
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   656
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picCanvas 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      Height          =   6300
      Left            =   120
      ScaleHeight     =   416
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   636
      TabIndex        =   0
      Top             =   120
      Width           =   9600
   End
   Begin VB.HScrollBar hsbMagnets 
      Height          =   255
      LargeChange     =   1
      Left            =   120
      Max             =   6
      Min             =   3
      TabIndex        =   1
      Top             =   6780
      Value           =   5
      Width           =   1350
   End
   Begin VB.HScrollBar hsbFriction 
      Height          =   255
      Left            =   1650
      Max             =   40
      Min             =   4
      TabIndex        =   2
      Top             =   6780
      Value           =   12
      Width           =   1650
   End
   Begin VB.HScrollBar hsbHeight 
      Height          =   255
      Left            =   3480
      Max             =   60
      Min             =   10
      TabIndex        =   3
      Top             =   6780
      Value           =   25
      Width           =   1500
   End
   Begin VB.CheckBox chkFast 
      Caption         =   "Fast preview"
      Height          =   255
      Left            =   5160
      TabIndex        =   4
      Top             =   6750
      Value           =   1  'Checked
      Width           =   1500
   End
   Begin VB.CommandButton cmdRender 
      Caption         =   "Render"
      Height          =   390
      Left            =   6840
      TabIndex        =   5
      Top             =   6675
      Width           =   1200
   End
   Begin VB.Label lblMagnets 
      Caption         =   "Magnets: 5"
      Height          =   210
      Left            =   120
      TabIndex        =   6
      Top             =   6540
      Width           =   1350
   End
   Begin VB.Label lblFriction 
      Caption         =   "Friction: 0.12"
      Height          =   210
      Left            =   1650
      TabIndex        =   7
      Top             =   6540
      Width           =   1650
   End
   Begin VB.Label lblHeight 
      Caption         =   "Height: 0.25"
      Height          =   210
      Left            =   3480
      TabIndex        =   8
      Top             =   6540
      Width           =   1500
   End
   Begin VB.Label lblStatus 
      Caption         =   "Press Render to start."
      Height          =   210
      Left            =   120
      TabIndex        =   9
      Top             =   7110
      Width           =   9600
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mField As CPendulumField
Private mBusy As Boolean
Private mRendered As Boolean

Private Sub Form_Load()
    Set mField = New CPendulumField
    ApplyParams
    UpdateLabels
End Sub

Private Sub ApplyParams()
    mField.Init hsbMagnets.Value
    mField.Friction = hsbFriction.Value / 100#
    mField.BobHeight = hsbHeight.Value / 100#
End Sub

Private Sub UpdateLabels()
    lblMagnets.Caption = "Magnets: " & hsbMagnets.Value
    lblFriction.Caption = "Friction: " & Format(hsbFriction.Value / 100#, "0.00")
    lblHeight.Caption = "Height: " & Format(hsbHeight.Value / 100#, "0.00")
End Sub

Private Sub hsbMagnets_Change()
    UpdateLabels
End Sub

Private Sub hsbFriction_Change()
    UpdateLabels
End Sub

Private Sub hsbHeight_Change()
    UpdateLabels
End Sub

Private Sub cmdRender_Click()
    If mBusy Then
        modRender.CancelRender
        Exit Sub
    End If
    mBusy = True
    mRendered = False
    cmdRender.Caption = "Stop"
    ApplyParams
    Dim shrink As Long
    If chkFast.Value = vbChecked Then shrink = 2 Else shrink = 1
    modRender.RenderFractal picCanvas, mField, lblStatus, shrink
    cmdRender.Caption = "Render"
    mBusy = False
    mRendered = True
End Sub

' Click on the fractal to drop a pendulum bob at that point
' and watch its trajectory settle onto one of the magnets.
Private Sub picCanvas_MouseDown(Button As Integer, Shift As Integer, _
                                x As Single, y As Single)
    If mBusy Then Exit Sub
    If Not mRendered Then Exit Sub

    Dim s As Double
    s = modRender.WorldHalf / (picCanvas.ScaleHeight / 2#)

    Dim wx As Double, wy As Double
    wx = (x - picCanvas.ScaleWidth \ 2) * s
    wy = (y - picCanvas.ScaleHeight \ 2) * s

    Dim pts() As Double
    Dim n As Long, mag As Long
    mag = mField.TracePath(wx, wy, pts, n)

    Dim r As Long, g As Long, b As Long
    modRender.GetMagnetColor mag, r, g, b

    picCanvas.Cls
    lblStatus.Caption = "Tracing..."

    Dim i As Long
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single
    Dim cx As Long, cy As Long
    cx = picCanvas.ScaleWidth \ 2
    cy = picCanvas.ScaleHeight \ 2

    picCanvas.DrawWidth = 1
    For i = 1 To n - 1
        x1 = cx + pts((i - 1) * 2) / s
        y1 = cy + pts((i - 1) * 2 + 1) / s
        x2 = cx + pts(i * 2) / s
        y2 = cy + pts(i * 2 + 1) / s
        picCanvas.Line (x1, y1)-(x2, y2), vbWhite
        If (i And 3) = 0 Then
            picCanvas.Refresh
            DoEvents
            modRender.Sleep 4
        End If
    Next
    picCanvas.Refresh

    If mag >= 0 Then
        lblStatus.Caption = "Settled on magnet " & (mag + 1) & _
                            " after " & (n - 1) & " steps."
    Else
        lblStatus.Caption = "Did not settle within the step limit."
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    modRender.CancelRender
End Sub
