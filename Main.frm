VERSION 5.00
Begin VB.Form Main 
   Caption         =   "Controllo CNC - Semplificato"
   ClientHeight    =   6400
   ClientLeft      =   150
   ClientTop       =   450
   ClientWidth     =   5400
   LinkTopic       =   "Form1"
   ScaleHeight     =   6400
   ScaleWidth      =   5400
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraConn 
      Caption         =   "Connessione"
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5175
      Begin VB.CheckBox chk2ndGen 
         Caption         =   "2nd Gen Control"
         Height          =   255
         Left            =   2760
         TabIndex        =   4
         Top             =   360
         Value           =   1  'Checked
         Width           =   2175
      End
      Begin VB.CommandButton btnConnect 
         Caption         =   "Connetti / Reset"
         Height          =   375
         Left            =   1440
         TabIndex        =   3
         Top             =   320
         Width           =   1215
      End
      Begin VB.TextBox txtPort 
         Height          =   288
         Left            =   840
         TabIndex        =   2
         Text            =   "1"
         Top             =   360
         Width           =   492
      End
      Begin VB.Label Label1 
         Caption         =   "Porta COM:"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   380
         Width           =   735
      End
   End
   Begin VB.Frame fraPos 
      Caption         =   "Posizione attuale"
      Height          =   975
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   5175
      Begin VB.Label ACoord 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.000"
         Height          =   288
         Left            =   4080
         TabIndex        =   14
         Top             =   480
         Width           =   900
      End
      Begin VB.Label ZCoord 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.000"
         Height          =   288
         Left            =   2760
         TabIndex        =   13
         Top             =   480
         Width           =   900
      End
      Begin VB.Label YCoord 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.000"
         Height          =   288
         Left            =   1440
         TabIndex        =   12
         Top             =   480
         Width           =   900
      End
      Begin VB.Label XCoord 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.000"
         Height          =   288
         Left            =   120
         TabIndex        =   11
         Top             =   480
         Width           =   900
      End
      Begin VB.Label lblA 
         Caption         =   "A"
         Height          =   255
         Left            =   4080
         TabIndex        =   10
         Top             =   240
         Width           =   255
      End
      Begin VB.Label lblZ 
         Caption         =   "Z"
         Height          =   255
         Left            =   2760
         TabIndex        =   9
         Top             =   240
         Width           =   255
      End
      Begin VB.Label lblY 
         Caption         =   "Y"
         Height          =   255
         Left            =   1440
         TabIndex        =   8
         Top             =   240
         Width           =   255
      End
      Begin VB.Label lblX 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   255
      End
   End
   Begin VB.Frame fraJog 
      Caption         =   "Movimento manuale (Jog)"
      Height          =   2295
      Left            =   120
      TabIndex        =   15
      Top             =   2280
      Width           =   5175
      Begin VB.TextBox txtSpeed 
         Height          =   288
         Left            =   3960
         TabIndex        =   26
         Text            =   "650"
         Top             =   1800
         Width           =   972
      End
      Begin VB.Label lblSpeed 
         Caption         =   "Velocit&#224; (SPS):"
         Height          =   255
         Left            =   2760
         TabIndex        =   25
         Top             =   1830
         Width           =   1215
      End
      Begin VB.TextBox txtDist 
         Height          =   288
         Left            =   1440
         TabIndex        =   24
         Text            =   "5"
         Top             =   1800
         Width           =   972
      End
      Begin VB.Label lblDist 
         Caption         =   "Distanza (mm):"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   1830
         Width           =   1215
      End
      Begin VB.CommandButton btnZMinus 
         Caption         =   "Z -"
         Height          =   495
         Left            =   3960
         TabIndex        =   22
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton btnZPlus 
         Caption         =   "Z +"
         Height          =   495
         Left            =   3960
         TabIndex        =   21
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton btnYMinus 
         Caption         =   "Y -"
         Height          =   495
         Left            =   1560
         TabIndex        =   20
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton btnXPlus 
         Caption         =   "X +"
         Height          =   495
         Left            =   2640
         TabIndex        =   19
         Top             =   780
         Width           =   975
      End
      Begin VB.CommandButton btnXMinus 
         Caption         =   "X -"
         Height          =   495
         Left            =   480
         TabIndex        =   18
         Top             =   780
         Width           =   975
      End
      Begin VB.CommandButton btnYPlus 
         Caption         =   "Y +"
         Height          =   495
         Left            =   1560
         TabIndex        =   17
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton btnHome 
         Caption         =   "HOME (tutti gli assi)"
         Height          =   495
         Left            =   2640
         TabIndex        =   16
         Top             =   1200
         Width           =   1215
      End
   End
   Begin VB.Frame fraGcode 
      Caption         =   "G-code"
      Height          =   855
      Left            =   120
      TabIndex        =   27
      Top             =   4680
      Width           =   5175
      Begin VB.CommandButton btnEsegui 
         Caption         =   "Esegui"
         Height          =   375
         Left            =   4080
         TabIndex        =   29
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox txtGcode 
         Height          =   375
         Left            =   120
         TabIndex        =   28
         Text            =   "G1 X10 Y10 Z0 F1.0"
         Top             =   320
         Width           =   3855
      End
   End
   Begin VB.CommandButton btnRipristina 
      Caption         =   "Ripristina dopo Stop"
      Height          =   375
      Left            =   2760
      TabIndex        =   31
      Top             =   5640
      Width           =   1935
   End
   Begin VB.CommandButton btnStop 
      BackColor       =   &H000000FF&
      Caption         =   "STOP EMERGENZA"
      Height          =   375
      Left            =   120
      TabIndex        =   30
      Top             =   5640
      Width           =   2535
   End
   Begin VB.Label sbrBar 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Pronto."
      Height          =   288
      Left            =   120
      TabIndex        =   32
      Top             =   6080
      Width           =   5175
   End
End
Attribute VB_Name = "Main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' --- Stato posizione corrente (usato dai moduli DeskWinAPI/DeskWinNCController) ---
Private CurX As Long
Private CurY As Long
Private CurZ As Long
Private CurA As Long
Private Jogging As Boolean

Private Sub Form_Load()
  ControllerFound = True
  SetupErrorCodes
  sbrBar.Caption = "Pronto. Premi ""Connetti / Reset"" per iniziare."
End Sub

Private Sub Form_Terminate()
  DeskWinClose
End Sub

' --- Connessione ---

Private Sub btnConnect_Click()
  Dim Ack As Byte

  Mode2ndGen = (chk2ndGen.Value = 1)
  Port = Val(txtPort.Text)
  EmStop = False
  Paused = False

  sbrBar.Caption = "Connessione alla porta COM" & Port & "..."
  sbrBar.Refresh

  Dim com As TDeskWinAPICommand
  com.CommandType = RESETCONTROL
  Ack = SendAPICommandToController(com)

  If Ack = COMMANDACCEPTED Then
    sbrBar.Caption = "Controller connesso sulla porta COM" & Port & "."
    UpdatePositionFromController
  Else
    sbrBar.Caption = "Connessione fallita. Controlla porta COM e cavo."
  End If
End Sub

' --- Jog assi ---

Private Sub btnXPlus_Click()
  JogAxis 1, 0, 0, 0
End Sub

Private Sub btnXMinus_Click()
  JogAxis -1, 0, 0, 0
End Sub

Private Sub btnYPlus_Click()
  JogAxis 0, 1, 0, 0
End Sub

Private Sub btnYMinus_Click()
  JogAxis 0, -1, 0, 0
End Sub

Private Sub btnZPlus_Click()
  JogAxis 0, 0, 1, 0
End Sub

Private Sub btnZMinus_Click()
  JogAxis 0, 0, -1, 0
End Sub

Private Sub JogAxis(dX As Long, dY As Long, dZ As Long, dA As Long)
  Dim NewDist As Long
  Dim com As TDeskWinAPICommand
  Dim Ack As Byte

  If Jogging Then Exit Sub
  If EmStop Then
    sbrBar.Caption = "Controller in STOP di emergenza. Premi Ripristina prima."
    Exit Sub
  End If

  Jogging = True
  UpdatePositionFromController

  NewDist = Val(txtDist.Text)

  com.X = CurX + (dX * NewDist)
  com.Y = CurY + (dY * NewDist)
  com.Z = CurZ + (dZ * NewDist)
  com.A = CurA + (dA * NewDist)
  com.EndSPS = 0
  com.SlewSPS = Val(txtSpeed.Text)
  com.CommandType = RAPIDFEED

  sbrBar.Caption = "Movimento in corso..."
  sbrBar.Refresh

  Ack = SendAPICommandToController(com)
  GetStatusUntilInPosition

  Jogging = False
End Sub

' --- Home ---

Private Sub btnHome_Click()
  Dim com As TDeskWinAPICommand
  Dim Ack As Byte
  Dim Axis As Byte

  If EmStop Then
    sbrBar.Caption = "Controller in STOP di emergenza. Premi Ripristina prima."
    Exit Sub
  End If

  sbrBar.Caption = "Homing in corso..."
  sbrBar.Refresh

  For Axis = 0 To 2 ' X, Y, Z - aggiungi 3 per includere l'asse A
    com.CommandType = HOMECONTROL
    com.Axis = Axis
    com.Dir = 0
    com.SlewSPS = Val(txtSpeed.Text)
    Ack = SendAPICommandToController(com)
    GetStatusUntilInPosition
  Next Axis

  sbrBar.Caption = "Homing completato."
  UpdatePositionFromController
End Sub

' --- G-code singola riga ---

Private Sub btnEsegui_Click()
  Dim block As String
  Dim errCode As Long

  If EmStop Then
    sbrBar.Caption = "Controller in STOP di emergenza. Premi Ripristina prima."
    Exit Sub
  End If

  block = txtGcode.Text
  errCode = rs274ngc_read_block(block)

  If errCode = 0 Then
    errCode = rs274ngc_execute_block()
    FlushBuffer
    GetStatusUntilInPosition
    sbrBar.Caption = "Comando eseguito."
  Else
    sbrBar.Caption = "Errore: " & rs274ngc_errors(errCode)
  End If
End Sub

' --- Emergenza ---

Private Sub btnStop_Click()
  DoEmStop True
End Sub

Private Sub btnRipristina_Click()
  DoEmStop False
End Sub

' --- Funzioni di supporto (usate anche dai moduli .bas condivisi) ---

Public Sub UpdateCoords(X As Long, Y As Long, Z As Long, A As Long)
  CurX = X
  CurY = Y
  CurZ = Z
  CurA = A
  XCoord.Caption = Format(CurX, "0.000")
  YCoord.Caption = Format(CurY, "0.000")
  ZCoord.Caption = Format(CurZ, "0.000")
  ACoord.Caption = Format(CurA, "0.000")
  XCoord.Refresh
  YCoord.Refresh
  ZCoord.Refresh
  ACoord.Refresh
End Sub

Public Sub UpdateRPM(RPM As Long)
  ' Non mostrato nell'interfaccia semplificata - lasciato vuoto
  ' per compatibilit&#224; con DeskWinNCController.bas
End Sub

Public Sub DoEmStop(State As Boolean)
  Dim com As TDeskWinAPICommand
  Dim Ack As Byte

  If State Then
    EmStop = True
    Paused = False
    Jogging = False
    com.CommandType = EMERGENCYSTOP
    Ack = SendAPICommandToController(com)
    GetStatusUntilInPosition
    sbrBar.Caption = "*** CONTROLLER IN STOP DI EMERGENZA ***"
  Else
    com.CommandType = GETPOS
    If SendAPICommandToController(com) = COMMANDACCEPTED Then
      sbrBar.Caption = "Controller pronto."
      EmStop = False
    End If
  End If
End Sub

Public Sub UpdatePositionFromController()
  Dim com As TDeskWinAPICommand
  Dim Ack As Byte

  com.CommandType = GETPOS
  Ack = SendAPICommandToController(com)
End Sub

Public Sub GetStatusUntilInPosition()
  Dim com As TDeskWinAPICommand
  Dim Ack As Byte

  InPosition = False
  com.CommandType = GETPOS
  Do While Not InPosition
    Ack = SendAPICommandToController(com)
    DoEvents
    If EmStop Then Exit Do
  Loop
End Sub
