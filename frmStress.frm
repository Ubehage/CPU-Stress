VERSION 5.00
Begin VB.Form frmStress 
   Caption         =   "Form1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3015
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "frmStress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Enum StressStatus
  sIdle = 1
  sBusy = 2
End Enum

Dim WithEvents IdleTimer As CPUTimer
Attribute IdleTimer.VB_VarHelpID = -1

Dim InStressLoop As Boolean
Dim ExitStressLoop As Boolean

Dim HibernateTimer As Boolean
Dim doStartStress As Boolean
Dim PinFailed As Boolean  'LockProcessToCPU failed: the worker ends and leaves MEMSTATUS_PINFAILED for the main window.

Public Sub Start()
  'A worker that cannot be pinned to its processor ends instead of stressing another one.
  If LockProcessToCPU(SharedMemOffset) = False Then
    PinFailed = True
    ExitNow = True
  End If
  StartIdleTimer
End Sub

Private Sub HibernationTrigger(IsHibernating As Boolean)
  Static wasInStress As Boolean
  If IsHibernating = True Then
    If InStressLoop = True Then
      wasInStress = True
      ExitStressLoop = True
    End If
    HibernateTimer = True
  ElseIf IsHibernating = False Then
    If wasInStress = True Then
      wasInStress = False
      doStartStress = True
    End If
    HibernateTimer = False
    If Not IdleTimer Is Nothing Then IdleTimer.Enabled = True
  End If
End Sub

Private Sub StartIdleTimer()
  KillIdleTimer
  Set IdleTimer = New CPUTimer
  IdleTimer.Interval = 500
  IdleTimer.Enabled = True
End Sub

Private Sub KillIdleTimer()
  If IdleTimer Is Nothing Then Exit Sub
  IdleTimer.Enabled = False
  Set IdleTimer = Nothing
End Sub

Private Sub RunStress()
  Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_RUNNING)
  InStressLoop = True
  Do
    Call StressLoop
    DoEvents2 Me.hWnd
    CheckAppMessage
    If IsProcessAlive(SharedMemory.Instances(0).mProcessID) = False Then
      ExitNow = True
      ExitStressLoop = True
    End If
  Loop Until ExitStressLoop = True
  InStressLoop = False
  ExitStressLoop = False
End Sub

Private Sub CheckAppMessage()
  Select Case TakeSharedCommand(SharedMemOffset)
    Case MEMMSG_RUNSTRESS
      If InStressLoop = False Then doStartStress = True
    Case MEMMSG_STOPSTRESS
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_IDLE)
      If InStressLoop = True Then ExitStressLoop = True
    Case MEMMSG_EXIT
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_EXITING)
      ExitNow = True
      If InStressLoop Then ExitStressLoop = True
    Case MEMMSG_HIBERNATE
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_HIBERNATING)
      HibernationTrigger True
    Case MEMMSG_RESUME
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_IDLE)
      HibernationTrigger False
  End Select
End Sub

Private Sub Form_Unload(Cancel As Integer)
  KillIdleTimer
  'A worker that could not be pinned keeps its slot (process id and MEMSTATUS_PINFAILED), so the main window
  'sees why it ended; the main window clears the slot when it finds the process gone.
  If PinFailed = True Then
    Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_PINFAILED)
  Else
    ClearSharedMemoryIndex SharedMemOffset
  End If
  UnloadAll
End Sub

Private Sub IdleTimer_Timer()
  IdleTimer.Enabled = False
  CheckAppMessage
  If IsProcessAlive(SharedMemory.Instances(0).mProcessID) = False Then ExitNow = True 'The main window is gone.
  If ExitNow = True Then
    Unload Me
    Exit Sub
  End If
  If HibernateTimer = False Then
    If doStartStress = True Then
      doStartStress = False
      RunStress
    End If
  End If
  If Not IdleTimer Is Nothing Then IdleTimer.Enabled = True
End Sub
