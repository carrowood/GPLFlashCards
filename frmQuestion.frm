VERSION 5.00
Begin VB.Form frmQuestion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Question"
   ClientHeight    =   7290
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5520
   Icon            =   "frmQuestion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7290
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnShowAnswer 
      Caption         =   "Show Answer"
      Height          =   495
      Left            =   353
      TabIndex        =   8
      Top             =   5640
      Width           =   1215
   End
   Begin VB.CommandButton cmdConfig 
      Caption         =   "Configure"
      Height          =   495
      Left            =   353
      TabIndex        =   7
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   495
      Left            =   3953
      TabIndex        =   6
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Frame FrameAnswer 
      Caption         =   "Answer"
      Height          =   1935
      Left            =   120
      TabIndex        =   4
      Top             =   3480
      Width           =   5175
      Begin VB.TextBox txtAnswer 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   1575
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   240
         Visible         =   0   'False
         Width           =   4935
      End
   End
   Begin VB.CommandButton cmdDone 
      Caption         =   "Sleep"
      Height          =   495
      Left            =   3953
      TabIndex        =   3
      Top             =   5640
      Width           =   1215
   End
   Begin VB.CommandButton cmdNextQuestion 
      Caption         =   "Next Question"
      Height          =   495
      Left            =   2153
      TabIndex        =   2
      Top             =   5640
      Width           =   1215
   End
   Begin VB.Frame FrameQuestion 
      Caption         =   "Question"
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   5175
      Begin VB.TextBox txtQuestion 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         CausesValidation=   0   'False
         ForeColor       =   &H80000012&
         Height          =   2775
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   240
         Width           =   4935
      End
   End
End
Attribute VB_Name = "frmQuestion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'-------------------------------------------------------------------------->
' Copyright (C) 2004 Chris Arrowood
'
' This file is free software; you can redistribute it and/or modify
' it under the terms of the GNU General Public License as published by
' the Free Software Foundation; either version 2 of the License, or
' (at your option) any later version.
'
' This program is distributed in the hope that it will be useful,
' but WITHOUT ANY WARRANTY; without even the implied warranty of
' MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
' GNU General Public License for more details.
'----------------------------------------------------------------------------
'
' --- Do not modify these!  SVN does it for you
' $LastChangedDate$
' $LastChangedRevision$
' $LastChangedBy$
' $HeadURL$
' $Id$



Option Explicit
Private mbDoAnother As Boolean
Public mbShowConfig As Boolean
Public mbExit As Boolean

Public Property Get ExitNow() As Boolean
    ExitNow = mbExit
End Property

Public Property Let ExitNow(ByVal val As Boolean)
    mbExit = val
End Property

Public Property Get ShowConfig() As Boolean
    ShowConfig = mbShowConfig
End Property

Public Property Let ShowConfig(ByVal val As Boolean)
    mbShowConfig = val
End Property

Private Sub btnShowAnswer_Click()
    txtAnswer.Visible = True
    mbDoAnother = False
End Sub

Private Sub cmdConfig_Click()
    ShowConfig = True
    cmdDone_Click
End Sub

Private Sub cmdDone_Click()
 Me.Hide
 txtAnswer.Visible = False
 mbDoAnother = False
End Sub


Public Property Let DoAnother(ByVal val As Boolean)
    mbDoAnother = val
End Property
Public Property Get DoAnother() As Boolean
    DoAnother = mbDoAnother
End Property

Private Sub cmdExit_Click()
    ExitNow = True
    cmdDone_Click
End Sub

Private Sub cmdNextQuestion_Click()
    cmdDone_Click
    mbDoAnother = True
End Sub
