VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "<dynamic>"
   ClientHeight    =   8100
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8010
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   8010
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmFiles 
      Caption         =   "Files"
      Height          =   4215
      Left            =   120
      TabIndex        =   10
      Top             =   3120
      Width           =   7815
      Begin VB.CommandButton cmdRightAll 
         Caption         =   "> >"
         Height          =   375
         Left            =   3480
         TabIndex        =   24
         ToolTipText     =   "Move ALL right"
         Top             =   1080
         Width           =   495
      End
      Begin VB.CommandButton cmdRightOne 
         Caption         =   ">"
         Height          =   375
         Left            =   3480
         TabIndex        =   23
         ToolTipText     =   "Move selected right"
         Top             =   1440
         Width           =   495
      End
      Begin VB.CommandButton cmdLeftAll 
         Caption         =   "< <"
         Height          =   375
         Left            =   3480
         TabIndex        =   22
         ToolTipText     =   "Move ALL left"
         Top             =   2160
         Width           =   495
      End
      Begin VB.CommandButton cmdLeftOne 
         Caption         =   "<"
         Height          =   375
         Left            =   3480
         TabIndex        =   21
         ToolTipText     =   "Move selected left"
         Top             =   1800
         Width           =   495
      End
      Begin VB.ListBox lstFilesSelected 
         Height          =   1620
         Left            =   4440
         MultiSelect     =   2  'Extended
         TabIndex        =   18
         Top             =   960
         Width           =   3015
      End
      Begin VB.ListBox lstFilesAvailable 
         Height          =   1620
         Left            =   120
         MultiSelect     =   2  'Extended
         TabIndex        =   11
         Top             =   960
         Width           =   3015
      End
      Begin VB.Label lblFilesSelected 
         Caption         =   "Files Selected:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4440
         TabIndex        =   20
         Top             =   720
         Width           =   3015
      End
      Begin VB.Label lblFileAvailable 
         Caption         =   "Files Available:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   720
         Width           =   2415
      End
      Begin VB.Label lblFileCategoryValue 
         Caption         =   "test"
         Height          =   255
         Left            =   2160
         TabIndex        =   17
         Top             =   3720
         Width           =   5535
      End
      Begin VB.Label lblFileDescriptionValue 
         Caption         =   "test"
         Height          =   615
         Left            =   2160
         TabIndex        =   16
         Top             =   2880
         Width           =   5415
      End
      Begin VB.Label lblFileCategory 
         Caption         =   "Category:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   3720
         Width           =   1695
      End
      Begin VB.Label lblFileDescription 
         Caption         =   "Description:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   14
         Top             =   2880
         Width           =   1215
      End
      Begin VB.Label lblFileDetails 
         Caption         =   "Details:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   2640
         Width           =   1335
      End
      Begin VB.Label lblFiles 
         Caption         =   $"frmMain.frx":0CCA
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   7575
      End
   End
   Begin VB.Frame frmOptions 
      Caption         =   "Options"
      Height          =   1215
      Left            =   120
      TabIndex        =   4
      Top             =   1800
      Width           =   7815
      Begin VB.ComboBox cmbSeconds 
         Height          =   315
         Left            =   3878
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   630
         Width           =   1215
      End
      Begin VB.ComboBox cmbMinutes 
         Height          =   315
         Left            =   1598
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label lblTimerSeconds 
         Caption         =   "seconds."
         Height          =   375
         Left            =   5198
         TabIndex        =   7
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lblMinutes 
         Caption         =   "minutes and"
         Height          =   375
         Left            =   2873
         TabIndex        =   6
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lblTimer 
         Caption         =   "How often should a new question appear?"
         Height          =   375
         Left            =   360
         TabIndex        =   5
         Top             =   360
         Width           =   5415
      End
   End
   Begin VB.Frame frameIntro 
      Caption         =   "Introduction"
      Height          =   1575
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   7815
      Begin VB.Image Image1 
         Height          =   960
         Left            =   6600
         Picture         =   "frmMain.frx":0D7D
         Top             =   360
         Width           =   960
      End
      Begin VB.Label lblIntroduction 
         Caption         =   "Label1"
         Height          =   1095
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   5535
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   495
      Left            =   5558
      TabIndex        =   1
      Top             =   7440
      Width           =   1215
   End
   Begin VB.Timer tmrMainTimer 
      Left            =   3795
      Top             =   7560
   End
   Begin VB.CommandButton cmdStart 
      Caption         =   "Start"
      Height          =   495
      Left            =   1238
      TabIndex        =   0
      Top             =   7440
      Width           =   1215
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuPopupOpen 
         Caption         =   "Open"
      End
      Begin VB.Menu mnuPopupEnabled 
         Caption         =   "Enabled"
         Checked         =   -1  'True
      End
   End
End
Attribute VB_Name = "frmMain"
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

Public gcRegistry As cRegistry
Private mlngSecondsElapseds As Long
Private mbLoading As Boolean
Private mColQuestions As Collection
Private mColQuestionsUsed As Collection
Private mcolQFiles As Collection


Private Sub cmbMinutes_Click()
    If (Not mbLoading) Then
        gcRegistry.TimerIntervalMinutes = cmbMinutes.ListIndex
    End If
End Sub


Private Sub cmbSeconds_Click()
    If (Not mbLoading) Then
        gcRegistry.TimerIntervalSeconds = cmbSeconds.ListIndex
    End If
End Sub

Private Sub cmdExit_Click()
    Me.Hide
    Form_Unload 0
    End
End Sub

Private Sub cmdRightAll_Click()
    Dim i As Integer
    
    For i = 0 To lstFilesAvailable.ListCount - 1
        lstFilesSelected.AddItem lstFilesAvailable.List(i)
    Next
    i = 0
    For i = lstFilesAvailable.ListCount - 1 To 0 Step -1
        lstFilesAvailable.RemoveItem i
    Next
    HandleStartButton
End Sub
Private Sub cmdLeftAll_Click()
    Dim i As Integer
    
    For i = 0 To lstFilesSelected.ListCount - 1
        lstFilesAvailable.AddItem lstFilesSelected.List(i)
    Next
    i = 0
    For i = lstFilesSelected.ListCount - 1 To 0 Step -1
        lstFilesSelected.RemoveItem i
    Next
    HandleStartButton
End Sub

Private Sub UnselectAllAvailable()
    Dim i As Integer
    Dim strTmp As String
    
    ClearFileLabels
    
    strTmp = GetSelectedItem(lstFilesSelected)
    
    For i = 0 To lstFilesAvailable.ListCount - 1
        lstFilesAvailable.Selected(i) = False
    Next
    
    SetSelectedItem lstFilesSelected, strTmp
End Sub

Private Sub UnselectAllSelected()
    Dim i As Integer
    Dim strTmp As String
    
    ClearFileLabels
    
    strTmp = GetSelectedItem(lstFilesAvailable)
    
    For i = 0 To lstFilesSelected.ListCount - 1
        lstFilesSelected.Selected(i) = False
    Next
    
    SetSelectedItem lstFilesAvailable, strTmp
End Sub


Private Function GetSelectedItem(lstBox As ListBox) As String
    Dim selIndexes As String
    Dim i As Integer
    
    For i = 0 To lstBox.ListCount - 1
        If (lstBox.Selected(i)) Then
            selIndexes = selIndexes + CStr(i) + ","
        End If
    Next
    
    GetSelectedItem = selIndexes
End Function

Private Sub SetSelectedItem(lstBox As ListBox, selIndexes As String)
    Dim strIndexArray() As String
    Dim strIndex As Variant
    
    strIndexArray = Split(selIndexes, ",")
    
    For Each strIndex In strIndexArray
        If (IsNumeric(strIndex)) Then
            lstBox.Selected(CInt(strIndex)) = True
        End If
    Next
        
End Sub

Private Sub HandleStartButton()
    If (lstFilesSelected.ListCount > 0) Then
        cmdStart.Enabled = True
    Else
        cmdStart.Enabled = False
    End If
    ClearFileLabels
End Sub

Private Sub cmdLeftOne_Click()
    Dim i As Integer
    
    For i = lstFilesSelected.ListCount - 1 To 0 Step -1
        If (lstFilesSelected.Selected(i)) Then
            lstFilesAvailable.AddItem lstFilesSelected.List(i)
            lstFilesSelected.RemoveItem i
        End If
    Next
    HandleStartButton
End Sub

Private Sub cmdRightOne_Click()
    Dim i As Integer
    
    For i = lstFilesAvailable.ListCount - 1 To 0 Step -1
        If (lstFilesAvailable.Selected(i)) Then
            lstFilesSelected.AddItem lstFilesAvailable.List(i)
            lstFilesAvailable.RemoveItem i
        End If
    Next
    HandleStartButton
End Sub

Private Sub cmdStart_Click()
    Hook Me.hwnd   ' Set up our handler
    AddIconToTray Me.hwnd, Me.Icon, Me.Icon.Handle, App.Title
    Me.Hide
    BuildQuestionList
    StartTimer
End Sub

' Handler for mouse events occuring in system tray.
' Show our Popup Menu in the system tray
Public Sub SysTrayMouseEventHandler()
    SetForegroundWindow Me.hwnd
    PopupMenu mnuPopup, vbPopupMenuRightButton
End Sub


Private Sub Form_Load()

    On Error GoTo ErrorHandler
    
    mbLoading = True
    ClearFileLabels
    App.Title = gstrAppTitle
    Me.Caption = gstrAppTitle
    lblIntroduction.Caption = gstrIntroduction
    Set gcRegistry = New cRegistry
    Set mColQuestions = New Collection
    Set mColQuestionsUsed = New Collection
    Set mcolQFiles = New Collection
    
    InitComboBoxes
    InitFileList
    SetStartButton
    
    
ErrorHandler:
    mbLoading = False
    
End Sub

Private Sub SetStartButton()
    Dim i As Integer
    cmdStart.Enabled = False
    
    i = 0
    While (i < lstFilesAvailable.ListCount)
        If (lstFilesAvailable.Selected(i)) Then
            cmdStart.Enabled = True
        End If
        i = i + 1
    Wend
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo ErrorHandler
    
    Set gcRegistry = Nothing
    Set mColQuestions = Nothing
    Set mColQuestionsUsed = Nothing
    Set mcolQFiles = Nothing
ErrorHandler:
    
End Sub

Private Sub InitFileList()
    Dim files() As String
    Dim file As Variant
    Dim QFile As cQuestionFile
    
    On Error GoTo ErrorHandler
    
    lstFilesAvailable.Clear
    If (Not DirExists(gcRegistry.FileDir)) Then
        MakeDir gcRegistry.FileDir
    End If
    
    files = GetFilesInDir(gcRegistry.FileDir)
    
    For Each file In files
        If (GetFileExtension(file) = "txt") Then
            Set QFile = New cQuestionFile
            QFile.ParseFile EndPathWithSlash(gcRegistry.FileDir) & file
            If (QFile.Title <> "") Then
                lstFilesAvailable.AddItem QFile.Title
                mcolQFiles.Add QFile, QFile.Title
            Else
                lstFilesAvailable.AddItem file
                mcolQFiles.Add QFile, file
            End If
        End If
    Next
    
ErrorHandler:
    If (Err) Then
        MsgBox "Some files were not listed.  This is usually due to improper syntax.", _
            vbOKOnly, "Error listing files"
    End If
    Set QFile = Nothing
    Set file = Nothing
    
End Sub

Private Sub InitComboBoxes()

Dim i As Integer
    cmbMinutes.Clear
    cmbSeconds.Clear
    For i = 0 To 99
        cmbMinutes.AddItem CStr(i), i
        cmbSeconds.AddItem CStr(i), i
    Next i
    
    cmbMinutes.ListIndex = CInt(gcRegistry.TimerIntervalMinutes)
    cmbSeconds.ListIndex = CInt(gcRegistry.TimerIntervalSeconds)
    
End Sub

Private Sub lstFilesAvailable_Click()
    Dim QFile As cQuestionFile
    Dim strID As String
    
    On Error GoTo ErrorHandler
    
    UnselectAllSelected
    If (lstFilesAvailable.SelCount = 1) Then
        strID = lstFilesAvailable.List(GetFirstSelected(lstFilesAvailable))
        Set QFile = mcolQFiles.Item(strID)
        SetFileLabels QFile
    End If
    
ErrorHandler:
    Set QFile = Nothing
    
End Sub

Private Sub lstFilesSelected_Click()
    Dim QFile As cQuestionFile
    Dim strID As String
    
    On Error GoTo ErrorHandler
    
    UnselectAllAvailable
    If (lstFilesSelected.SelCount = 1) Then
        strID = lstFilesSelected.List(GetFirstSelected(lstFilesSelected))
        Set QFile = mcolQFiles.Item(strID)
        SetFileLabels QFile
    End If
    
ErrorHandler:
    Set QFile = Nothing
    

End Sub

Private Sub SetFileLabels(QFile As cQuestionFile)
    lblFileCategoryValue.Caption = QFile.Category
    lblFileDescriptionValue.Caption = QFile.Description
End Sub

Private Sub ClearFileLabels()
    lblFileCategoryValue.Caption = ""
    lblFileDescriptionValue.Caption = ""
End Sub

Private Function GetFirstSelected(lstBox As ListBox) As Integer
    Dim i As Integer
    
    For i = 0 To lstBox.ListCount - 1
        If (lstBox.Selected(i)) Then
            GetFirstSelected = i
            Exit Function
        End If
    Next
End Function

Private Sub mnuPopupEnabled_Click()
    If (mnuPopupEnabled.Checked) Then
        mnuPopupEnabled.Checked = False
        StopTimer
    Else
        mnuPopupEnabled.Checked = True
        StartTimer
    End If
End Sub


'The user has clicked "Open" in the tray menu
Private Sub mnuPopupOpen_Click()
    Unhook    ' Return event control to windows
    StopTimer
    Me.Show
    RemoveIconFromTray
End Sub

Private Sub SetupTimer()
    tmrMainTimer.Interval = 1000 '1 sec
End Sub

Public Sub StartTimer()
    SetupTimer
    tmrMainTimer.Enabled = True
End Sub

Public Sub StopTimer()
    tmrMainTimer.Enabled = False
    mlngSecondsElapseds = 0
End Sub


Private Sub tmrMainTimer_Timer()
    Dim desiredSeconds As Integer
    
    mlngSecondsElapseds = mlngSecondsElapseds + 1
    
    desiredSeconds = (gcRegistry.TimerIntervalMinutes * 60) + (gcRegistry.TimerIntervalSeconds)
    
    If (mlngSecondsElapseds >= desiredSeconds) Then
        StopTimer
        AskQuestion
        While (frmQuestion.DoAnother)
            AskQuestion
        Wend
        If (frmQuestion.ShowConfig) Then
            frmQuestion.ShowConfig = False 'reset it
            Me.Show
        ElseIf (frmQuestion.ExitNow) Then
            cmdExit_Click
        Else
            StartTimer
        End If
        
    End If
    
End Sub

Private Sub AskQuestion()
    Dim questionNum As Integer
    Dim Question As cQuestion
    
    On Error GoTo ErrorHandler
    
    If (mColQuestions.Count = 0) Then
        Dim i As Integer
        For i = mColQuestionsUsed.Count To 1 Step -1
            Set Question = mColQuestionsUsed.Item(i)
            mColQuestions.Add Question
            mColQuestionsUsed.Remove (i)
        Next
    End If
    
    'MsgBox "test", vbOKOnly, "Test"
    questionNum = Rand(1, mColQuestions.Count)
    Set Question = mColQuestions.Item(questionNum)
    mColQuestions.Remove questionNum
    mColQuestionsUsed.Add Question
    
    frmQuestion.txtQuestion = Question.Question
    frmQuestion.txtAnswer = Question.Answer
    frmQuestion.Show vbModal, Me
    
ErrorHandler:
    Set Question = Nothing
    
    If (Err) Then
        MsgBox "Error: " & Err.Description, vbOKOnly, "Error"
    End If
    
End Sub

Private Sub BuildQuestionList()
    Dim FileName As String
    Dim i As Integer
    Dim itemID As String
    Dim QFile As cQuestionFile
    
    On Error GoTo ErrorHandler
    
    i = 0
    While (i < lstFilesSelected.ListCount)
        itemID = lstFilesSelected.List(i)
        Set QFile = mcolQFiles.Item(itemID)
        
        If (QFile.FileName <> "") Then
            LoadFile QFile.FileName
        End If

        i = i + 1
    Wend
    
ErrorHandler:
    Set QFile = Nothing
    
End Sub


Private Sub LoadFile(strFileName As String)

    On Error GoTo ErrorHandler
    
    Dim line As String
    Dim strID As String
    Dim strQuestion As Variant
    Dim Questions() As String
    Dim strAnswer As String
    Dim QuestionParts() As String
    Dim file As String
    Dim Question As cQuestion
    Dim iPos As Integer
    
    file = ReadTextFile(strFileName)
    iPos = InStr(1, file, "Q:", vbTextCompare)
    
    'remove header info
    file = Right(file, Len(file) - (iPos - 1))
    
    'seperate questions
    Questions = Split(file, "Q:", -1, vbTextCompare)
    For Each strQuestion In Questions
        If (Len(strQuestion) > 2) Then
            QuestionParts = Split(strQuestion, "A:", -1, vbTextCompare)
            Set Question = New cQuestion
            Question.Question = RemoveEndingNewLines(QuestionParts(0))
            Question.Answer = RemoveEndingNewLines(QuestionParts(1))
            Question.FileName = strFileName
            mColQuestions.Add Question
        End If
    Next strQuestion
    
ErrorHandler:
    If (Err) Then
        MsgBox "Some files were not loaded.  This is usually due to improper syntax.", _
            vbOKOnly, "Error loading files"
    End If

End Sub

Private Function RemoveEndingNewLines(str As String)
    Dim strTest As String
    
    strTest = "@@#$&^%*$*$&^%(%&^*%(()&^%)};]{:]@@"
    
    str = Replace(str, vbNewLine, strTest)
    While (Right(str, Len(strTest)) = strTest)
        str = Left(str, Len(str) - Len(strTest))
    Wend
    
    RemoveEndingNewLines = Replace(str, strTest, vbNewLine)
    
End Function


'===============================================
'Rand - Return a random number in a given range.
'
'Parameters:
'  Low  - The lower bounds of the range.
'  High - The upper bounds of the range.
'
'Returns:
'  Returns a random number from Low..High.
'===============================================

Public Function Rand(ByVal Low As Long, _
                     ByVal High As Long) As Long
    Randomize
  Rand = Int((High - Low + 1) * Rnd) + Low
End Function

