VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cRegistry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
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

Public Property Get TimerIntervalMinutes() As Integer

    On Error GoTo ErrorHandler
    
    Dim val As String
    Dim intDefault As Integer
    
    intDefault = 15
    val = GetSetting(gstrAppTitle, "Main", "TimerIntervalMinutes", CStr(intDefault))
    
    TimerIntervalMinutes = CInt(val)
    
ErrorHandler:
    If (Err = True) Then
        TimerIntervalMinutes = intDefault
    End If
    
End Property


Public Property Get TimerIntervalSeconds() As Integer

    On Error GoTo ErrorHandler
    
    Dim val As String
    Dim intDefault As Integer
    
    intDefault = 0
    val = GetSetting(gstrAppTitle, "Main", "TimerIntervalSeconds", CStr(intDefault))
    
    TimerIntervalSeconds = CInt(val)
    
ErrorHandler:
    If (Err = True) Then
        TimerIntervalSeconds = intDefault
    End If
    
End Property

Public Property Get FileDir() As String
    Dim val As String
    
    val = GetSetting(gstrAppTitle, "Main", "FileDir", EndPathWithSlash(App.Path) & "Questions")
    FileDir = val
    
End Property

Public Property Let FileDir(ByVal val As String)

    SaveSetting gstrAppTitle, "Main", "FileDir", val
   
End Property

Public Property Let TimerIntervalSeconds(ByVal val As Integer)

    SaveSetting gstrAppTitle, "Main", "TimerIntervalSeconds", CStr(val)
   
End Property

Public Property Let TimerIntervalMinutes(ByVal val As Integer)

    SaveSetting gstrAppTitle, "Main", "TimerIntervalMinutes", CStr(val)
   
End Property
