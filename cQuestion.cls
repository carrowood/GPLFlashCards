VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cQuestion"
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

Private mstrQuestion As String
Private mstrAnswer As String
Private mstrFileName As String


Public Property Get Question() As String
    Question = mstrQuestion
End Property

Public Property Let Question(ByVal val As String)
    mstrQuestion = val
End Property



Public Property Get Answer() As String
    Answer = mstrAnswer
End Property

Public Property Let Answer(ByVal val As String)
    mstrAnswer = val
End Property



Public Property Get FileName() As String
    FileName = mstrFileName
End Property

Public Property Let FileName(ByVal val As String)
    mstrFileName = val
End Property

