VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cQuestionFile"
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

Private mstrTitle As String
Private mstrDescription As String
Private mstrCategory As String
Private mstrFileName As String

Public Property Get Title() As String
    Title = mstrTitle
End Property

Public Property Let Title(ByVal val As String)
    mstrTitle = val
End Property


Public Property Get Description() As String
    Description = mstrDescription
End Property

Public Property Let Description(ByVal val As String)
    mstrDescription = Trim(val)
End Property


Public Property Get Category() As String
    Category = mstrCategory
End Property

Public Property Let Category(ByVal val As String)
    mstrCategory = Trim(val)
End Property


Public Property Get FileName() As String
    FileName = mstrFileName
End Property

Public Property Let FileName(ByVal val As String)
    mstrFileName = Trim(val)
End Property





Public Sub ParseFile(strFileName As String)

    On Error GoTo ErrorHandler
    
    Dim strID As String
    Dim strTitle As Variant
    Dim strCategory As String
    Dim strDescription As String
    Dim file As String
    Dim Lines() As String
    Dim strLine As Variant
    'Dim strHeaderParts As String
    Dim iPos As Integer
    Dim strTest As String
    
    mstrFileName = strFileName
    
    strTest = "@@#$&^%*$*$&^%(%&^*%(()&^%)};]{:]@@"
    
    file = ReadTextFile(strFileName)
    
    'seperate Lines
    file = Replace(file, vbCrLf, strTest)
    file = Replace(file, vbCr, strTest)
    file = Replace(file, vbLf, strTest)
    file = Replace(file, vbNewLine, strTest)
    
    Lines = Split(file, strTest, -1, vbTextCompare)
    For Each strLine In Lines
        If (Len(strLine) > 2) Then
            iPos = InStr(1, strLine, "Q:", vbTextCompare)
            If (iPos > 0) Then
                Exit Sub 'we have hit our first question
            Else
                iPos = InStr(1, strLine, "Category:", vbTextCompare)
                 If (iPos > 0) Then
                    mstrCategory = Trim(Right(strLine, Len(strLine) - 9))
                 End If
                iPos = InStr(1, strLine, "Title:", vbTextCompare)
                 If (iPos > 0) Then
                    mstrTitle = Trim(Right(strLine, Len(strLine) - 6))
                 End If
                iPos = InStr(1, strLine, "Description:", vbTextCompare)
                 If (iPos > 0) Then
                    mstrDescription = Trim(Right(strLine, Len(strLine) - 12))
                 End If
            End If
        End If
    Next strLine
    
ErrorHandler:
    If (Err) Then
        MsgBox "Could not parse file header.  This is usually due to improper syntax.", _
            vbOKOnly, "Error loading files"
    End If

End Sub

