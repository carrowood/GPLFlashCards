Attribute VB_Name = "modFileUtils"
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

Public Function FileExists(strFile As String) As Boolean
    If Dir$(strFile) <> "" Then 'it is either a file or dir and it DOES exist
        If (GetAttr(strFile) And vbDirectory) = vbDirectory Then
            FileExists = False  ' it represents a directory.
        Else
            FileExists = True
        End If
    Else
        FileExists = False
    End If
End Function

Public Function DirExists(strFile As String) As Boolean
    If Dir$(strFile, vbDirectory) <> "" Then DirExists = True Else DirExists = False
End Function

Public Sub MakeDir(strPath As String)
    If Not DirExists(strPath) Then
        MkDir strPath
    End If
End Sub

' It is safer to do this here and return the string array.  If you do this locally
' and you move or rename a file, the second call to the dir function fails
Public Function GetFilesInDir(fullFileName As String) As String()

Dim fileCount As Long
Dim files() As String
Dim my As String

fullFileName = EndPathWithSlash(fullFileName)

my = Dir(fullFileName)  'C:\test\*.txt
Do While my <> ""
    fileCount = fileCount + 1
    ReDim Preserve files(fileCount)
    files(fileCount) = my
    my = Dir
Loop

GetFilesInDir = files

End Function

'just make sure it ends with a slash
Public Function EndPathWithSlash(strPath As String) As String
    If Right(strPath, 1) <> "\" Then
        EndPathWithSlash = strPath + "\"
    Else
        EndPathWithSlash = strPath
    End If
End Function



'Take a fully-qualified PathName and return only the directory path
Public Function PathNamePath(ByVal sPathName As String) As String
    
    Dim lLastSlash As Long
    
    lLastSlash = InStrRev(sPathName, "\")
    
    If lLastSlash > 0 Then
        PathNamePath = Left$(sPathName, lLastSlash)
    Else
        PathNamePath = sPathName
    End If
    
End Function

'Take a fully-qualified PathName and return only the extension
Public Function GetFileExtension(ByVal sPathName As String) As String
    
    Dim lLastPeriod As Long
    Dim lLastSlash As Long
    
    lLastPeriod = InStrRev(sPathName, ".")
    lLastSlash = InStrRev(sPathName, "\")
    
    If (lLastPeriod > 0) And (lLastPeriod > lLastSlash) Then
        GetFileExtension = Right$(sPathName, Len(sPathName) - lLastPeriod)
    Else
        GetFileExtension = ""
    End If
    
End Function

'Take a fully-qualified PathName and return only the filename (no ext)
'If sPathName is a directory then its parent is returned
Public Function GetContainingDir(ByVal sPathName As String) As String
    
    Dim lLastPeriod As Long
    Dim lLastSlash As Long
    
    lLastPeriod = InStrRev(sPathName, ".")
    lLastSlash = InStrRev(sPathName, "\")
    
    If (lLastPeriod > 0) And (lLastPeriod > lLastSlash) Then
        GetContainingDir = Mid$(sPathName, lLastSlash + 1, lLastPeriod - lLastSlash - 1)
    
    ElseIf (lLastSlash > 0) And (lLastPeriod = 0) Then
        GetContainingDir = Right$(sPathName, Len(sPathName) - lLastSlash)
    
    ElseIf (lLastSlash = 0) And (lLastPeriod = 0) And (InStr(1, sPathName, ":") = 0) Then
        GetContainingDir = sPathName
    
    Else
        GetContainingDir = ""
    
    End If
    
End Function


Public Function ReadTextFile(strFileName As String) As String
    On Error GoTo ErrorHandler
    
    Dim fso As FileSystemObject
    Dim line As String
    Dim objTextStream As TextStream
    Dim strID As String
    Dim file As String

    
    Set fso = New FileSystemObject
    Set objTextStream = fso.OpenTextFile(strFileName, ForReading)
    
    'remove comments
    While (Not objTextStream.AtEndOfStream)
        line = objTextStream.ReadLine
        strID = Left(line, 1)
        If (strID <> "#" And Len(line) > 1) Then
            file = file & line & vbNewLine
        End If
    Wend
    
    ReadTextFile = file
    
ErrorHandler:
    objTextStream.Close
    Set objTextStream = Nothing
    Set fso = Nothing
    If (Err) Then ReadTextFile = ""
    
End Function

