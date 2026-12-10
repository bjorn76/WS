Attribute VB_Name = "ExpMd"
Option Explicit

Public Function GetBerraRange() As Range
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim rng As Range

    Set ws = ThisWorkbook.Worksheets("Sails")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row ' last used row (col A has data on every row)

    For r = 2 To lastRow ' row 1 = headers
        If StrComp(Trim$(CStr(ws.Cells(r, "Y").Value)), "Berra", vbTextCompare) = 0 Then
            If rng Is Nothing Then
                Set rng = ws.Range(ws.Cells(r, "M"), ws.Cells(r, "X"))
            Else
                Set rng = Union(rng, ws.Range(ws.Cells(r, "M"), ws.Cells(r, "X")))
            End If
        End If
    Next r

    Set GetBerraRange = rng ' Nothing if no match
End Function

Sub SelectBerraRange()
    Dim rng As Range
    Set rng = GetBerraRange()

    If rng Is Nothing Then
        MsgBox "No rows marked 'Berra' in column Y.", vbInformation
    Else
        rng.Worksheet.Activate
        rng.Select
        'MsgBox rng.Rows.Count & " Berra rows found." & vbCrLf & rng.Address(False, False), vbInformation
    End If
End Sub




Sub BerraMarkdownFile()
'    Dim rng As Range
'    SelectBerraRange
'    Set rng = Selection
'
'
'    MsgBox rng.Rows.Count
'
'
'    If Selection.Row < 2 Then
'        MsgBox "The header is included by default. To not incude header in!"
'        Exit Sub
'    End If
'
'
'    ExportMdAutoHeader rng

    'ExportMdAutoHeader GetBerraRange
    'SelectBerraRange
    
    Dim a As Range, r As Range
    Dim i As Integer
    i = 1
    Set r = GetBerraRange
    For Each a In r.Areas
        If i = 1 Then
            ExportMdAutoHeader a
            i = i + 1
        Else
            AppendMd a
        End If
        
    Next a

End Sub



Sub ExportMarkdownFile()


    If Selection.Rows.Count > 250 Then
        MsgBox "To many rows!"
        Exit Sub
    End If
    
    If Selection.Row < 2 Then
        MsgBox "The header is included by default. To not incude header in!"
        Exit Sub
    End If
       

    Dim rng As Range
    Set rng = Selection
    
    ExportMdAutoHeader rng

End Sub


Private Sub ExportMdAutoHeader(rng As Range)
    
    Dim r As Long, c As Long
    Dim md As String
    Dim filePath As String
    Dim fNum As Integer
    'Dim topRow As Long
    'Dim bottomRow As Long
    Dim leftCol As Long
    Dim rightCol As Long
    Dim HeadRng As Range
    Dim mdHeaderString, mdDataString As String
        
    With rng
        'topRow = .Row
        'bottomRow = .Row + .Rows.Count - 1
        leftCol = .Column
        rightCol = .Column + .Columns.Count - 1
    End With
    
    ' Create range including row above
    Set HeadRng = Range(Cells(1, leftCol), Cells(1, rightCol))
    'HeadRng.Select
    
    mdHeaderString = BuildMdHeaderText(HeadRng)
    'Debug.Print mdHeaderString
    mdDataString = BuildMdDataText(rng)
    'Debug.Print mdDataString
    SaveToFile (mdHeaderString & mdDataString)
    
    
End Sub

Private Sub AppendMd(rng As Range)
    
    Dim r As Long, c As Long
    Dim md As String
    Dim filePath As String
    Dim fNum As Integer
    Dim leftCol As Long
    Dim rightCol As Long
    Dim HeadRng As Range
    Dim mdHeaderString, mdDataString As String
        
    With rng
        'topRow = .Row
        'bottomRow = .Row + .Rows.Count - 1
        leftCol = .Column
        rightCol = .Column + .Columns.Count - 1
    End With
    
    
    mdDataString = BuildMdDataText(rng)
    
    SaveToFileAppend (mdDataString)
    
    
End Sub


Private Function BuildMdHeaderText(rng As Range) As String
     Dim md As String
     Dim c As Long
     
    ' Build markdown text
    
    ' Header
    For c = 1 To rng.Columns.Count
        md = md & "| " & rng.Cells(1, c).Value & " "
    Next c
    md = md & "|" & vbCrLf

    ' Separator
    For c = 1 To rng.Columns.Count
        md = md & "|---"
    Next c
    md = md & "|" & vbCrLf
    BuildMdHeaderText = md
  
End Function


Private Function BuildMdDataText(rng As Range) As String
       Dim r, c As Long
       Dim md As String
       
    ' Build Data markdown text
      For r = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            md = md & "| " & rng.Cells(r, c).Value & " "
        Next c
        md = md & "|" & vbCrLf
    Next r
    BuildMdDataText = md
    
    
 End Function
    
 Private Function SaveToFile(s As String)
    Dim fNum As Integer
    Dim filePath As String
    ' Save to file
    filePath = ThisWorkbook.Path & "\WS_Sails_Table.md"
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, s;
    Close #fNum

  'MsgBox "Markdown exported to: " & filePath

End Function


Private Function SaveToFileAppend(s As String)
    Dim fNum As Integer
    Dim filePath As String

    ' Save to file (append)
    filePath = ThisWorkbook.Path & "\WS_Sails_Table.md"
    fNum = FreeFile
    Open filePath For Append As #fNum
    Print #fNum, s;
    Close #fNum

    'MsgBox "Markdown appended to: " & filePath
End Function










