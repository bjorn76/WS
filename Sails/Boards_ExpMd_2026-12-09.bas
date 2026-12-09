Attribute VB_Name = "ExpMd"
Option Explicit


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
    
    Dim R As Long, c As Long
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
       Dim R, c As Long
       Dim md As String
       
    ' Build Data markdown text
      For R = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            md = md & "| " & rng.Cells(R, c).Value & " "
        Next c
        md = md & "|" & vbCrLf
    Next R
    BuildMdDataText = md
    
    
 End Function
    
 Private Function SaveToFile(s As String)
    Dim fNum As Integer
    Dim filePath As String
    ' Save to file
    filePath = ThisWorkbook.Path & "\WS_Boards_Table.md"
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, s
    Close #fNum

  MsgBox "Markdown exported to: " & filePath

End Function
