Attribute VB_Name = "ExpMd_org"
Option Explicit

Sub ExportMarkdownFile_org()


    Dim rng As Range
    Dim r As Long, c As Long
    Dim md As String
    Dim filePath As String
    Dim fNum As Integer

    'Set rng = Range("A1").CurrentRegion
    Set rng = Selection
    
    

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

    ' Data
    For r = 2 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            md = md & "| " & rng.Cells(r, c).Value & " "
        Next c
        md = md & "|" & vbCrLf
    Next r

    ' Save to file
    filePath = ThisWorkbook.Path & "\table.md"
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, md
    Close #fNum

    MsgBox "Markdown exported to: " & filePath

End Sub

