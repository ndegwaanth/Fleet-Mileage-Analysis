VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim Oldvalue As String
    Dim Newvalue As String
    Dim CommentsCol As Long
    Dim cell As Range
    
    ' 1. Stop immediately if more than one cell is changed at once
    If Target.Cells.Count > 1 Then Exit Sub
    If Target.Row = 1 Then Exit Sub
    
    ' 2. Find the column number of the column titled "Comments"
    CommentsCol = 0
    For Each cell In Me.Range("A1:" & Me.Cells(1, Me.Columns.Count).End(xlToLeft).Address)
        If UCase(Trim(cell.Value)) = "COMMENTS" Then
            CommentsCol = cell.Column
            Exit For
        End If
    Next cell
    
    ' 3. If "Comments" doesn't exist or we are editing a different column, EXIT
    If CommentsCol = 0 Then Exit Sub
    If Target.Column <> CommentsCol Then Exit Sub
    
    On Error GoTo Exitsub
    
    ' 4. Run multi-select logic on the Comments column dropdown
    If Target.Validation.Type = 3 Then
        Application.EnableEvents = False
        
        Newvalue = Target.Value
        Application.Undo
        Oldvalue = Target.Value
        Target.Value = Newvalue
        
        If Oldvalue = "" Then
            Target.Value = Newvalue
        Else
            If Newvalue = "" Then
                Target.Value = ""
            Else
                ' Check if selection is already in the cell to act as an uncheck toggle
                If InStr(1, Oldvalue, Newvalue) > 0 Then
                    If InStr(1, Oldvalue, ", " & Newvalue) > 0 Then
                        Target.Value = Replace(Oldvalue, ", " & Newvalue, "")
                    ElseIf InStr(1, Oldvalue, Newvalue & ", ") > 0 Then
                        Target.Value = Replace(Oldvalue, Newvalue & ", ", "")
                    Else
                        Target.Value = Replace(Oldvalue, Newvalue, "")
                    End If
                Else
                    ' Add item with a comma separator
                    Target.Value = Oldvalue & ", " & Newvalue
                End If
            End If
        End If
    End If

Exitsub:
    Application.EnableEvents = True
End Sub

' --- RUN THIS ONCE TO INJECT DROPDOWNS STRICTLY TO THE "COMMENTS" COLUMN ---
Sub InjectCommentsDropdown()
    Dim ws As Worksheet
    Dim headerRow As Range
    Dim cell As Range
    Dim targetCol As Long
    Dim lastRow As Long
    Dim masterList As String
    Dim items As Variant
    Dim i As Integer
    
    Set ws = Me
    lastRow = 1000 ' Adjust this if your spreadsheet rows go past row 1000
    targetCol = 0
    
    ' Scan row 1 to see if "Comments" exists
    Set headerRow = ws.Range("A1:" & ws.Cells(1, ws.Columns.Count).End(xlToLeft).Address)
    For Each cell In headerRow
        If UCase(Trim(cell.Value)) = "COMMENTS" Then
            targetCol = cell.Column
            Exit For
        End If
    Next cell
    
    ' If not found, create a brand new column at the end
    If targetCol = 0 Then
        targetCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, targetCol).Value = "Comments"
        ws.Cells(1, targetCol).Font.Bold = True
    End If
    
    ' Build the pristine list of your essential options
    items = Array("p", "s", "b", "200g", "op", "800g", "600g", "4_square", "xtra_loong")
    
    masterList = ""
    For i = LBound(items) To UBound(items)
        masterList = masterList & items(i) & "_wrong_order, " & _
                     masterList & items(i) & "_date_expiry, " & _
                     masterList & items(i) & "_damage, " & _
                     masterList & items(i) & "_wrapping"
        If i < UBound(items) Then masterList = masterList & ", "
    Next i
    
    ' Clean up any old drop-downs and strictly bind the master list to Comments
    On Error Resume Next
    With ws.Range(ws.Cells(2, targetCol), ws.Cells(lastRow, targetCol)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=masterList
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
    
    MsgBox "Dropdown items injected successfully into the Comments column!", vbInformation, "Done"
End Sub


