
unMergeWs = '''
    Public Sub unMergeWs(ws As Worksheet)
    Dim rng As Range
    For Each rng In ws.UsedRange.Cells
        If rng.MergeCells Then rng.MergeArea.UnMerge
    Next rng

    End Sub
'''

findAdds = '''
Public Function findAdds(ws As Worksheet)
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long

  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) And rng.Locked Then
      If Not rng.HasFormula And InStr(1, CStr(rng.Value), "добавить", vbTextCompare) > 0 Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findAdds = rngArr

End Function
'''

findRedText = '''
Public Function findRedText(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Font.Color = 255 and Len(CStr(rng.Value)) > 0 Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findRedText = rngArr

End Function
'''

findYellow = '''
Public Function findYellow(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Interior.Color = RGB(255, 255, 153) Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findYellow = rngArr

End Function
'''

findCyan = '''
Public Function findCyan(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Interior.Color = RGB(204, 255, 255) Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findCyan = rngArr

End Function
'''

findGreen = '''
Public Function findGreen(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Interior.Color = RGB(204, 255, 204) Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findGreen = rngArr

End Function
'''

findNew = '''
Public Function findNew(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Interior.Color = RGB(255, 204, 153) Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findNew = rngArr

End Function
'''

findFill = '''
Public Function findFill(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Interior.Color = RGB(211, 219, 219) Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findFill = rngArr

End Function
'''

findFormat = '''
Public Function findFormat(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Font.Color = 5287936 Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findFormat = rngArr

End Function
'''

findClear = '''
Public Function findClear(ws) As Variant
  Dim rngArr() As Variant
  Dim rng As Range
  Dim i As Long
  
  i = 1
  For Each rng In ws.UsedRange.Cells
    If Not (rng.EntireRow.Hidden Or rng.EntireColumn.Hidden) Then
      If rng.Font.Color = 15773696 Then
        ReDim Preserve rngArr(1 To i)
        rngArr(i) = rng.Address(False, False, xlA1)
        i = i + 1
      End If
    End If
  Next rng
  findClear = rngArr

End Function
'''


setStandard = '''
Public Sub setStandard(ws As Worksheet)
  addNamesAxes ws
  moveTables ws
  setVisFlags ws
  setSize ws
End Sub


Public Sub addNamesAxes(ws As Worksheet)
  Dim rng As Range, i As Long

  For each rng in Intersect(ws.UsedRange.EntireColumn, ws.Rows(1)).Cells
    if TypeName(rng.value) = "Boolean" Then
      ws.rows(1).Insert Shift:=xlShiftDown
      Exit for
    End if
  Next rng

  For each rng in Intersect(ws.UsedRange.EntireRow, ws.Columns(1)).Cells
    if TypeName(rng.value) = "Boolean" Then
      ws.Columns(1).Insert Shift:=xlShiftToRight
      Exit for
    End if
  Next rng
End Sub


Public Sub moveTables(ws As Worksheet)
  Dim rng As Range, rngCell As Range
  Dim i As Long
  
  Set rng = ws.UsedRange.Find("№ п/п", , xlFormulas, xlWhole, xlByRows, xlNext, False)
  If rng Is Nothing Then
    For i = 1 To getNumAxe(ws, True)
      If Not ws.Columns(i).Hidden Then
        For Each rngCell In getAxe(ws, i, True).Cells
          If TypeName(rngCell.Value) = "Boolean" Then Exit For
          If Not IsEmpty(rngCell) And rngCell.Borders(xlEdgeBottom).ColorIndex = 15 Then
            Set rng = rngCell
            GoTo Insert_
          End If
        Next rngCell
      End if
    Next i
  End If

Insert_:
  If Not rng Is Nothing Then
    For i = 1 To 28 - rng.Column
      rng.Offset(0, -1).EntireColumn.Insert Shift:=xlShiftToRight
    Next i
    
    For Each rngCell In getAxe(ws, rng.Column, True).Cells
      If Not IsEmpty(rngCell) And rngCell.Borders(xlEdgeBottom).ColorIndex = 15 Then
        corrHeadersTbls rngCell
        For i = 1 To 21 - rngCell.Row
          rngCell.Offset(-1, 0).EntireRow.Insert Shift:=xlShiftDown
        Next i
        If InStr(1, rngCell.Formula, "ORG", vbTextCompare) = 0 And ws.Name <> "Титульный" And ws.Name <> "Список листов" Then
          With rngCell.Offset(-1, 0)
            .EntireRow.Insert Shift:=xlShiftDown
            .NumberFormat = "General"
            .Formula = "=ORG"
            .Resize(1, 3).Merge
            .RowHeight = 35
            .Font.Bold = True
            .MergeArea.HorizontalAlignment = xlLeft
          End With
        End If
        Exit For
      End If
    Next rngCell
  End If
End sub


Public Sub corrHeadersTbls(rng As Range)
  Dim i As Long
  i = 1
  Do While (IsEmpty(rng.Offset(0, i)) And rng.Offset(0, i).Borders(xlEdgeBottom).ColorIndex = 15 And _
      rng.Offset(0, i).Borders(xlEdgeRight).ColorIndex <> 15)
    i = i + 1
  Loop
  With rng.Parent.Range(rng, rng.Offset(0, i - 1))
    .Merge
  End With
  rng.MergeArea.HorizontalAlignment = xlLeft
  rng.MergeArea.VerticalAlignment = xlCenter
End Sub


Public Sub setVisFlags(ws As Worksheet)
  Dim rng As Range, rngInter as Range
  Dim endColumn As Long
  Dim size As Long
  endColumn = getNumAxe(ws, True)
  

  For Each rng In getAxe(ws, 2, True).Cells
    If rng.Row > 20 And IsEmpty(rng) And TypeName(rng.Offset(0, 1).Value) <> "Boolean" and Not isDyn(rng) Then
      Set rngInter = ws.range(ws.Cells(rng.Row, 28), ws.Cells(rng.Row, endColumn))
      With rng.offset(0, 2)
        size = WorksheetFunction.RoundUp(.rowHeight, 0)
        .NumberFormat = "General"
        If hasRngUsers(rngInter) Then
          .value = size
        ElseIf WorksheetFunction.CountA(rngInter) = 0 Then
          If WorksheetFunction.CountA(rngInter.Offset(-1, 0)) <> 0 Then
            .value = size
          Else:
            .value = 0
          End If
        Else:
          .value = size
        End if
      End with
    End If
  Next rng
  

  For Each rng In getAxe(ws, 2).Cells
    If rng.Column > 27 And IsEmpty(rng) And TypeName(rng.Offset(1, 0).Value) <> "Boolean" Then
      Set rngInter = getAxe(ws, rng.Column, True)
      size = WorksheetFunction.RoundUp(rng.ColumnWidth, 0)
      With rng.offset(2, 0)
        .NumberFormat = "General"
        if hasRngUsers(rngInter) Then
          .value = size
        ElseIf WorksheetFunction.CountA(rngInter) = 0 Then
          .value = 0
        Else:
          .value = size
        End if
      End with
    End if
  Next rng
End Sub


Public Sub setSize(ws As Worksheet)
  Dim rng As Range
    
  For Each rng In getAxe(ws, 4, True).Cells
   rng.NumberFormat = "General"
   If IsEmpty(rng) Then
      If rng.Row > 20 Then
        rng.Value = WorksheetFunction.RoundUp(rng.RowHeight, 0)
      ElseIf rng.Row = 20 Then
        rng.Value = 15
      ElseIf rng.Row < 20 and rng.Row > 3 Then
        rng.Value = 25
      End If
    End If
  Next rng
  
  For Each rng In getAxe(ws, 4).Cells
    rng.NumberFormat = "General"
    If IsEmpty(rng) Then
      If rng.Column > 27 Then
        rng.Value = WorksheetFunction.RoundUp(rng.ColumnWidth, 0)
      ElseIf rng.Column = 27 Then
        rng.Value = 6
      ElseIf not rng.Column > 27 and rng.Column > 3 Then
        rng.Value = 8
      End If
    End If
  Next rng
End Sub
'''


formWB = '''
Public Function getWS(wb as Workbook, Optional blnTech As Boolean = False) As Variant
  Dim ws As Worksheet
  Dim rngArr() As Variant
  Dim i As Long

  i = 1
  For Each ws In wb.Worksheets
    If ws.Tab.Color <> RGB(255, 204, 153) Or blnTech Then
      ReDim Preserve rngArr(1 To i)
      rngArr(i) = ws.Name
      i = i + 1
    End If
  Next ws
  getWS = rngArr
End Function
'''


formTbl = '''
Public Function getTables(ws As Worksheet)
  Dim resArr() As Variant
  Dim i As Long, endRow As Long, endColumn As Long
  Dim rng As Range
  Dim startAdr As String

  i = 1
  startAdr = "AB23"
  endRow = getNumAxe(ws)
  endColumn = getNumAxe(ws, True)
  For Each rng In ws.Range(startAdr, ws.Cells(endRow + 1, 28)).Cells
    If Not IsEmpty(rng) And rng.Locked And rng.MergeArea.Columns.Count > 1 Or rng.Row > endRow Then
      ReDim Preserve resArr(1 To i)
      resArr(i) = ws.Range(ws.Range(startAdr), ws.Cells(rng.Row - 1, endColumn)).Address
      startAdr = rng.Address
      i = i + 1
    End If
  Next rng
  getTables = resArr
End Function


Public Sub setTblNames(rngTbl As Range, wsCodeName As String, num as Long, colStartAdds as Long)
  Dim rng As Range
  Dim startRow as Long, endRow as Long, startCol as Long, endCol as Long, i as Long
  Dim rowsTbl as Long, colsTbl as Long
  Dim ws as Worksheet

  Set ws = rngTbl.Parent
  rowsTbl = rngTbl.Rows.Count
  colsTbl = rngTbl.Columns.Count

  For i = 1 to rowsTbl
    If startRow Then Exit For
    For Each rng In rngTbl.Rows(i).Cells
      If hasRngUsers(rng) Then
        startRow = rng.Row
        Exit For
      End If
    Next rng
  Next i

  For i = 1 to colsTbl
    if startCol Then Exit For
    If rngTbl.Columns(i).Column >= colStartAdds Then
      For Each rng In rngTbl.Columns(i).Cells
        If hasRngUsers(rng) Then
          startCol = rng.Column
          Exit For
        End If
      Next rng
    End if
  Next i

  If startRow > 0 And startCol > 0 Then ws.cells(startRow, startCol).Name = "tblStart_" & num & "_" & wsCodeName

  For i = rowsTbl to 1 Step -1
    if endRow Then Exit For
    For Each rng In rngTbl.Rows(i).Cells
      If hasRngUsers(rng) Then
        Do While isDyn(rng)
          Set rng = rng.Offset(1, 0)
        Loop 
        endRow = rng.row
        Exit For
      End If
    Next rng
  Next i

  For i = colsTbl to 1 Step -1
    if endCol Then Exit For
    If rngTbl.Columns(i).Column >= colStartAdds Then
      For Each rng In rngTbl.Columns(i).Cells
        If hasRngUsers(rng) Then
          endCol = rng.Column
          Exit For
        End If
      Next rng
    End if
  Next i

  If endRow > 0 And endCol > 0 Then ws.cells(endRow, endCol).Name = "tblEnd_" & num & "_" & wsCodeName
End Sub


Public Sub setRegFormulas(rngTbl As Range)
  Dim rng As Range
  Dim ws as Worksheet
  Dim strVal as String

  Set ws = rngTbl.Parent
  For Each rng In rngTbl.Cells
    If isEmpty(rng) And Not rng.Locked Then
      strVal = rng.address(True, True, , True)
      rng.Formula = "='" & Replace(Mid(strVal, InStr(1, strVal, "]") + 1), "-ВР", "", , , vbTextCompare)
    End if
  Next rng
End Sub
'''


formWS = '''
Public Function getAdds(ws as Worksheet)
  Dim resArr() As Variant
  Dim i As Long
  Dim rng As Range

  i = 1
  For Each rng In ws.UsedRange.Cells
    If rng.Locked And InStr(1, CStr(rng.Value), "добавить", vbTextCompare) > 0 Then
      ReDim Preserve resArr(1 To i)
      resArr(i) = rng.Address
      i = i + 1
    End If
  Next rng
  getAdds = resArr
End Function


Public Function getDels(ws as Worksheet)
  Dim resArr() As Variant
  Dim i As Long
  Dim rng As Range, rngCell as Range

  i = 1
  For Each rng In ws.UsedRange.Cells
    If rng.Locked And CStr(rng.Value) = CStr(ChrW(215)) Then
      ReDim Preserve resArr(1 To i)
      resArr(i) = rng.MergeArea.Address
      With rng.MergeArea
        If .HorizontalAlignment <> xlCenter Then .HorizontalAlignment = xlCenter
        If .VerticalAlignment <> xlCenter Then .VerticalAlignment = xlCenter
        If .Borders(xlEdgeBottom).LineStyle <> xlNone Then .Borders(xlEdgeBottom).LineStyle = xlNone
        If .Borders(xlEdgeTop).LineStyle <> xlNone Then .Borders(xlEdgeTop).LineStyle = xlNone
      End With
      i = i + 1
    End If
  Next rng
  getDels = resArr
End Function


Public Sub corrVisDyn(rngRng as Range, col as Long)
  Dim ws As Worksheet
  Set ws = rngRng.Parent

  Dim rngT as Range
  Dim rng As Range
  For Each rng In Intersect(rngRng.Resize(rngRng.Rows.Count - 1).EntireRow, ws.Columns(2)).Cells
    Set rngT = ws.Cells(rng.Row, col)
    If isEmpty(rng) Then rng.Formula = "=" & rngT.address(False, False) & "<>" & rngT.address(True, True)
  Next rng
End Sub


Public Function getNums(ws As Worksheet)
  Dim re As Object
  Set re = CreateObject("VBScript.RegExp")
  re.Pattern = "^\d+" ' "^\d+$"
  
  Dim resArr() As Variant
  Dim i As Long, j as Long, colCount
  Dim rng As Range
  Dim strVal As String
  Dim hasNums As Boolean

  Dim minRow as Integer
 If ws.Name = "Комментарии" Then
    minRow = 22
  Else:
    minRow = 24
  End if
  i = 1
  For j = ws.UsedRange.Column to getNumAxe(ws, True)
    if j > 26 Then
      hasNums = False
      For Each rng In getAxe(ws, j, True).Cells
        If rng.row > minRow Then
          If hasRngUsers(rng) or rng.HasFormula And Not IsNumeric(rng.Value) Then
            hasNums = False
            Exit For
          ElseIf Not hasNums Then
            If re.Test(CStr(rng.Value)) Then hasNums = True
          End If
        End if
      Next rng
      If hasNums Then
        ReDim Preserve resArr(1 To i)
        resArr(i) = j
        i = i + 1
      End If
    End if
  Next j
  getNums = resArr
End Function

Public Function moveBlocks(ws As Worksheet, colBlocks as Long)
  ws.Columns(colBlocks).Cut
  ws.Columns(colBlocks + 2).Insert
  ws.Columns(colBlocks + 1).Cut
  ws.Columns(colBlocks).Insert
End Function


Public Sub setFont(ws As Worksheet)
  Dim endCol As Long, endRow As Long
  Dim rng As Range
  
  endRow = getNumAxe(ws)
  endCol = getNumAxe(ws, True)
  For Each rng In ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Cells
    With rng.Font
      If .Name = "Wingdings 2" Then
        If .Size <> 11 Then .Size = 11
      ElseIf .Name = "Calibri" Then
        .Size = .Size - 2
      End If
      if not .Name = "Tahoma" Then .Name = "Tahoma"
    End With
    With rng.MergeArea
      If .VerticalAlignment <> xlCenter Then .VerticalAlignment = xlCenter
    End with
  Next rng
End Sub


Sub clearValidation(ws As Worksheet)
  Dim endCol As Long, endRow As Long
  Dim rng As Range
  
  endRow = getNumAxe(ws)
  endCol = getNumAxe(ws, True)
  For Each rng In ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Cells
    If HasValidation(rng) Then
      If rng.Locked and rng.Interior.ColorIndex <> 35 Then
        rng.Validation.Delete
      ElseIf rng.Validation.Type = xlValidateTextLength Then
        rng.Validation.Delete
      ElseIf rng.Validation.Type = xlValidateWholeNumber And _
        (rng.NumberFormat = "0" Or rng.NumberFormat = "#,##0") And _
        CStr(rng.Validation.Formula1) = "-9,99999999999999E+23" And CStr(rng.Validation.Formula2) = "9,99999999999999E+23" Then
              rng.Validation.Delete
      ElseIf rng.Validation.Type = xlValidateDecimal And CStr(rng.Validation.Formula1) = "-9,99999999999999E+23" And _
          CStr(rng.Validation.Formula2) = "9,99999999999999E+23" Then
              rng.Validation.Delete
      End If
    End If
  Next rng
End Sub


Sub clearValue(ws As Worksheet)
  Dim endCol As Long, endRow As Long
  Dim rng As Range
  
  endRow = getNumAxe(ws)
  endCol = getNumAxe(ws, True)
  For Each rng In ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Cells
    If Not rng.HasFormula and Not IsEmpty(rng) Then
      If Not rng.Locked and (rng.Interior.ColorIndex = 34 Or rng.Interior.ColorIndex = 36) Then rng.MergeArea.ClearContents
    End If
  Next rng
End Sub


Sub clearComments(ws As Worksheet)
  Dim comm As Comment
  For Each comm In ws.Comments
    If comm.Visible Then comm.Delete
  Next comm
End Sub

Sub ReduceUsedRange(ws As Worksheet)
  Dim i As Long
  Dim lngLastFilledColumn As Long
  Dim lngLastFilledRow As Long
  Dim rngLastCell As Range
  Dim rngUsedRange As Range
  Dim strUsedRangeAddress As String * 19
  
  Set rngUsedRange = ws.UsedRange
  strUsedRangeAddress = rngUsedRange.Address
  
  Set rngLastCell = rngUsedRange.SpecialCells(xlCellTypeLastCell)
  
  For i = rngUsedRange.Column + rngUsedRange.Columns.Count - 1 To rngUsedRange.Column Step -1
    If Not IsRangeEmptyAndHasNoDependents(ws.Columns(i)) Then
      lngLastFilledColumn = i
      Exit For
    End If
  Next
  For i = rngUsedRange.Row + rngUsedRange.Rows.Count - 1 To rngUsedRange.Row Step -1
    If Not IsRangeEmptyAndHasNoDependents(ws.Rows(i)) Then
      lngLastFilledRow = i
      Exit For
    End If
  Next
  
  If rngLastCell.Column > lngLastFilledColumn Or rngLastCell.Row > lngLastFilledRow Then
    If rngLastCell.Column > lngLastFilledColumn Then
      ws.Range(ws.Cells(1, lngLastFilledColumn + 1), ws.Cells(1, rngLastCell.Column)).EntireColumn.Delete
    End If
    Set rngLastCell = ws.UsedRange.SpecialCells(xlCellTypeLastCell)
    If rngLastCell.Row > lngLastFilledRow Then
      ws.Rows(lngLastFilledRow + 1 & ":" & rngLastCell.Row).Delete
    End If
  End If
End Sub

Function IsRangeEmptyAndHasNoDependents(rngT As Range) As Boolean
  On Error GoTo NotEmpty:
  
  IsRangeEmptyAndHasNoDependents = True

  Dim rngCell As Range
  
  For Each rngCell In Intersect(rngT.Parent.UsedRange, rngT.Cells)
    If rngCell.Value > 0 Then GoTo NotEmpty ' ðàçäåëüíûå óñëîâèÿ äëÿ óñêîðåíèÿ ðàáîòû
    If rngCell.HasFormula Then GoTo NotEmpty
    If rngCell.Interior.ColorIndex <> xlNone Then GoTo NotEmpty
    If HasRngDependents(rngCell) Then GoTo NotEmpty
  Next
  
  Exit Function
NotEmpty:
  IsRangeEmptyAndHasNoDependents = False
End Function

Function HasRngDependents(rngT As Range) As Boolean
  HasRngDependents = False
  
  On Error Resume Next
  
  Dim strT As String
  strT = rngT.Dependents.Address
  
  If Err.Number = 0 Then HasRngDependents = True: Exit Function
  Err.Clear
  
  Dim blnApplicationEnableEvents
  blnApplicationEnableEvents = Application.EnableEvents
  Application.EnableEvents = False ' <-- ÁÅÇ ÝÒÎÃÎ ÍÅ ÐÀÁÎÒÀÅÒ
  
  rngT.ShowDependents Remove:=True 'rngT.Parent.ClearArrows
  
  rngT.ShowDependents
  
  Dim rngArrow As Range
  Dim intI As Integer
  intI = 0
  Do
    intI = intI + 1
    
    Set rngArrow = rngT.NavigateArrow(False, 1, intI)
    rngT.Parent.Activate
    
'    Debug.Print err, rngArrow Is Nothing, rngArrow.Parent.Name = rngT.Parent.Name

'    If err Or rngArrow Is Nothing Or rngArrow.Parent Is rngT.Parent Then
    If Err Or rngArrow Is Nothing Or rngArrow.Parent.Name = rngT.Parent.Name Then
      GoTo CleanUp
    Else
      HasRngDependents = True
      GoTo CleanUp
    End If
  Loop Until Err 'Or intI > 100

CleanUp:
  rngT.ShowDependents Remove:=True 'rngT.Parent.ClearArrows
  
  Application.EnableEvents = blnApplicationEnableEvents
End Function
'''


custListWs = '''
Public Sub setColsListWs(ws As Worksheet)
  Dim rng As Range
  Set rng = ws.UsedRange.Find(What:="Титульный", After:=ws.UsedRange.Cells(1, 1), LookIn:=xlValues, LookAt:=xlWhole, _
    SearchOrder:=xlByColumns, SearchDirection:=xlNext)
  ws.Cells(1, rng.Column) = "wsNames"
End Sub
'''


service = '''
Public Function getNumAxe(ws As Worksheet, Optional axeColumn as Boolean = False) as Long
  If axeColumn Then
    getNumAxe = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
  Else:
    getNumAxe = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
  End if
End Function


Public Function getAxe(ws As Worksheet, i as Long, Optional axeColumn as Boolean = False) as Range
  if axeColumn Then
    Set getAxe = Intersect(ws.Columns(i), ws.UsedRange.EntireRow)
  Else:
    Set getAxe = Intersect(ws.Rows(i), ws.UsedRange.EntireColumn)
  End if
End Function


Public Function hasRngUsers(rngRng As Range)
  Dim rng As Range
  hasRngUsers = False
  For Each rng In rngRng.Cells
    If Not rng.Locked Or rng.Interior.ColorIndex = 35 Then 
      hasRngUsers = True
      Exit For
    End If
  Next rng
End Function


Public Function isDyn(rngRng as Range) as Boolean
  Dim rng As Range
  Dim strVal as String
  For each rng in getAxe(rngRng.Parent, rngRng.Row).Cells
    If rng.Locked Then
      strVal = CStr(rng.mergeArea.Cells(1, 1).Value)
      If strVal = CStr(ChrW(215)) or InStr(1, strVal, "добавить", vbTextCompare) > 0 Then 
        isDyn = True
        Exit For
      End if
    End if
  Next rng
End Function


Public Function getCol(ws as Worksheet, nameCol as String) as Long
  Dim rng As Range
  Set rng = ws.Rows(1).Find(nameCol, LookIn:=xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, _
    MatchCase:=False, SearchFormat:=False)
  If Not rng Is Nothing Then getCol = rng.Column
End Function


Function HasValidation(rngCell As Range) As Boolean
    Dim t: t = Null

    On Error Resume Next
    t = rngCell.Validation.Type
    On Error GoTo 0

    HasValidation = Not IsNull(t)
End Function
'''


checked = '''
Public Function checkLocked(ws As Worksheet)
  Dim endCol As Long, endRow As Long, i as Long
  Dim rng As Range
  Dim resArr() As Variant
  
  endRow = getNumAxe(ws)
  endCol = getNumAxe(ws, True)
  i = 1
  For Each rng In ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Cells
    If rng.MergeArea.Cells(1, 1).Address = rng.Address And rng.Locked Then
      If rng.Interior.ColorIndex = 34 or rng.Interior.ColorIndex = 36 Then
        ReDim Preserve resArr(1 To i)
        resArr(i) = rng.address(True, True, , True)
        rng.MergeArea.Locked = False
        i = i + 1
      End if
    End if
  Next rng
  checkLocked = resArr
End Function


Public Function checkUnLocked(ws As Worksheet) as Variant
  Dim endCol As Long, endRow As Long, i as Long
  Dim rng As Range
  Dim resArr() As Variant
  
  endRow = getNumAxe(ws)
  endCol = getNumAxe(ws, True)
  i = 1
  For Each rng In ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Cells
    If rng.MergeArea.Cells(1, 1).Address = rng.Address And Not rng.Locked Then
      If rng.Interior.ColorIndex <> 34 and rng.Interior.ColorIndex <> 36 Then
        ReDim Preserve resArr(1 To i)
        resArr(i) = rng.address(True, True, , True)
        rng.MergeArea.Locked = True
        i = i + 1
      End if
    End if
  Next rng
  checkUnLocked = resArr
End Function


Public Sub clearCheck(ws As Worksheet)
  Dim endRow As Long
  endRow = getNumAxe(ws)
  ws.rows(2).resize(endRow - 1).ClearContents
End Sub
'''
