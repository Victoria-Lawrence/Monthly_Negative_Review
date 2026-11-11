Attribute VB_Name = "m_Format"
Option Explicit

'===============================================================================
' MODULE: m_Format
'
' PURPOSE:
'   Handles formatting and final workbook positioning for the
'   AutoClose Negative Reserve Review.
'
' RESPONSIBILITIES:
'
'   - Highlight negative newest-month reserve cells
'   - Highlight the corresponding payor/category in column C
'   - Autofit columns on "2 - Reserves Comparison"
'   - Return each reviewed workbook to "1 - Executive Summary"
'   - Leave each workbook OPEN for manual review
'
' CALLED BY:
'   m_Main
'   m_Reserves
'
' PUBLIC PROCEDURES:
'
'   ApplyNegativeReserveHighlight
'   AutoFitReservesComparison
'   PrepareWorkbookForReview
'
' IMPORTANT:
'   This module does NOT save or close reviewed workbooks.
'===============================================================================


Private Const EXECUTIVE_SUMMARY_SHEET As String = _
    "1 - Executive Summary"

Private Const RESERVES_COMPARISON_SHEET As String = _
    "2 - Reserves Comparison"
    
Private Const FACILITY_NAME_CELL As String = "C2"


'===============================================================================
' APPLY NEGATIVE RESERVE HIGHLIGHT
'
' Called by:
'   m_Reserves
'
' Applies the same highlighting to:
'
'   1. The negative reserve cell
'   2. The corresponding payor/category cell in column C
'
' Current formatting:
'
'   Light red fill
'   Dark red font
'   Bold font
'
' If the supplied cell is part of a merged range, the entire merged
' range is highlighted.
'
' This is intentionally centralized here so that if we decide later
' that we want yellow, orange, a border, etc., we change it in one place.
'===============================================================================

Public Sub ApplyNegativeReserveHighlight( _
    ByVal targetCell As Range)

    Dim highlightRange As Range


    If targetCell Is Nothing Then
        Exit Sub
    End If


    '---------------------------------------------------------------------------
    ' If the target cell is merged, format the entire merged area.
    '---------------------------------------------------------------------------

    If targetCell.MergeCells Then

        Set highlightRange = _
            targetCell.MergeArea

    Else

        Set highlightRange = _
            targetCell

    End If


    '---------------------------------------------------------------------------
    ' Apply negative-reserve formatting.
    '
    ' These colors closely resemble Excel's standard
    ' "Light Red Fill with Dark Red Text" formatting.
    '---------------------------------------------------------------------------

    With highlightRange

        .Interior.Pattern = xlSolid

        .Interior.Color = _
            RGB(255, 199, 206)


        .Font.Color = _
            RGB(156, 0, 6)

        .Font.Bold = True

    End With

End Sub


'===============================================================================
' AUTOFIT RESERVES COMPARISON
'
' Called by:
'   m_Reserves
'
' Autofits the columns containing data on:
'
'       2 - Reserves Comparison
'
' IMPORTANT:
'   Excel cannot AutoFit an individual merged cell in the same way as a
'   standard cell. This routine autofits the used worksheet columns while
'   safely ignoring any AutoFit error caused by merged ranges.
'===============================================================================

Public Sub AutoFitReservesComparison( _
    ByVal targetSheet As Worksheet)

    Dim lastUsedColumn As Long
    Dim columnNumber As Long


    If targetSheet Is Nothing Then
        Exit Sub
    End If


    lastUsedColumn = _
        GetFormatLastUsedColumn(targetSheet)


    If lastUsedColumn = 0 Then
        Exit Sub
    End If


    '---------------------------------------------------------------------------
    ' Autofit one column at a time.
    '
    ' This is safer than relying on UsedRange.Columns.AutoFit when the
    ' worksheet contains merged heading cells.
    '---------------------------------------------------------------------------

    For columnNumber = 1 To lastUsedColumn

        On Error Resume Next

        targetSheet.Columns( _
            columnNumber).AutoFit

        Err.Clear

        On Error GoTo 0

    Next columnNumber

End Sub


'===============================================================================
' PREPARE WORKBOOK FOR REVIEW
'
' Called by:
'   m_Main
'
' Once a workbook has been reviewed:
'
'   - Activate the workbook
'   - Activate "1 - Executive Summary"
'   - Select A1
'
' The workbook is deliberately:
'
'   - LEFT OPEN
'   - NOT SAVED
'
' This lets the user inspect the highlighted reserve issues and decide
' whether the changes should be saved.
'===============================================================================

Public Sub PrepareWorkbookForReview( _
    ByVal targetWorkbook As Workbook)

    Dim executiveSheet As Worksheet


    If targetWorkbook Is Nothing Then
        Exit Sub
    End If


    '---------------------------------------------------------------------------
    ' Bring the reviewed workbook forward.
    '---------------------------------------------------------------------------

    targetWorkbook.Activate


    '---------------------------------------------------------------------------
    ' Find Executive Summary.
    '
    ' WorksheetExists lives in m_Files.
    '---------------------------------------------------------------------------

    If WorksheetExists( _
        EXECUTIVE_SUMMARY_SHEET, _
        targetWorkbook) Then


        Set executiveSheet = _
            targetWorkbook.Worksheets( _
                EXECUTIVE_SUMMARY_SHEET)


        executiveSheet.Activate


        '-----------------------------------------------------------------------
        ' Position the worksheet at A1.
        '
        ' Selecting A1 gives each workbook a consistent starting point
        ' when the review process is complete.
        '-----------------------------------------------------------------------

        On Error Resume Next

        executiveSheet.Range("A1").Select

        On Error GoTo 0

    End If


    '---------------------------------------------------------------------------
    ' IMPORTANT:
    '
    ' There is intentionally NO:
    '
    '       targetWorkbook.Save
    '
    ' and NO:
    '
    '       targetWorkbook.Close
    '
    ' The workbook must remain open for manual review.
    '---------------------------------------------------------------------------

End Sub


'===============================================================================
' GET FORMAT LAST USED COLUMN
'
' Finds the final used column on the worksheet.
'
' Used by:
'   AutoFitReservesComparison
'===============================================================================

Private Function GetFormatLastUsedColumn( _
    ByVal targetSheet As Worksheet) As Long

    Dim lastCell As Range


    If targetSheet Is Nothing Then
        Exit Function
    End If


    On Error Resume Next


    Set lastCell = _
        targetSheet.Cells.Find( _
            What:="*", _
            After:=targetSheet.Cells(1, 1), _
            LookAt:=xlPart, _
            LookIn:=xlFormulas, _
            SearchOrder:=xlByColumns, _
            SearchDirection:=xlPrevious, _
            MatchCase:=False)


    On Error GoTo 0


    If Not lastCell Is Nothing Then

        GetFormatLastUsedColumn = _
            lastCell.Column

    End If

End Function

'===============================================================================
' UPDATE FACILITY NAME
'
' Updates the merged facility-name cell on:
'
'       2 - Reserves Comparison
'
' The facility name comes from the workbook filename.
'
' Examples:
'
'   THHBP Autoclose 2026_10.xlsx
'       -> THHBP
'
'   HTPN WOM by FC Autoclose 2026_10.xlsx
'       -> HTPN WOM by FC
'
'   AUS_AUTOCLOSE.xlsx
'       -> AUS
'
' If C2 is merged, Excel requires the value to be written to
' the upper-left cell of the merged area.
'===============================================================================

Public Sub UpdateFacilityName( _
    ByVal targetWorkbook As Workbook)

    Dim reservesSheet As Worksheet
    Dim targetCell As Range
    Dim facilityName As String

    If targetWorkbook Is Nothing Then
        Exit Sub
    End If

    If Not WorksheetExists( _
        RESERVES_COMPARISON_SHEET, _
        targetWorkbook) Then

        Exit Sub

    End If

    facilityName = _
        GetFacilityNameFromAutoCloseFile( _
            targetWorkbook)

    If Len(facilityName) = 0 Then
        Exit Sub
    End If

    Set reservesSheet = _
        targetWorkbook.Worksheets( _
            RESERVES_COMPARISON_SHEET)

    Set targetCell = _
        reservesSheet.Range(FACILITY_NAME_CELL)

    If targetCell.MergeCells Then

        targetCell.MergeArea.Cells(1, 1).Value = _
            facilityName

    Else

        targetCell.Value = facilityName

    End If

End Sub

