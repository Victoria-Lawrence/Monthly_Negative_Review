Attribute VB_Name = "m_Reserves"
Option Explicit

'===============================================================================
' MODULE: m_Reserves
'
' PURPOSE:
'   Reviews the newest-month reserve values on:
'
'       2 - Reserves Comparison
'
'   Checks:
'       - Accounts Receivable
'       - Contractual Reserves
'       - Admin Adjust Reserves
'       - Bad Debt Reserves
'       - Charity Reserves
'
'   For every negative current/newest-month reserve:
'
'       1. Highlight the negative reserve cell.
'       2. Highlight the corresponding payor/category in column C.
'
' IMPORTANT:
'   Reserve amounts are evaluated as DOUBLE values.
'
'   This prevents Overflow errors on large Corporate balances that exceed
'   the VBA Long limit of 2,147,483,647.
'
' CALLED BY:
'   m_Main
'
' DEPENDS ON:
'   m_Files
'   m_Headers
'   m_Format
'===============================================================================


Private Const RESERVES_COMPARISON_SHEET As String = _
    "2 - Reserves Comparison"

Private Const PAYOR_COLUMN As Long = 3

Private Const MAX_CONSECUTIVE_BLANK_ROWS As Long = 2


'===============================================================================
' REVIEW RESERVES COMPARISON
'===============================================================================

Public Function ReviewReservesComparison( _
    ByVal targetWorkbook As Workbook) As Long

    Dim reservesSheet As Worksheet

    Dim newestReserveColumns As Object

    Dim reserveKey As Variant
    Dim reserveInformation As Variant

    Dim monthHeaderRow As Long
    Dim reserveColumn As Long
    Dim reserveSectionName As String

    Dim lastReviewRow As Long
    Dim rowNumber As Long

    Dim reserveCell As Range
    Dim payorCell As Range

    Dim negativeReserveCount As Long


    '---------------------------------------------------------------------------
    ' Validate workbook
    '---------------------------------------------------------------------------

    If targetWorkbook Is Nothing Then

        Err.Raise _
            vbObjectError + 2201, _
            "ReviewReservesComparison", _
            "The target workbook was not provided."

    End If


    If Not WorksheetExists( _
        RESERVES_COMPARISON_SHEET, _
        targetWorkbook) Then

        Err.Raise _
            vbObjectError + 2202, _
            "ReviewReservesComparison", _
            "The workbook '" & _
            targetWorkbook.Name & _
            "' does not contain the worksheet '" & _
            RESERVES_COMPARISON_SHEET & "'."

    End If


    Set reservesSheet = _
        targetWorkbook.Worksheets( _
            RESERVES_COMPARISON_SHEET)


    '---------------------------------------------------------------------------
    ' Ask m_Headers to locate all reserve blocks and determine
    ' the newest month for each block.
    '---------------------------------------------------------------------------

    Set newestReserveColumns = _
        FindNewestReserveColumns( _
            reservesSheet)


    If newestReserveColumns Is Nothing Then

        Err.Raise _
            vbObjectError + 2203, _
            "ReviewReservesComparison", _
            "The newest-month reserve columns could not be identified " & _
            "on '" & RESERVES_COMPARISON_SHEET & "'."

    End If


    If newestReserveColumns.Count = 0 Then

        Err.Raise _
            vbObjectError + 2204, _
            "ReviewReservesComparison", _
            "No recognized newest-month reserve columns were found " & _
            "on '" & RESERVES_COMPARISON_SHEET & "'." & _
            vbCrLf & vbCrLf & _
            "Expected sections:" & _
            vbCrLf & _
            "Accounts Receivable" & _
            vbCrLf & _
            "Contractual Reserves" & _
            vbCrLf & _
            "Admin Adjust Reserves" & _
            vbCrLf & _
            "Bad Debt Reserves" & _
            vbCrLf & _
            "Charity Reserves"

    End If


    '---------------------------------------------------------------------------
    ' Review each identified reserve block.
    '
    ' Corporate and similar files may contain multiple vertical blocks:
    '
    '       INPATIENT
    '       OUTPATIENT
    '
    ' m_Headers returns each block separately.
    '---------------------------------------------------------------------------

    For Each reserveKey In _
        newestReserveColumns.Keys


        reserveInformation = _
            newestReserveColumns.Item( _
                reserveKey)


        monthHeaderRow = _
            CLng(reserveInformation(0))


        reserveColumn = _
            CLng(reserveInformation(1))


        reserveSectionName = _
            CStr(reserveInformation(2))


        '-----------------------------------------------------------------------
        ' Find the final row belonging to this reserve block.
        '-----------------------------------------------------------------------

        lastReviewRow = _
            FindReserveBlockLastRow( _
                reservesSheet, _
                monthHeaderRow, _
                reserveColumn)


        If lastReviewRow > monthHeaderRow Then


            For rowNumber = _
                monthHeaderRow + 1 To lastReviewRow


                Set reserveCell = _
                    reservesSheet.Cells( _
                        rowNumber, _
                        reserveColumn)


                Set payorCell = _
                    reservesSheet.Cells( _
                        rowNumber, _
                        PAYOR_COLUMN)


                If ShouldReviewReserveRow( _
                    reservesSheet, _
                    rowNumber, _
                    reserveColumn) Then


                    If CellContainsNegativeReserve( _
                        reserveCell) Then


                        '-------------------------------------------------------
                        ' Highlight the negative reserve.
                        '-------------------------------------------------------

                        ApplyNegativeReserveHighlight _
                            reserveCell


                        '-------------------------------------------------------
                        ' Highlight the matching payor/category in Column C.
                        '-------------------------------------------------------

                        If Len(Trim$( _
                            GetMergedCellText( _
                                payorCell))) > 0 Then


                            ApplyNegativeReserveHighlight _
                                payorCell

                        End If


                        negativeReserveCount = _
                            negativeReserveCount + 1

                    End If

                End If

            Next rowNumber

        End If

    Next reserveKey


    '---------------------------------------------------------------------------
    ' Autofit after all reserve sections have been reviewed.
    '---------------------------------------------------------------------------

    AutoFitReservesComparison _
        reservesSheet


    ReviewReservesComparison = _
        negativeReserveCount

End Function


'===============================================================================
' FIND RESERVE BLOCK LAST ROW
'===============================================================================

Private Function FindReserveBlockLastRow( _
    ByVal targetSheet As Worksheet, _
    ByVal monthHeaderRow As Long, _
    ByVal reserveColumn As Long) As Long

    Dim sheetLastRow As Long
    Dim rowNumber As Long

    Dim blankRowCount As Long

    Dim payorText As String
    Dim reserveText As String


    sheetLastRow = _
        GetLastUsedRow(targetSheet)


    If sheetLastRow <= monthHeaderRow Then

        FindReserveBlockLastRow = _
            monthHeaderRow

        Exit Function

    End If


    For rowNumber = _
        monthHeaderRow + 1 To sheetLastRow


        '-----------------------------------------------------------------------
        ' If another month heading appears in this reserve column,
        ' another vertical section has started.
        '---------------------------------------------------------------------------

        If IsMonthHeadingCell( _
            targetSheet.Cells( _
                rowNumber, _
                reserveColumn)) Then


            FindReserveBlockLastRow = _
                rowNumber - 1

            Exit Function

        End If


        payorText = _
            Trim$( _
                GetMergedCellText( _
                    targetSheet.Cells( _
                        rowNumber, _
                        PAYOR_COLUMN)))


        reserveText = _
            Trim$( _
                GetMergedCellText( _
                    targetSheet.Cells( _
                        rowNumber, _
                        reserveColumn)))


        If Len(payorText) = 0 And _
           Len(reserveText) = 0 Then


            blankRowCount = _
                blankRowCount + 1


            If blankRowCount >= _
                MAX_CONSECUTIVE_BLANK_ROWS Then


                FindReserveBlockLastRow = _
                    rowNumber - _
                    blankRowCount

                Exit Function

            End If


        Else


            blankRowCount = 0


        End If

    Next rowNumber


    FindReserveBlockLastRow = _
        sheetLastRow

End Function


'===============================================================================
' SHOULD REVIEW RESERVE ROW
'===============================================================================

Private Function ShouldReviewReserveRow( _
    ByVal targetSheet As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal reserveColumn As Long) As Boolean

    Dim reserveCell As Range
    Dim payorCell As Range

    Dim payorText As String
    Dim underlyingValue As Variant


    If targetSheet Is Nothing Then
        Exit Function
    End If


    If rowNumber <= 0 Then
        Exit Function
    End If


    If reserveColumn <= 0 Then
        Exit Function
    End If


    Set reserveCell = _
        targetSheet.Cells( _
            rowNumber, _
            reserveColumn)


    Set payorCell = _
        targetSheet.Cells( _
            rowNumber, _
            PAYOR_COLUMN)


    underlyingValue = _
        GetUnderlyingCellValue( _
            reserveCell)


    '---------------------------------------------------------------------------
    ' Ignore Excel error values.
    '---------------------------------------------------------------------------

    If IsError(underlyingValue) Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Column C must contain a payor/category.
    '
    ' This still permits:
    '
    '       SUBTOTAL
    '       TOTAL
    '
    ' to be evaluated when they have reserve values.
    '---------------------------------------------------------------------------

    payorText = _
        Trim$( _
            GetMergedCellText( _
                payorCell))


    If Len(payorText) = 0 Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Do not treat a repeated month heading as a reserve value.
    '---------------------------------------------------------------------------

    If IsMonthHeadingCell( _
        reserveCell) Then

        Exit Function

    End If


    ShouldReviewReserveRow = True

End Function


'===============================================================================
' CELL CONTAINS NEGATIVE RESERVE
'
' IMPORTANT CORRECTION:
'
'   Reserve values are explicitly handled as DOUBLE.
'
'   VBA Long maximum:
'
'       2,147,483,647
'
'   Corporate can contain balances larger than that.
'
'   Double can safely handle the size of values appearing in these
'   AutoClose reserve workbooks.
'
' Recognizes:
'
'       - Negative numeric cells
'       - Negative formula results
'       - Negative Currency values
'       - Numbers stored as text
'       - Accounting negatives:
'
'             ($38,151)
'             (38,151)
'             -38151
'             -$38,151
'
'===============================================================================

Private Function CellContainsNegativeReserve( _
    ByVal targetCell As Range) As Boolean

    Dim sourceCell As Range

    Dim rawValue As Variant
    Dim numericValue As Double

    Dim displayedText As String
    Dim cleanedText As String

    Dim isParenthesesNegative As Boolean


    If targetCell Is Nothing Then
        Exit Function
    End If


    Set sourceCell = _
        GetTopLeftReserveCell( _
            targetCell)


    rawValue = _
        sourceCell.Value2


    '---------------------------------------------------------------------------
    ' Ignore Excel errors.
    '---------------------------------------------------------------------------

    If IsError(rawValue) Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Ignore empty cells.
    '---------------------------------------------------------------------------

    If IsEmpty(rawValue) Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' NUMERIC CELL OR FORMULA RESULT
    '
    ' CRITICAL:
    '
    ' Convert directly to DOUBLE.
    '
    ' Do NOT use:
    '
    '       CInt()
    '       CLng()
    '
    ' on reserve amounts.
    '---------------------------------------------------------------------------

    If IsNumeric(rawValue) Then


        numericValue = _
            CDbl(rawValue)


        CellContainsNegativeReserve = _
            numericValue < 0#


        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' FALLBACK:
    ' Handle values stored as text.
    '---------------------------------------------------------------------------

    displayedText = _
        Trim$( _
            CStr(sourceCell.Text))


    If Len(displayedText) = 0 Then

        displayedText = _
            Trim$( _
                CStr(rawValue))

    End If


    If Len(displayedText) = 0 Then
        Exit Function
    End If


    cleanedText = _
        displayedText


    '---------------------------------------------------------------------------
    ' Remove formatting characters.
    '---------------------------------------------------------------------------

    cleanedText = _
        Replace( _
            cleanedText, _
            ChrW(160), _
            vbNullString)


    cleanedText = _
        Replace( _
            cleanedText, _
            "$", _
            vbNullString)


    cleanedText = _
        Replace( _
            cleanedText, _
            ",", _
            vbNullString)


    cleanedText = _
        Replace( _
            cleanedText, _
            " ", _
            vbNullString)


    '---------------------------------------------------------------------------
    ' Handle accounting-style parentheses.
    '
    ' Example:
    '
    '       ($3,327,937)
    '
    ' becomes:
    '
    '       -3327937
    '---------------------------------------------------------------------------

    If Len(cleanedText) >= 2 Then


        If Left$( _
            cleanedText, _
            1) = "(" And _
           Right$( _
            cleanedText, _
            1) = ")" Then


            isParenthesesNegative = True


            cleanedText = _
                Mid$( _
                    cleanedText, _
                    2, _
                    Len(cleanedText) - 2)


        End If

    End If


    '---------------------------------------------------------------------------
    ' Remove currency symbol again in case it appeared inside
    ' accounting parentheses.
    '---------------------------------------------------------------------------

    cleanedText = _
        Replace( _
            cleanedText, _
            "$", _
            vbNullString)


    If isParenthesesNegative Then

        cleanedText = _
            "-" & _
            cleanedText

    End If


    '---------------------------------------------------------------------------
    ' Convert text to DOUBLE rather than Long.
    '---------------------------------------------------------------------------

    If IsNumeric(cleanedText) Then


        numericValue = _
            CDbl(cleanedText)


        CellContainsNegativeReserve = _
            numericValue < 0#


    End If

End Function


'===============================================================================
' GET TOP-LEFT RESERVE CELL
'
' Handles merged cells safely.
'===============================================================================

Private Function GetTopLeftReserveCell( _
    ByVal targetCell As Range) As Range


    If targetCell.MergeCells Then


        Set GetTopLeftReserveCell = _
            targetCell.MergeArea.Cells( _
                1, _
                1)


    Else


        Set GetTopLeftReserveCell = _
            targetCell


    End If

End Function


'===============================================================================
' GET UNDERLYING CELL VALUE
'
' IMPORTANT:
'
' Returns a Variant.
'
' We intentionally do NOT convert the value to Long or Integer here.
' Large Corporate amounts must remain capable of exceeding 2.147 billion.
'===============================================================================

Private Function GetUnderlyingCellValue( _
    ByVal targetCell As Range) As Variant

    Dim sourceCell As Range


    If targetCell Is Nothing Then


        GetUnderlyingCellValue = Empty

        Exit Function

    End If


    Set sourceCell = _
        GetTopLeftReserveCell( _
            targetCell)


    GetUnderlyingCellValue = _
        sourceCell.Value2

End Function


'===============================================================================
' GET LAST USED ROW
'
' Row numbers can safely remain Long values.
'
' We are only avoiding Long for financial RESERVE AMOUNTS.
'===============================================================================

Private Function GetLastUsedRow( _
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
            SearchOrder:=xlByRows, _
            SearchDirection:=xlPrevious, _
            MatchCase:=False)


    On Error GoTo 0


    If Not lastCell Is Nothing Then


        GetLastUsedRow = _
            lastCell.Row


    End If

End Function

