Attribute VB_Name = "m_Headers"
Option Explicit

'===============================================================================
' MODULE: m_Headers
'
' PURPOSE:
'   Identifies reserve-section headings and newest-month columns on:
'
'       2 - Reserves Comparison
'
' RESPONSIBILITIES:
'
'   - Recognize the five reserve sections:
'         Accounts Receivable
'         Contractual Reserves
'         Admin Adjust Reserves
'         Bad Debt Reserves
'         Charity Reserves
'
'   - Handle merged reserve-section headings
'   - Handle merged month headings
'   - Recognize month headings stored as:
'         Actual Excel dates
'         Oct-2026
'         Oct 2026
'         October-2026
'         October 2026
'         10-2026
'         10/2026
'
'   - Compare month headings as actual dates
'   - Correctly handle year changes:
'         Jan-2027 is newer than Dec-2026
'
' PUBLIC FUNCTIONS:
'
'   FindNewestReserveColumns
'   GetMergedCellText
'   IsMonthHeadingCell
'
' CALLED BY:
'   m_Reserves
'===============================================================================


'Number of rows above a month heading that will be searched
'for the corresponding reserve-section heading.
Private Const SECTION_HEADER_LOOKBACK As Long = 6


'===============================================================================
' FIND NEWEST RESERVE COLUMNS
'
' Returns a late-bound Scripting.Dictionary.
'
' One dictionary item is returned for each detected reserve block.
'
' Each dictionary item contains an array:
'
'   Item(0) = Row containing the newest month heading
'   Item(1) = Column containing the newest-month reserve values
'   Item(2) = Standardized reserve-section name
'
' Example:
'
'   reserveInformation(0) = 12
'   reserveInformation(1) = 7
'   reserveInformation(2) = "CONTRACTUAL RESERVES"
'
' The dictionary supports reserve sections that are repeated lower on the
' worksheet because the key includes the section heading's location.
'===============================================================================

Public Function FindNewestReserveColumns( _
    ByVal targetSheet As Worksheet) As Object

    Dim results As Object
    Dim candidates As Object

    Dim lastUsedRow As Long
    Dim lastUsedColumn As Long

    Dim rowNumber As Long
    Dim columnNumber As Long

    Dim headingCell As Range

    Dim monthDate As Date
    Dim monthColumn As Long

    Dim sectionName As String
    Dim sectionHeaderRow As Long
    Dim sectionFirstColumn As Long
    Dim sectionLastColumn As Long

    Dim sectionKey As String
    Dim candidateData As Variant

    Dim existingMonthDate As Date
    Dim existingMonthColumn As Long

    Dim key As Variant


    Set results = _
        CreateObject("Scripting.Dictionary")

    results.CompareMode = vbTextCompare


    Set candidates = _
        CreateObject("Scripting.Dictionary")

    candidates.CompareMode = vbTextCompare


    If targetSheet Is Nothing Then

        Set FindNewestReserveColumns = results
        Exit Function

    End If


    lastUsedRow = _
        GetHeaderLastUsedRow(targetSheet)

    lastUsedColumn = _
        GetHeaderLastUsedColumn(targetSheet)


    If lastUsedRow = 0 Or lastUsedColumn = 0 Then

        Set FindNewestReserveColumns = results
        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Examine each unique cell or merged area.
    '
    ' For merged cells, only the upper-left cell is evaluated. This prevents
    ' the same merged heading from being processed multiple times.
    '---------------------------------------------------------------------------

    For rowNumber = 1 To lastUsedRow

        For columnNumber = 1 To lastUsedColumn

            Set headingCell = _
                targetSheet.Cells( _
                    rowNumber, _
                    columnNumber)


            If IsTopLeftOfCellOrMergeArea( _
                headingCell) Then


                If TryGetMonthHeadingDate( _
                    headingCell, _
                    monthDate) Then


                    '-----------------------------------------------------------
                    ' Look above the month heading for one of the five
                    ' recognized reserve-section headings.
                    '-----------------------------------------------------------

                    sectionName = vbNullString
                    sectionHeaderRow = 0
                    sectionFirstColumn = 0
                    sectionLastColumn = 0


                    If FindReserveSectionAboveMonth( _
                        targetSheet, _
                        rowNumber, _
                        columnNumber, _
                        sectionName, _
                        sectionHeaderRow, _
                        sectionFirstColumn, _
                        sectionLastColumn) Then


                        '-------------------------------------------------------
                        ' Confirm the month heading belongs horizontally to the
                        ' detected reserve-section header.
                        '-------------------------------------------------------

                        monthColumn = _
                            GetMonthValueColumn(headingCell)


                        If monthColumn >= sectionFirstColumn And _
                           monthColumn <= sectionLastColumn Then


                            '---------------------------------------------------
                            ' The key identifies one specific reserve block.
                            '
                            ' Including the reserve header's row and first
                            ' column allows the same section name to appear
                            ' elsewhere on the worksheet without being combined.
                            '---------------------------------------------------

                            sectionKey = _
                                CStr(sectionHeaderRow) & "|" & _
                                CStr(sectionFirstColumn) & "|" & _
                                sectionName


                            If Not candidates.Exists( _
                                sectionKey) Then


                                candidateData = Array( _
                                    CDbl(monthDate), _
                                    CLng(rowNumber), _
                                    CLng(monthColumn), _
                                    CStr(sectionName))


                                candidates.Add _
                                    sectionKey, _
                                    candidateData


                            Else


                                candidateData = _
                                    candidates.Item(sectionKey)


                                existingMonthDate = _
                                    CDate(candidateData(0))


                                existingMonthColumn = _
                                    CLng(candidateData(2))


                                '-----------------------------------------------
                                ' Retain the newest month.
                                '-----------------------------------------------

                                If monthDate > existingMonthDate Then


                                    candidateData = Array( _
                                        CDbl(monthDate), _
                                        CLng(rowNumber), _
                                        CLng(monthColumn), _
                                        CStr(sectionName))


                                    candidates.Item(sectionKey) = _
                                        candidateData


                                ElseIf monthDate = existingMonthDate Then


                                    '-------------------------------------------
                                    ' If the exact same month appears more than
                                    ' once in the same reserve block, retain the
                                    ' leftmost occurrence.
                                    '-------------------------------------------

                                    If monthColumn < _
                                        existingMonthColumn Then


                                        candidateData = Array( _
                                            CDbl(monthDate), _
                                            CLng(rowNumber), _
                                            CLng(monthColumn), _
                                            CStr(sectionName))


                                        candidates.Item(sectionKey) = _
                                            candidateData

                                    End If

                                End If

                            End If

                        End If

                    End If

                End If

            End If

        Next columnNumber

    Next rowNumber


    '---------------------------------------------------------------------------
    ' Convert the internal candidate data into the structure expected by
    ' m_Reserves.
    '
    ' Returned item:
    '
    '   Item(0) = Month heading row
    '   Item(1) = Newest-month data column
    '   Item(2) = Reserve-section name
    '---------------------------------------------------------------------------

    For Each key In candidates.Keys

        candidateData = _
            candidates.Item(key)


        results.Add _
            CStr(key), _
            Array( _
                CLng(candidateData(1)), _
                CLng(candidateData(2)), _
                CStr(candidateData(3)))

    Next key


    Set FindNewestReserveColumns = results

End Function


'===============================================================================
' FIND RESERVE SECTION ABOVE MONTH
'
' Starting immediately above a month heading, this function searches upward
' for a recognized reserve-section heading.
'
' The function returns:
'
'   sectionName
'   sectionHeaderRow
'   sectionFirstColumn
'   sectionLastColumn
'
' Merged reserve headings are supported.
'
' Example:
'
'       CONTRACTUAL RESERVES
'       Oct-2026    Sep-2026    Increase/(Decrease)
'
' If CONTRACTUAL RESERVES is merged across three columns, the function returns
' the first and last columns of that merged area.
'===============================================================================

Private Function FindReserveSectionAboveMonth( _
    ByVal targetSheet As Worksheet, _
    ByVal monthHeaderRow As Long, _
    ByVal monthHeaderColumn As Long, _
    ByRef sectionName As String, _
    ByRef sectionHeaderRow As Long, _
    ByRef sectionFirstColumn As Long, _
    ByRef sectionLastColumn As Long) As Boolean

    Dim firstSearchRow As Long
    Dim searchRow As Long

    Dim searchCell As Range
    Dim sourceCell As Range

    Dim headingText As String
    Dim recognizedName As String


    If targetSheet Is Nothing Then
        Exit Function
    End If


    firstSearchRow = _
        monthHeaderRow - SECTION_HEADER_LOOKBACK


    If firstSearchRow < 1 Then
        firstSearchRow = 1
    End If


    For searchRow = _
        monthHeaderRow - 1 To firstSearchRow Step -1


        Set searchCell = _
            targetSheet.Cells( _
                searchRow, _
                monthHeaderColumn)


        headingText = _
            GetMergedCellText(searchCell)


        recognizedName = _
            GetRecognizedReserveSectionName( _
                headingText)


        If Len(recognizedName) > 0 Then


            Set sourceCell = _
                GetHeaderTopLeftCell(searchCell)


            sectionName = recognizedName


            If searchCell.MergeCells Then

                sectionHeaderRow = _
                    searchCell.MergeArea.Row

                sectionFirstColumn = _
                    searchCell.MergeArea.Column

                sectionLastColumn = _
                    searchCell.MergeArea.Column + _
                    searchCell.MergeArea.Columns.Count - 1

            Else

                sectionHeaderRow = _
                    sourceCell.Row

                sectionFirstColumn = _
                    sourceCell.Column

                sectionLastColumn = _
                    DetermineUnmergedSectionLastColumn( _
                        targetSheet, _
                        sourceCell.Row, _
                        sourceCell.Column)

            End If


            FindReserveSectionAboveMonth = True
            Exit Function

        End If

    Next searchRow

End Function


'===============================================================================
' DETERMINE UNMERGED SECTION LAST COLUMN
'
' Most reserve-section headings appear to be merged across the three related
' columns:
'
'   Current month
'   Previous month
'   Increase/(Decrease)
'
' This fallback supports a section heading that is not merged.
'
' For an unmerged heading, the reserve section is treated as beginning in the
' heading column and extending across three columns.
'===============================================================================

Private Function DetermineUnmergedSectionLastColumn( _
    ByVal targetSheet As Worksheet, _
    ByVal headerRow As Long, _
    ByVal firstColumn As Long) As Long

    Dim lastUsedColumn As Long
    Dim proposedLastColumn As Long


    lastUsedColumn = _
        GetHeaderLastUsedColumn(targetSheet)


    proposedLastColumn = _
        firstColumn + 2


    If proposedLastColumn > lastUsedColumn Then

        proposedLastColumn = _
            lastUsedColumn

    End If


    DetermineUnmergedSectionLastColumn = _
        proposedLastColumn

End Function


'===============================================================================
' GET RECOGNIZED RESERVE SECTION NAME
'
' Converts variations of reserve headings into one standard name.
'
' Returns one of:
'
'   ACCOUNTS RECEIVABLE
'   CONTRACTUAL RESERVES
'   ADMIN ADJUST RESERVES
'   BAD DEBT RESERVES
'   CHARITY RESERVES
'
' Returns a blank string when the heading is not recognized.
'===============================================================================

Private Function GetRecognizedReserveSectionName( _
    ByVal headingText As String) As String

    Dim normalizedText As String


    normalizedText = _
        NormalizeHeaderText(headingText)


    If Len(normalizedText) = 0 Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Accounts Receivable
    '---------------------------------------------------------------------------

    If InStr( _
        1, _
        normalizedText, _
        "accounts receivable", _
        vbTextCompare) > 0 Then

        GetRecognizedReserveSectionName = _
            "ACCOUNTS RECEIVABLE"

        Exit Function

    End If


    If normalizedText = "account receivable" Or _
       normalizedText = "ar reserve" Or _
       normalizedText = "ar reserves" Then

        GetRecognizedReserveSectionName = _
            "ACCOUNTS RECEIVABLE"

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Contractual Reserves
    '---------------------------------------------------------------------------

    If InStr( _
        1, _
        normalizedText, _
        "contractual", _
        vbTextCompare) > 0 And _
       InStr( _
        1, _
        normalizedText, _
        "reserve", _
        vbTextCompare) > 0 Then

        GetRecognizedReserveSectionName = _
            "CONTRACTUAL RESERVES"

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Admin Adjust Reserves
    '
    ' Supports headings such as:
    '
    '   Admin Adjust Reserves
    '   Administrative Adjustment Reserves
    '   Admin Adjustment Reserve
    '---------------------------------------------------------------------------

    If (InStr( _
            1, _
            normalizedText, _
            "admin", _
            vbTextCompare) > 0 Or _
        InStr( _
            1, _
            normalizedText, _
            "administrative", _
            vbTextCompare) > 0) And _
       InStr( _
            1, _
            normalizedText, _
            "adjust", _
            vbTextCompare) > 0 And _
       InStr( _
            1, _
            normalizedText, _
            "reserve", _
            vbTextCompare) > 0 Then

        GetRecognizedReserveSectionName = _
            "ADMIN ADJUST RESERVES"

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Bad Debt Reserves
    '---------------------------------------------------------------------------

    If InStr( _
        1, _
        normalizedText, _
        "bad debt", _
        vbTextCompare) > 0 And _
       InStr( _
        1, _
        normalizedText, _
        "reserve", _
        vbTextCompare) > 0 Then

        GetRecognizedReserveSectionName = _
            "BAD DEBT RESERVES"

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Charity Reserves
    '---------------------------------------------------------------------------

    If InStr( _
        1, _
        normalizedText, _
        "charity", _
        vbTextCompare) > 0 And _
       InStr( _
        1, _
        normalizedText, _
        "reserve", _
        vbTextCompare) > 0 Then

        GetRecognizedReserveSectionName = _
            "CHARITY RESERVES"

        Exit Function

    End If

End Function


'===============================================================================
' IS MONTH HEADING CELL
'
' Called by:
'   m_Reserves
'
' Returns True when the cell contains a recognized month and year heading.
'
' Merged cells are supported.
'===============================================================================

Public Function IsMonthHeadingCell( _
    ByVal targetCell As Range) As Boolean

    Dim monthDate As Date


    If targetCell Is Nothing Then
        Exit Function
    End If


    IsMonthHeadingCell = _
        TryGetMonthHeadingDate( _
            targetCell, _
            monthDate)

End Function


'===============================================================================
' TRY GET MONTH HEADING DATE
'
' Converts a month heading into the first day of that month.
'
' IMPORTANT:
'   The worksheet is scanned cell by cell for month headings.
'
'   Large Corporate reserve balances must NOT be passed directly to IsDate,
'   because values outside the valid VBA date range can cause:
'
'       Error 6: Overflow
'
'   This version:
'
'       1. Tries displayed month text first.
'       2. Tries underlying text only when it is a reasonable length.
'       3. Calls IsDate only for numeric Excel serials within the valid
'          date range.
'       4. Uses error protection around all date evaluation.
'===============================================================================

Private Function TryGetMonthHeadingDate( _
    ByVal targetCell As Range, _
    ByRef monthDate As Date) As Boolean

    Dim sourceCell As Range
    Dim underlyingValue As Variant

    Dim displayedText As String
    Dim rawText As String

    Dim parsedDate As Date
    Dim numericDateSerial As Double

    If targetCell Is Nothing Then
        Exit Function
    End If

    Set sourceCell = _
        GetHeaderTopLeftCell(targetCell)

    underlyingValue = _
        sourceCell.Value2

    If IsError(underlyingValue) Or _
       IsEmpty(underlyingValue) Then

        Exit Function

    End If

    displayedText = _
        Trim$(CStr(sourceCell.Text))

    '---------------------------------------------------------------------------
    ' First try the displayed text.
    '
    ' This handles:
    '
    '   Oct-2026
    '   Oct 2026
    '   10/2026
    '   Jan-2027
    '---------------------------------------------------------------------------

    If TryParseMonthHeadingText( _
        displayedText, _
        parsedDate) Then

        monthDate = parsedDate

        TryGetMonthHeadingDate = True
        Exit Function

    End If

    '---------------------------------------------------------------------------
    ' If the underlying value is text, try parsing it directly.
    '
    ' Do not convert every large numeric reserve amount into date text.
    '---------------------------------------------------------------------------

    If VarType(underlyingValue) = vbString Then

        rawText = _
            Trim$(CStr(underlyingValue))

        If Len(rawText) <= 30 Then

            If TryParseMonthHeadingText( _
                rawText, _
                parsedDate) Then

                monthDate = parsedDate

                TryGetMonthHeadingDate = True
                Exit Function

            End If

        End If

    End If

    '---------------------------------------------------------------------------
    ' Handle a month heading stored as an actual Excel date serial.
    '
    ' Valid Excel date serials are limited here to:
    '
    '       1 through 2,958,465
    '
    ' This prevents Corporate reserve balances such as:
    '
    '       2,847,596,371
    '
    ' from being passed to IsDate and causing Error 6: Overflow.
    '---------------------------------------------------------------------------

    If IsNumeric(underlyingValue) Then

        On Error Resume Next

        numericDateSerial = _
            CDbl(underlyingValue)

        If Err.Number <> 0 Then

            Err.Clear
            On Error GoTo 0

            Exit Function

        End If

        On Error GoTo 0

        If numericDateSerial >= 1# And _
           numericDateSerial <= 2958465# Then

            If DisplayFormatLooksLikeMonthYear( _
                sourceCell.numberFormat) Then

                On Error Resume Next

                parsedDate = _
                    CDate(numericDateSerial)

                If Err.Number = 0 Then

                    monthDate = _
                        DateSerial( _
                            Year(parsedDate), _
                            Month(parsedDate), _
                            1)

                    TryGetMonthHeadingDate = True

                Else

                    Err.Clear

                End If

                On Error GoTo 0

                If TryGetMonthHeadingDate Then
                    Exit Function
                End If

            End If

        End If

    End If

End Function


'===============================================================================
' TRY PARSE MONTH HEADING TEXT
'
' Recognized examples:
'
'   Oct-2026
'   Oct 2026
'   October-2026
'   October 2026
'   10-2026
'   10/2026
'   2026-10
'   2026/10
'
' The returned date is always the first day of the month.
'===============================================================================

Private Function TryParseMonthHeadingText( _
    ByVal headingText As String, _
    ByRef monthDate As Date) As Boolean

    Dim cleanedText As String
    Dim textParts() As String

    Dim firstPart As String
    Dim secondPart As String

    Dim monthNumber As Long
    Dim yearNumber As Long


    cleanedText = _
        Trim$(headingText)


    If Len(cleanedText) = 0 Then
        Exit Function
    End If


    'Remove nonbreaking spaces.

    cleanedText = _
        Replace( _
            cleanedText, _
            ChrW(160), _
            " ")


    'Standardize separators.

    cleanedText = _
        Replace(cleanedText, "/", "-")

    cleanedText = _
        Replace(cleanedText, "\", "-")

    cleanedText = _
        Replace(cleanedText, ".", "-")

    cleanedText = _
        Replace(cleanedText, "_", "-")

    cleanedText = _
        Replace(cleanedText, " ", "-")


    Do While InStr( _
        1, _
        cleanedText, _
        "--", _
        vbBinaryCompare) > 0

        cleanedText = _
            Replace(cleanedText, "--", "-")

    Loop


    If Left$(cleanedText, 1) = "-" Then

        cleanedText = _
            Mid$(cleanedText, 2)

    End If


    If Right$(cleanedText, 1) = "-" Then

        cleanedText = _
            Left$( _
                cleanedText, _
                Len(cleanedText) - 1)

    End If


    textParts = _
        Split(cleanedText, "-")


    If UBound(textParts) <> 1 Then
        Exit Function
    End If


    firstPart = _
        Trim$(textParts(0))

    secondPart = _
        Trim$(textParts(1))


    '---------------------------------------------------------------------------
    ' Format:
    '
    '   Month-Year
    '
    ' Examples:
    '
    '   Oct-2026
    '   October-2026
    '   10-2026
    '---------------------------------------------------------------------------

    monthNumber = _
        GetMonthNumber(firstPart)


    If monthNumber > 0 And _
       IsFourDigitYear(secondPart) Then

        yearNumber = _
            CLng(secondPart)


        monthDate = _
            DateSerial( _
                yearNumber, _
                monthNumber, _
                1)


        TryParseMonthHeadingText = True
        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Format:
    '
    '   Year-Month
    '
    ' Examples:
    '
    '   2026-10
    '   2026-Oct
    '---------------------------------------------------------------------------

    If IsFourDigitYear(firstPart) Then

        monthNumber = _
            GetMonthNumber(secondPart)


        If monthNumber > 0 Then

            yearNumber = _
                CLng(firstPart)


            monthDate = _
                DateSerial( _
                    yearNumber, _
                    monthNumber, _
                    1)


            TryParseMonthHeadingText = True
            Exit Function

        End If

    End If

End Function


'===============================================================================
' GET MONTH NUMBER
'
' Supports:
'
'   Jan
'   January
'   1
'   01
'
' through:
'
'   Dec
'   December
'   12
'===============================================================================

Private Function GetMonthNumber( _
    ByVal monthText As String) As Long

    Dim normalizedMonth As String
    Dim numericMonth As Long


    normalizedMonth = _
        LCase$(Trim$(monthText))


    If Len(normalizedMonth) = 0 Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Numeric month.
    '---------------------------------------------------------------------------

    If IsNumeric(normalizedMonth) Then

        numericMonth = _
            CLng(normalizedMonth)


        If numericMonth >= 1 And _
           numericMonth <= 12 Then

            GetMonthNumber = _
                numericMonth

        End If


        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Text month.
    '---------------------------------------------------------------------------

    If Len(normalizedMonth) >= 3 Then

        normalizedMonth = _
            Left$(normalizedMonth, 3)

    End If


    Select Case normalizedMonth

        Case "jan"
            GetMonthNumber = 1

        Case "feb"
            GetMonthNumber = 2

        Case "mar"
            GetMonthNumber = 3

        Case "apr"
            GetMonthNumber = 4

        Case "may"
            GetMonthNumber = 5

        Case "jun"
            GetMonthNumber = 6

        Case "jul"
            GetMonthNumber = 7

        Case "aug"
            GetMonthNumber = 8

        Case "sep"
            GetMonthNumber = 9

        Case "oct"
            GetMonthNumber = 10

        Case "nov"
            GetMonthNumber = 11

        Case "dec"
            GetMonthNumber = 12

    End Select

End Function


'===============================================================================
' IS FOUR-DIGIT YEAR
'
' Limits recognized years to 1900 through 2200.
'
' This reduces the chance that an ordinary reserve value is interpreted
' as a year.
'===============================================================================

Private Function IsFourDigitYear( _
    ByVal yearText As String) As Boolean

    Dim yearNumber As Long


    yearText = _
        Trim$(yearText)


    If Len(yearText) <> 4 Then
        Exit Function
    End If


    If Not IsNumeric(yearText) Then
        Exit Function
    End If


    yearNumber = _
        CLng(yearText)


    IsFourDigitYear = _
        yearNumber >= 1900 And _
        yearNumber <= 2200

End Function


'===============================================================================
' DISPLAY FORMAT LOOKS LIKE MONTH/YEAR
'
' Used when the cell contains an actual Excel date.
'
' Examples of accepted number formats:
'
'   mmm-yyyy
'   mmmm yyyy
'   mm/yyyy
'   m/yyyy
'===============================================================================

Private Function DisplayFormatLooksLikeMonthYear( _
    ByVal numberFormat As String) As Boolean

    Dim normalizedFormat As String


    normalizedFormat = _
        LCase$(numberFormat)


    normalizedFormat = _
        Replace( _
            normalizedFormat, _
            """", _
            vbNullString)


    If InStr( _
        1, _
        normalizedFormat, _
        "m", _
        vbTextCompare) = 0 Then

        Exit Function

    End If


    If InStr( _
        1, _
        normalizedFormat, _
        "y", _
        vbTextCompare) = 0 Then

        Exit Function

    End If


    DisplayFormatLooksLikeMonthYear = True

End Function


'===============================================================================
' GET MONTH VALUE COLUMN
'
' For a normal month-heading cell:
'   Returns the cell's column.
'
' For a merged month-heading cell:
'   Returns the leftmost column of the merged area.
'
' The reserve values are expected underneath this returned column.
'===============================================================================

Private Function GetMonthValueColumn( _
    ByVal targetCell As Range) As Long

    If targetCell.MergeCells Then

        GetMonthValueColumn = _
            targetCell.MergeArea.Column

    Else

        GetMonthValueColumn = _
            targetCell.Column

    End If

End Function


'===============================================================================
' GET MERGED CELL TEXT
'
' Called by:
'   m_Reserves
'   m_Headers
'
' If the supplied cell is part of a merged range, this function reads the
' upper-left cell of that merged area, because that is where Excel stores
' the merged range's value.
'===============================================================================

Public Function GetMergedCellText( _
    ByVal targetCell As Range) As String

    Dim sourceCell As Range
    Dim cellValue As Variant
    Dim displayedText As String


    If targetCell Is Nothing Then
        Exit Function
    End If


    Set sourceCell = _
        GetHeaderTopLeftCell(targetCell)


    cellValue = _
        sourceCell.Value


    If IsError(cellValue) Or _
       IsEmpty(cellValue) Then

        Exit Function

    End If


    displayedText = _
        Trim$(CStr(sourceCell.Text))


    If Len(displayedText) > 0 Then

        GetMergedCellText = _
            displayedText

    Else

        GetMergedCellText = _
            Trim$(CStr(cellValue))

    End If

End Function


'===============================================================================
' GET HEADER TOP-LEFT CELL
'
' Returns:
'
'   - The original cell when it is not merged
'   - The upper-left cell when it is part of a merged range
'===============================================================================

Private Function GetHeaderTopLeftCell( _
    ByVal targetCell As Range) As Range

    If targetCell.MergeCells Then

        Set GetHeaderTopLeftCell = _
            targetCell.MergeArea.Cells(1, 1)

    Else

        Set GetHeaderTopLeftCell = _
            targetCell

    End If

End Function


'===============================================================================
' IS TOP-LEFT OF CELL OR MERGE AREA
'
' Prevents a merged heading from being processed once for every cell
' within its merged range.
'===============================================================================

Private Function IsTopLeftOfCellOrMergeArea( _
    ByVal targetCell As Range) As Boolean

    Dim topLeftCell As Range


    If targetCell Is Nothing Then
        Exit Function
    End If


    If targetCell.MergeCells Then

        Set topLeftCell = _
            targetCell.MergeArea.Cells(1, 1)


        IsTopLeftOfCellOrMergeArea = _
            targetCell.Row = topLeftCell.Row And _
            targetCell.Column = topLeftCell.Column

    Else

        IsTopLeftOfCellOrMergeArea = True

    End If

End Function


'===============================================================================
' NORMALIZE HEADER TEXT
'
' Converts a heading into a comparison-friendly form.
'
' Example:
'
'   "ADMIN ADJUST RESERVES"
'
' becomes:
'
'   "admin adjust reserves"
'===============================================================================

Private Function NormalizeHeaderText( _
    ByVal headerText As String) As String

    Dim normalizedText As String


    normalizedText = _
        LCase$(Trim$(headerText))


    normalizedText = _
        Replace( _
            normalizedText, _
            ChrW(160), _
            " ")


    normalizedText = _
        Replace(normalizedText, vbCr, " ")

    normalizedText = _
        Replace(normalizedText, vbLf, " ")

    normalizedText = _
        Replace(normalizedText, vbTab, " ")

    normalizedText = _
        Replace(normalizedText, "-", " ")

    normalizedText = _
        Replace(normalizedText, "_", " ")

    normalizedText = _
        Replace(normalizedText, "/", " ")

    normalizedText = _
        Replace(normalizedText, "\", " ")

    normalizedText = _
        Replace(normalizedText, ".", " ")

    normalizedText = _
        Replace(normalizedText, ",", " ")

    normalizedText = _
        Replace(normalizedText, "(", " ")

    normalizedText = _
        Replace(normalizedText, ")", " ")


    Do While InStr( _
        1, _
        normalizedText, _
        "  ", _
        vbBinaryCompare) > 0

        normalizedText = _
            Replace( _
                normalizedText, _
                "  ", _
                " ")

    Loop


    NormalizeHeaderText = _
        Trim$(normalizedText)

End Function


'===============================================================================
' GET LAST USED ROW
'===============================================================================

Private Function GetHeaderLastUsedRow( _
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

        GetHeaderLastUsedRow = _
            lastCell.Row

    End If

End Function


'===============================================================================
' GET LAST USED COLUMN
'===============================================================================

Private Function GetHeaderLastUsedColumn( _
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

        GetHeaderLastUsedColumn = _
            lastCell.Column

    End If

End Function

