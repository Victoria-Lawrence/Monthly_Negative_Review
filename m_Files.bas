Attribute VB_Name = "m_Files"
Option Explicit

'===============================================================================
' MODULE: m_Main
'
' PURPOSE:
'   Main controller for the AutoClose Negative Reserve Review.
'
'   This is the ONLY procedure that needs to be run manually:
'
'       ReviewAutoCloseFiles
'
'   Other modules:
'       m_Files
'       m_Reserves
'       m_Headers
'       m_Format
'
' PROCESS:
'   1. Ask user to select folder containing AutoClose files.
'   2. Get only AutoClose Excel files from that folder.
'   3. Open each AutoClose workbook.
'   4. Review newest-month reserves for negative values.
'   5. Format/highlight negative reserves.
'   6. Autofit the Reserves Comparison sheet.
'   7. Return workbook to Executive Summary.
'   8. Save workbook and leave it OPEN for review.
'
'   The reviewed workbooks are ARE saved and left open for review
'===============================================================================


Public Sub ReviewAutoCloseFiles()

    Dim folderPath As String
    Dim autoCloseFiles As Collection
    Dim filePath As Variant

    Dim reviewWorkbook As Workbook

    Dim openedWorkbookCount As Long
    Dim reviewedWorkbookCount As Long
    Dim negativeReserveCount As Long
    Dim workbookNegativeCount As Long
    Dim savedCount As Long

    Dim skippedFiles As String
    Dim errorFiles As String
    Dim saveErrors As String
    Dim saveErrorText As String

    Dim savedScreenUpdating As Boolean
    Dim savedDisplayAlerts As Boolean
    Dim savedEnableEvents As Boolean
    Dim savedAskToUpdateLinks As Boolean
    Dim savedStatusBar As Variant

    '---------------------------------------------------------------------------
    ' 1. Select folder
    '---------------------------------------------------------------------------

    folderPath = SelectAutoCloseFolder()

    If Len(folderPath) = 0 Then

        MsgBox _
            "No folder was selected." & vbCrLf & vbCrLf & _
            "The AutoClose reserve review was canceled.", _
            vbInformation, _
            "AutoClose Reserve Review"

        Exit Sub

    End If


    '---------------------------------------------------------------------------
    ' 2. Get AUTOCLOSE files only
    '
    ' This function will live in m_Files.
    '---------------------------------------------------------------------------

    Set autoCloseFiles = GetAutoCloseFiles(folderPath)

    If autoCloseFiles Is Nothing Then

        MsgBox _
            "The list of AutoClose files could not be created.", _
            vbExclamation, _
            "AutoClose Reserve Review"

        Exit Sub

    End If


    If autoCloseFiles.Count = 0 Then

        MsgBox _
            "No AutoClose Excel files were found in:" & _
            vbCrLf & vbCrLf & _
            folderPath & _
            vbCrLf & vbCrLf & _
            "Only Excel files containing 'AUTOCLOSE' in the " & _
            "filename are included.", _
            vbInformation, _
            "AutoClose Reserve Review"

        Exit Sub

    End If


    '---------------------------------------------------------------------------
    ' 3. Save current Excel application settings
    '---------------------------------------------------------------------------

    savedScreenUpdating = Application.ScreenUpdating
    savedDisplayAlerts = Application.DisplayAlerts
    savedEnableEvents = Application.EnableEvents
    savedAskToUpdateLinks = Application.AskToUpdateLinks
    savedStatusBar = Application.StatusBar


    On Error GoTo MainErrorHandler


    '---------------------------------------------------------------------------
    ' 4. Temporarily change Excel settings
    '---------------------------------------------------------------------------

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.AskToUpdateLinks = False


    '---------------------------------------------------------------------------
    ' 5. Process each AutoClose workbook
    '---------------------------------------------------------------------------

    For Each filePath In autoCloseFiles

        Set reviewWorkbook = Nothing
        workbookNegativeCount = 0

        'Do not accidentally process the workbook
        'containing this VBA project.

        If StrComp( _
            CStr(filePath), _
            ThisWorkbook.FullName, _
            vbTextCompare) <> 0 Then


            Application.StatusBar = _
                "Reviewing AutoClose file: " & _
                GetFileNameFromPath(CStr(filePath))


            '-------------------------------------------------------------------
            ' Open the workbook.
            '
            ' OpenAutoCloseWorkbook will live in m_Files.
            '-------------------------------------------------------------------

            Set reviewWorkbook = _
                OpenAutoCloseWorkbook(CStr(filePath))


            If reviewWorkbook Is Nothing Then

                errorFiles = AddFileToMessage( _
                    errorFiles, _
                    GetFileNameFromPath(CStr(filePath)) & _
                    " - could not be opened.")

                GoTo ContinueToNextWorkbook

            End If


            openedWorkbookCount = _
                openedWorkbookCount + 1


            '-------------------------------------------------------------------
            ' Use workbook-level error handling from this point forward.
            '
            ' If one AutoClose workbook has a problem, we want to record it
            ' and continue with the remaining files rather than stopping the
            ' entire review.
            '-------------------------------------------------------------------

            On Error GoTo WorkbookErrorHandler


            '-------------------------------------------------------------------
            ' Confirm the required comparison sheet exists.
            '
            ' WorksheetExists will live in m_Files.
            '-------------------------------------------------------------------

            If Not WorksheetExists( _
                "2 - Reserves Comparison", _
                reviewWorkbook) Then

                skippedFiles = AddFileToMessage( _
                    skippedFiles, _
                    reviewWorkbook.Name & _
                    " - missing '2 - Reserves Comparison'.")

                GoTo FinishCurrentWorkbook

            End If
            
'-------------------------------------------------------------------
' Update the facility name on 2 - Reserves Comparison
' using the AutoClose filename.
'-------------------------------------------------------------------

UpdateFacilityName reviewWorkbook

            '-------------------------------------------------------------------
            ' Review newest-month reserves.
            '
            ' ReviewReservesComparison will live in m_Reserves.
            '
            ' It will return the number of negative reserve CELLS found
            ' in this workbook.
            '-------------------------------------------------------------------



            workbookNegativeCount = _
                ReviewReservesComparison(reviewWorkbook)


            negativeReserveCount = _
                negativeReserveCount + _
                workbookNegativeCount


            reviewedWorkbookCount = _
                reviewedWorkbookCount + 1


'12.8.26 - VL - AutoSave of Files per request from JHodges
FinishCurrentWorkbook:

            '-------------------------------------------------------------------
            ' Return the workbook to Executive Summary.
            '
            ' PrepareWorkbookForReview will live in m_Format.
            '-------------------------------------------------------------------

            PrepareWorkbookForReview reviewWorkbook


            '-------------------------------------------------------------------
            ' Save the reviewed workbook but leave it OPEN for review.
            '
            ' Saved AFTER Executive Summary is activated so the file
            ' reopens on that sheet later.
            '-------------------------------------------------------------------

            If SaveReviewedWorkbook(reviewWorkbook, saveErrorText) Then
                savedCount = savedCount + 1
            Else
                errorFiles = AddFileToMessage(errorFiles, saveErrorText)
            End If


            'Restore normal error handling before processing
            'the next workbook.

            On Error GoTo MainErrorHandler

        End If


ContinueToNextWorkbook:

        Set reviewWorkbook = Nothing

    Next filePath


    '---------------------------------------------------------------------------
    ' 6. Restore Excel settings
    '---------------------------------------------------------------------------

CleanExit:

    Application.StatusBar = savedStatusBar
    Application.ScreenUpdating = savedScreenUpdating
    Application.DisplayAlerts = savedDisplayAlerts
    Application.EnableEvents = savedEnableEvents
    Application.AskToUpdateLinks = savedAskToUpdateLinks


    '---------------------------------------------------------------------------
    ' 7. Show final review summary
    '---------------------------------------------------------------------------

    ShowAutoCloseReviewSummary _
        openedWorkbookCount, _
        reviewedWorkbookCount, _
        negativeReserveCount, _
        skippedFiles, _
        errorFiles

    Exit Sub


'===============================================================================
' WORKBOOK ERROR HANDLER
'
' A problem with one AutoClose workbook should NOT prevent the remaining
' AutoClose files from being reviewed.
'===============================================================================

WorkbookErrorHandler:

    errorFiles = AddFileToMessage( _
        errorFiles, _
        GetFileNameFromPath(CStr(filePath)) & _
        " - Error " & _
        Err.Number & _
        ": " & _
        Err.Description)

    Err.Clear


    On Error Resume Next

    If Not reviewWorkbook Is Nothing Then

        PrepareWorkbookForReview reviewWorkbook

    End If

    On Error GoTo MainErrorHandler


    Resume ContinueToNextWorkbook


'===============================================================================
' MAIN ERROR HANDLER
'
' Used for an unexpected error that prevents the overall process
' from continuing.
'===============================================================================

MainErrorHandler:

    Dim mainErrorNumber As Long
    Dim mainErrorDescription As String

    mainErrorNumber = Err.Number
    mainErrorDescription = Err.Description


    'Always restore Excel settings before displaying the error.

    Application.StatusBar = savedStatusBar
    Application.ScreenUpdating = savedScreenUpdating
    Application.DisplayAlerts = savedDisplayAlerts
    Application.EnableEvents = savedEnableEvents
    Application.AskToUpdateLinks = savedAskToUpdateLinks


    MsgBox _
        "The AutoClose reserve review stopped because of an " & _
        "unexpected error." & _
        vbCrLf & vbCrLf & _
        "Error " & mainErrorNumber & ":" & _
        vbCrLf & _
        mainErrorDescription, _
        vbExclamation, _
        "AutoClose Reserve Review"

End Sub


'===============================================================================
' SELECT AUTOCLOSE FOLDER
'===============================================================================

Private Function SelectAutoCloseFolder() As String

    Dim folderPicker As FileDialog
    Dim selectedPath As String

    Set folderPicker = _
        Application.FileDialog(msoFileDialogFolderPicker)


    With folderPicker

        .Title = _
            "Select the folder containing the AutoClose files"

        .AllowMultiSelect = False


        If .Show <> -1 Then
            Exit Function
        End If


        selectedPath = .SelectedItems(1)

    End With


    'Make sure the folder path ends with the proper
    'Windows path separator.

    If Right$(selectedPath, 1) <> _
        Application.PathSeparator Then

        selectedPath = _
            selectedPath & _
            Application.PathSeparator

    End If


    SelectAutoCloseFolder = selectedPath

End Function


'===============================================================================
' ADD FILE TO SUMMARY MESSAGE
'===============================================================================

Private Function AddFileToMessage( _
    ByVal existingMessage As String, _
    ByVal newMessage As String) As String

    If Len(existingMessage) > 0 Then

        existingMessage = _
            existingMessage & vbCrLf

    End If


    AddFileToMessage = _
        existingMessage & _
        ChrW(8226) & _
        " " & _
        newMessage

End Function


'===============================================================================
' FINAL SUMMARY
'===============================================================================

Private Sub ShowAutoCloseReviewSummary( _
    ByVal openedWorkbookCount As Long, _
    ByVal reviewedWorkbookCount As Long, _
    ByVal negativeReserveCount As Long, _
    ByVal skippedFiles As String, _
    ByVal errorFiles As String)

    Dim messageText As String


    messageText = _
        "AutoClose reserve review is complete." & _
        vbCrLf & vbCrLf & _
        "AutoClose workbooks opened: " & _
        openedWorkbookCount & _
        vbCrLf & _
        "AutoClose workbooks reviewed: " & _
        reviewedWorkbookCount & _
        vbCrLf & _
        "Negative newest-month reserve cells highlighted: " & _
        negativeReserveCount & _
        vbCrLf & vbCrLf & _
        "The reviewed workbooks have been left open " & _
        "on '1 - Executive Summary'." & _
        vbCrLf & _
        "The workbooks have NOT been automatically saved."


    If Len(skippedFiles) > 0 Then

        messageText = _
            messageText & _
            vbCrLf & vbCrLf & _
            "SKIPPED:" & _
            vbCrLf & _
            skippedFiles

    End If


    If Len(errorFiles) > 0 Then

        messageText = _
            messageText & _
            vbCrLf & vbCrLf & _
            "ERRORS:" & _
            vbCrLf & _
            errorFiles

    End If


    MsgBox _
        messageText, _
        vbInformation, _
        "AutoClose Reserve Review"

End Sub

'===============================================================================
' GET FACILITY NAME FROM AUTOCLOSE FILE
'
' Extracts everything appearing before the word AUTOCLOSE.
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
'   BHVH_AUTOCLOSE.xlsx
'       -> BHVH
'
' Underscores immediately before AUTOCLOSE are cleaned up.
'===============================================================================

Public Function GetFacilityNameFromAutoCloseFile( _
    ByVal targetWorkbook As Workbook) As String

    Dim fileName As String
    Dim autoClosePosition As Long
    Dim facilityName As String

    If targetWorkbook Is Nothing Then
        Exit Function
    End If

    fileName = targetWorkbook.Name

    autoClosePosition = InStr( _
        1, _
        fileName, _
        "AUTOCLOSE", _
        vbTextCompare)

    If autoClosePosition = 0 Then
        Exit Function
    End If

    facilityName = Left$( _
        fileName, _
        autoClosePosition - 1)

    facilityName = Trim$(facilityName)

    'Clean up underscores used as filename separators.
    Do While Right$(facilityName, 1) = "_"
        facilityName = Left$( _
            facilityName, _
            Len(facilityName) - 1)

        facilityName = Trim$(facilityName)
    Loop

    GetFacilityNameFromAutoCloseFile = facilityName

End Function
'===============================================================================
' CLOSE ALL OPEN AUTOCLOSE WORKBOOKS
'
' PURPOSE:
'   Useful during testing.
'
'   Closes every currently open workbook whose filename contains AUTOCLOSE.
'
'   - Does NOT close this macro workbook
'   - Does NOT affect unrelated open Excel workbooks
'   - Does NOT save changes
'
' WARNING:
'   Any unsaved changes in the AutoClose workbooks will be discarded.
'===============================================================================

Public Sub CloseAllAutoCloseFiles()

    Dim wb As Workbook
    Dim i As Long
    Dim closedCount As Long

    Dim originalDisplayAlerts As Boolean

    originalDisplayAlerts = Application.DisplayAlerts

    On Error GoTo ErrorHandler

    Application.DisplayAlerts = False

    'Work backwards because the Workbooks collection
    'changes each time a workbook is closed.
    For i = Application.Workbooks.Count To 1 Step -1

        Set wb = Application.Workbooks(i)

        'Never close the workbook containing this macro.
        If Not wb Is ThisWorkbook Then

            'Only close AutoClose workbooks.
            If InStr( _
                1, _
                wb.Name, _
                "AUTOCLOSE", _
                vbTextCompare) > 0 Then

                wb.Close SaveChanges:=False

                closedCount = closedCount + 1

            End If

        End If

    Next i

    Application.DisplayAlerts = originalDisplayAlerts

    MsgBox _
        closedCount & _
        " AutoClose workbook(s) closed." & _
        vbCrLf & vbCrLf & _
        "Changes were NOT saved.", _
        vbInformation, _
        "AutoClose Testing"

    Exit Sub


ErrorHandler:

    Application.DisplayAlerts = originalDisplayAlerts

    MsgBox _
        "There was a problem closing the AutoClose files." & _
        vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, _
        vbExclamation, _
        "AutoClose Testing"

End Sub
