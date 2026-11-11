Attribute VB_Name = "m_Files"
Option Explicit

'===============================================================================
' MODULE: m_Files
'
' PURPOSE:
'   Handles file and workbook operations for the AutoClose Reserve Review.
'
' RESPONSIBILITIES:
'
'   - Find Excel files containing "AUTOCLOSE" in the filename
'   - Ignore Excel temporary files beginning with "~$"
'   - Support:
'         .xlsx
'         .xlsm
'         .xlsb
'         .xls
'   - Open AutoClose workbooks
'   - Recognize workbooks that are already open
'   - Check whether required worksheets exist
'   - Return filenames from full file paths
'
' EXAMPLES THAT WILL BE INCLUDED:
'
'   AUS_AUTOCLOSE.xlsx
'   BAS_AUTOCLOSE.xlsx
'   BHVH_AUTOCLOSE.xlsx
'   HTPN DME Autoclose 2026_10.xlsx
'   HTPN WOM by FC Autoclose 2026_10.xlsx
'   Llano Autoclose 2026_10.xlsx
'
' EXAMPLES THAT WILL NOT BE INCLUDED:
'
'   AUS_AR052.xlsx
'   AUS_MRA052.xlsx
'   AUS_VA004.xlsx
'   HTPN_MRA_LAB_10_2026.xlsx
'   HTPN_MRA52_All_Other_10_2026.xlsx
'   MRA52_Balance_Totals.xlsx
'
'===============================================================================


'===============================================================================
' GET AUTOCLOSE FILES
'
' Called by:
'   m_Main
'
' Returns:
'   A Collection containing the full path of every valid AutoClose Excel
'   workbook found directly inside the selected folder.
'
' NOTE:
'   This does NOT search subfolders.
'===============================================================================

Public Function GetAutoCloseFiles( _
    ByVal folderPath As String) As Collection

    Dim fileList As Collection

    Dim fileName As String
    Dim fullPath As String

    Set fileList = New Collection


    'Make sure the supplied folder path has a trailing
    'path separator.

    If Len(folderPath) = 0 Then

        Set GetAutoCloseFiles = fileList
        Exit Function

    End If


    If Right$(folderPath, 1) <> _
        Application.PathSeparator Then

        folderPath = _
            folderPath & _
            Application.PathSeparator

    End If


    '---------------------------------------------------------------------------
    ' Look through the files directly inside the selected folder.
    '---------------------------------------------------------------------------

    fileName = Dir$(folderPath & "*.*")


    Do While Len(fileName) > 0

        If IsAutoCloseExcelFile(fileName) Then

            fullPath = _
                folderPath & _
                fileName


            'Do not allow the workbook containing this macro
            'to be accidentally added to the review list.

            If StrComp( _
                fullPath, _
                ThisWorkbook.FullName, _
                vbTextCompare) <> 0 Then

                fileList.Add fullPath

            End If

        End If


        fileName = Dir$

    Loop


    Set GetAutoCloseFiles = fileList

End Function


'===============================================================================
' IS AUTOCLOSE EXCEL FILE
'
' Determines whether a filename should be processed.
'
' A file must:
'
'   1. NOT be an Excel temporary file beginning with "~$"
'
'   2. Contain "AUTOCLOSE" somewhere in the filename
'      Case does not matter.
'
'   3. Have a supported Excel extension.
'
' This gives us one filter that works for both the HB and PB naming styles.
'===============================================================================

Private Function IsAutoCloseExcelFile( _
    ByVal fileName As String) As Boolean

    Dim extensionPosition As Long
    Dim fileExtension As String


    '---------------------------------------------------------------------------
    ' Reject blank filenames.
    '---------------------------------------------------------------------------

    If Len(Trim$(fileName)) = 0 Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' Reject Excel temporary/lock files.
    '
    ' Example:
    '
    '   ~$AUS_AUTOCLOSE.xlsx
    '---------------------------------------------------------------------------

    If Left$(fileName, 2) = "~$" Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' The filename MUST contain AUTOCLOSE.
    '
    ' vbTextCompare makes this case-insensitive, so all of these match:
    '
    '   AUTOCLOSE
    '   Autoclose
    '   AutoClose
    '   autoclose
    '---------------------------------------------------------------------------

    If InStr( _
        1, _
        fileName, _
        "AUTOCLOSE", _
        vbTextCompare) = 0 Then

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Find the file extension.
    '---------------------------------------------------------------------------

    extensionPosition = _
        InStrRev(fileName, ".")


    If extensionPosition = 0 Then
        Exit Function
    End If


    fileExtension = _
        LCase$(Mid$( _
            fileName, _
            extensionPosition + 1))


    '---------------------------------------------------------------------------
    ' Only allow actual Excel workbook formats.
    '---------------------------------------------------------------------------

    Select Case fileExtension

        Case "xlsx", _
             "xlsm", _
             "xlsb", _
             "xls"

            IsAutoCloseExcelFile = True

        Case Else

            IsAutoCloseExcelFile = False

    End Select

End Function


'===============================================================================
' OPEN AUTOCLOSE WORKBOOK
'
' Called by:
'   m_Main
'
' First checks whether the workbook is already open.
'
' If the workbook is already open:
'   Returns that Workbook object.
'
' If the workbook is not open:
'   Opens it and returns the Workbook object.
'
' IMPORTANT:
'   This routine does NOT save or close the workbook.
'===============================================================================

Public Function OpenAutoCloseWorkbook( _
    ByVal fullPath As String) As Workbook

    Dim targetWorkbook As Workbook


    '---------------------------------------------------------------------------
    ' First determine whether this workbook is already open.
    '---------------------------------------------------------------------------

    Set targetWorkbook = _
        GetOpenWorkbookByPath(fullPath)


    If Not targetWorkbook Is Nothing Then

        Set OpenAutoCloseWorkbook = _
            targetWorkbook

        Exit Function

    End If


    '---------------------------------------------------------------------------
    ' Otherwise open the workbook.
    '
    ' UpdateLinks = 0
    '   Prevents Excel from updating external workbook links.
    '
    ' ReadOnly = False
    '   We want the workbook editable because we are applying highlighting.
    '
    ' IgnoreReadOnlyRecommended = True
    '   Prevents a Read-Only Recommended prompt from interrupting processing.
    '
    ' Notify = False
    '   Prevents notification prompts for unavailable files.
    '
    ' AddToMru = False
    '   Does not add every AutoClose workbook to Excel's recent-file list.
    '---------------------------------------------------------------------------

    On Error Resume Next


    Set targetWorkbook = _
        Application.Workbooks.Open( _
            fileName:=fullPath, _
            UpdateLinks:=0, _
            ReadOnly:=False, _
            IgnoreReadOnlyRecommended:=True, _
            Notify:=False, _
            AddToMru:=False)


    On Error GoTo 0


    Set OpenAutoCloseWorkbook = _
        targetWorkbook

End Function


'===============================================================================
' GET OPEN WORKBOOK BY FULL PATH
'
' Determines whether a workbook is already open.
'
' Full paths are compared rather than workbook names because two different
' folders could technically contain workbooks with identical names.
'===============================================================================

Private Function GetOpenWorkbookByPath( _
    ByVal fullPath As String) As Workbook

    Dim candidateWorkbook As Workbook
    Dim candidatePath As String


    For Each candidateWorkbook In _
        Application.Workbooks


        candidatePath = vbNullString


        On Error Resume Next

        candidatePath = _
            candidateWorkbook.FullName

        On Error GoTo 0


        If Len(candidatePath) > 0 Then

            If StrComp( _
                candidatePath, _
                fullPath, _
                vbTextCompare) = 0 Then

                Set GetOpenWorkbookByPath = _
                    candidateWorkbook

                Exit Function

            End If

        End If

    Next candidateWorkbook

End Function


'===============================================================================
' WORKSHEET EXISTS
'
' Called by:
'   m_Main
'   Other AutoClose modules as needed
'
' Example:
'
'   If WorksheetExists( _
'           "2 - Reserves Comparison", _
'           reviewWorkbook) Then
'
'       ...
'
'   End If
'===============================================================================

Public Function WorksheetExists( _
    ByVal worksheetName As String, _
    ByVal targetWorkbook As Workbook) As Boolean

    Dim testSheet As Worksheet


    If targetWorkbook Is Nothing Then
        Exit Function
    End If


    On Error Resume Next


    Set testSheet = _
        targetWorkbook.Worksheets(worksheetName)


    On Error GoTo 0


    WorksheetExists = _
        Not testSheet Is Nothing

End Function


'===============================================================================
' GET FILE NAME FROM PATH
'
' Called by:
'   m_Main
'
' Example:
'
'   Input:
'       K:\Some Folder\AUS_AUTOCLOSE.xlsx
'
'   Returns:
'       AUS_AUTOCLOSE.xlsx
'===============================================================================

Public Function GetFileNameFromPath( _
    ByVal fullPath As String) As String

    Dim separatorPosition As Long


    If Len(fullPath) = 0 Then
        Exit Function
    End If


    '---------------------------------------------------------------------------
    ' First try the application's normal path separator.
    '---------------------------------------------------------------------------

    separatorPosition = _
        InStrRev( _
            fullPath, _
            Application.PathSeparator)


    '---------------------------------------------------------------------------
    ' Extra protection for Windows-style paths.
    '---------------------------------------------------------------------------

    If separatorPosition = 0 Then

        separatorPosition = _
            InStrRev(fullPath, "\")

    End If


    '---------------------------------------------------------------------------
    ' Extra protection if a forward slash appears in a path.
    '---------------------------------------------------------------------------

    If separatorPosition = 0 Then

        separatorPosition = _
            InStrRev(fullPath, "/")

    End If


    If separatorPosition > 0 Then

        GetFileNameFromPath = _
            Mid$( _
                fullPath, _
                separatorPosition + 1)

    Else

        GetFileNameFromPath = fullPath

    End If

End Function

