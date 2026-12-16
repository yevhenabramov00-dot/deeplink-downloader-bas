Option Explicit

Private Const ERROR_SHEET_NAME As String = "Download_Errors"

' ==============================================================================
' Main Macro: DownloadProductImages
' Scans the active worksheet for SAP IDs (Column A) and HTTP/HTTPS deeplinks
' (Column B onward). Supports horizontal, vertical, and multi-link cells.
' Images are saved as 00PI00.jpg (PI01, PI02...).
' PDFs are saved as 00DS00.pdf (DS01, DS02...).
' ==============================================================================
Public Sub DownloadProductImages()
Dim ws As Worksheet
Dim wb As Workbook
Dim destFolder As String
Dim lastRow As Long
Dim lastCol As Long
Dim r As Long
Dim c As Long
Dim rawSapId As String
Dim currentSapId As String
Dim cleanSapId As String
Dim cellUrls As Collection
Dim urlItem As Variant
Dim cleanUrlText As String
Dim fileExt As String
Dim isPdf As Boolean
Dim fileIndex As Long
Dim targetFileName As String
Dim fullSavePath As String
Dim errMsg As String
Dim imgCounters As Object
Dim pdfCounters As Object
Dim errorItems As Collection
Dim imgCount As Long
Dim pdfCount As Long
Dim failCount As Long
Dim summaryText As String

On Error GoTo FatalError

Set ws = ActiveSheet
Set wb = ws.Parent

' Safety check: prevent running the main download macro on the error log tab
If StrComp(ws.Name, ERROR_SHEET_NAME, vbTextCompare) = 0 Then
    MsgBox "You are currently on the '" & ERROR_SHEET_NAME & "' sheet. Please switch to your product sheet to run DownloadProductImages, or run RetryDownloadErrors instead.", vbExclamation, "Wrong Sheet Selected"
    Exit Sub
End If

' Ask user for destination folder
destFolder = PickFolder("Select Folder to Save Downloaded Product Files")
If Len(destFolder) = 0 Then
    Exit Sub
End If

If Right(destFolder, 1) <> "\" Then
    destFolder = destFolder & "\"
End If

' Determine used bounds on the active sheet
lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
If ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1 > lastRow Then
    lastRow = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1
End If

If lastRow < 2 Then
    MsgBox "No product rows found on the active sheet (data should start on Row 2).", vbExclamation, "No Data Found"
    Exit Sub
End If

Set imgCounters = CreateObject("Scripting.Dictionary")
Set pdfCounters = CreateObject("Scripting.Dictionary")
Set errorItems = New Collection

currentSapId = ""
imgCount = 0
pdfCount = 0
failCount = 0

' Loop through all data rows (Row 1 is treated as header)
For r = 2 To lastRow
    rawSapId = Trim(CStr(ws.Cells(r, 1).Value))

    ' Support vertical lists where SAP ID is only listed on the first row of a group
    If Len(rawSapId) > 0 Then
        currentSapId = rawSapId
    End If

    If Len(currentSapId) > 0 Then
        cleanSapId = SanitizeFileNamePart(currentSapId)
        lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column

        If lastCol >= 2 Then
            For c = 2 To lastCol
                Set cellUrls = ExtractUrlsFromCell(ws.Cells(r, c))

                For Each urlItem In cellUrls
                    cleanUrlText = CStr(urlItem)
                    fileExt = GetFileExtensionFromUrl(cleanUrlText)
                    isPdf = (LCase(fileExt) = ".pdf")

                    If isPdf Then
                        If pdfCounters.Exists(cleanSapId) Then
                            fileIndex = pdfCounters(cleanSapId)
                        Else
                            fileIndex = 0
                        End If
                        pdfCounters(cleanSapId) = fileIndex + 1
                        targetFileName = "00" & cleanSapId & "DS" & Format(fileIndex, "00") & ".pdf"
                    Else
                        If imgCounters.Exists(cleanSapId) Then
                            fileIndex = imgCounters(cleanSapId)
                        Else
                            fileIndex = 0
                        End If
                        imgCounters(cleanSapId) = fileIndex + 1
                        targetFileName = "00" & cleanSapId & "PI" & Format(fileIndex, "00") & fileExt
                    End If

                    fullSavePath = destFolder & targetFileName

                    Application.StatusBar = "Row " & r & " of " & lastRow & " | Downloading " & targetFileName & "..."
                    DoEvents

                    errMsg = ""
                    If DownloadFileFromUrl(cleanUrlText, fullSavePath, errMsg) Then
                        If isPdf Then
                            pdfCount = pdfCount + 1
                        Else
                            imgCount = imgCount + 1
                        End If
                    Else
                        failCount = failCount + 1
                        errorItems.Add Array(r, currentSapId, targetFileName, cleanUrlText, errMsg)
                    End If
                Next urlItem
            Next c
        End If
    End If
Next r

' Write or clear the Download_Errors sheet
If errorItems.Count > 0 Then
    WriteErrorsSheet wb, errorItems
Else
    ClearErrorsSheetIfExists wb
End If

Application.StatusBar = False

summaryText = "Download complete!" & vbCrLf & vbCrLf
summaryText = summaryText & "Images downloaded: " & imgCount & vbCrLf
summaryText = summaryText & "PDFs downloaded (DS): " & pdfCount & vbCrLf
summaryText = summaryText & "Failed downloads: " & failCount

If failCount > 0 Then
    summaryText = summaryText & vbCrLf & vbCrLf & "Check the '" & ERROR_SHEET_NAME & "' sheet for details, or run RetryDownloadErrors to try failed links again."
End If

MsgBox summaryText, vbInformation, "Download Summary"
Exit Sub


FatalError:
Application.StatusBar = False
MsgBox "An unexpected error occurred: " & Err.Description & " (Error " & Err.Number & ")", vbCritical, "Macro Error"
End Sub

' ==============================================================================
' Secondary Macro: RetryDownloadErrors
' Safely retries only the failed links listed on the Download_Errors sheet,
' preserving their exact Target Filenames (Column C) and URLs (Column D).
' Successfully downloaded items are removed from the Download_Errors sheet.
' ==============================================================================
Public Sub RetryDownloadErrors()
Dim wb As Workbook
Dim errWs As Worksheet
Dim destFolder As String
Dim lastRow As Long
Dim r As Long
Dim origRow As Variant
Dim sapId As String
Dim targetFileName As String
Dim rawUrl As String
Dim cleanUrlText As String
Dim fullSavePath As String
Dim errMsg As String
Dim remainingErrors As Collection
Dim successCount As Long
Dim failCount As Long
Dim summaryText As String

On Error GoTo FatalError

Set wb = ActiveWorkbook
Set errWs = GetWorksheetByName(wb, ERROR_SHEET_NAME)

If errWs Is Nothing Then
    MsgBox "No '" & ERROR_SHEET_NAME & "' sheet was found in this workbook.", vbInformation, "Nothing to Retry"
    Exit Sub
End If

lastRow = errWs.Cells(errWs.Rows.Count, 4).End(xlUp).Row
If lastRow < 2 Then
    MsgBox "There are no failed links listed on the '" & ERROR_SHEET_NAME & "' sheet.", vbInformation, "Nothing to Retry"
    Exit Sub
End If

destFolder = PickFolder("Select Folder to Save Retried Files")
If Len(destFolder) = 0 Then
    Exit Sub
End If

If Right(destFolder, 1) <> "\" Then
    destFolder = destFolder & "\"
End If

Set remainingErrors = New Collection
successCount = 0
failCount = 0

For r = 2 To lastRow
    origRow = errWs.Cells(r, 1).Value
    sapId = Trim(CStr(errWs.Cells(r, 2).Value))
    targetFileName = Trim(CStr(errWs.Cells(r, 3).Value))
    rawUrl = Trim(CStr(errWs.Cells(r, 4).Value))

    If Len(targetFileName) > 0 And Len(rawUrl) > 0 Then
        cleanUrlText = CleanUrl(rawUrl)
        fullSavePath = destFolder & targetFileName

        Application.StatusBar = "Retrying " & (r - 1) & " of " & (lastRow - 1) & " | " & targetFileName & "..."
        DoEvents

        errMsg = ""
        If IsHttpUrl(cleanUrlText) Then
            If DownloadFileFromUrl(cleanUrlText, fullSavePath, errMsg) Then
                successCount = successCount + 1
            Else
                failCount = failCount + 1
                remainingErrors.Add Array(origRow, sapId, targetFileName, cleanUrlText, errMsg)
            End If
        Else
            failCount = failCount + 1
            remainingErrors.Add Array(origRow, sapId, targetFileName, rawUrl, "Invalid URL protocol (must start with http:// or https://)")
        End If
    End If
Next r

If remainingErrors.Count > 0 Then
    WriteErrorsSheet wb, remainingErrors
Else
    ClearErrorsSheetIfExists wb
End If

Application.StatusBar = False

summaryText = "Retry complete!" & vbCrLf & vbCrLf
summaryText = summaryText & "Recovered & downloaded: " & successCount & vbCrLf
summaryText = summaryText & "Still failing: " & failCount

MsgBox summaryText, vbInformation, "Retry Summary"
Exit Sub


FatalError:
Application.StatusBar = False
MsgBox "An unexpected error occurred during retry: " & Err.Description & " (Error " & Err.Number & ")", vbCritical, "Macro Error"
End Sub

' ==============================================================================
' Helper: PickFolder
' Opens a standard folder picker dialog and returns the selected folder path.
' ==============================================================================
Private Function PickFolder(ByVal dialogTitle As String) As String
Dim fd As FileDialog
Set fd = Application.FileDialog(msoFileDialogFolderPicker)
fd.Title = dialogTitle
fd.AllowMultiSelect = False

If fd.Show = -1 Then
    PickFolder = fd.SelectedItems(1)
Else
    PickFolder = ""
End If


End Function

' ==============================================================================
' Helper: ExtractUrlsFromCell
' Extracts one or more HTTP/HTTPS URLs from a single cell.
' Splits on semicolons, line breaks, tabs, and spaces. Also inspects hyperlinks.
' ==============================================================================
Private Function ExtractUrlsFromCell(ByVal rng As Range) As Collection
Dim urls As New Collection
Dim cellText As String
Dim normalized As String
Dim parts As Variant
Dim i As Long
Dim candidate As String
Dim hlAddress As String

cellText = Trim(CStr(rng.Value))

' If cell text has multiple links or an explicit http link, parse the text first
If Len(cellText) > 0 Then
    normalized = cellText
    normalized = Replace(normalized, vbCrLf, ";")
    normalized = Replace(normalized, vbCr, ";")
    normalized = Replace(normalized, vbLf, ";")
    normalized = Replace(normalized, vbTab, ";")
    normalized = Replace(normalized, " http://", ";http://")
    normalized = Replace(normalized, " https://", ";https://")

    parts = Split(normalized, ";")
    For i = LBound(parts) To UBound(parts)
        candidate = CleanUrl(CStr(parts(i)))
        If IsHttpUrl(candidate) Then
            urls.Add candidate
        End If
    Next i
End If

' Fallback: if no HTTP link was found in display text, check embedded hyperlink
If urls.Count = 0 Then
    If rng.Hyperlinks.Count > 0 Then
        hlAddress = CleanUrl(CStr(rng.Hyperlinks(1).Address))
        If IsHttpUrl(hlAddress) Then
            urls.Add hlAddress
        End If
    End If
End If

Set ExtractUrlsFromCell = urls


End Function

' ==============================================================================
' Helper: CleanUrl
' Removes invisible line breaks, trims whitespace, and encodes spaces.
' ==============================================================================
Private Function CleanUrl(ByVal rawUrl As String) As String
Dim s As String
s = Trim(rawUrl)
s = Replace(s, vbCrLf, "")
s = Replace(s, vbCr, "")
s = Replace(s, vbLf, "")
s = Replace(s, vbTab, "")
s = Replace(s, " ", "%20")
CleanUrl = s
End Function

' ==============================================================================
' Helper: IsHttpUrl
' Returns True if the string starts with http:// or https:// (case-insensitive).
' ==============================================================================
Private Function IsHttpUrl(ByVal s As String) As Boolean
Dim lowerText As String
lowerText = LCase(Trim(s))
If Left(lowerText, 7) = "http://" Or Left(lowerText, 8) = "https://" Then
IsHttpUrl = True
Else
IsHttpUrl = False
End If
End Function

' ==============================================================================
' Helper: GetFileExtensionFromUrl
' Extracts a valid image or PDF file extension from the URL, ignoring query strings.
' Defaults to ".jpg" if no recognized extension is present.
' ==============================================================================
Private Function GetFileExtensionFromUrl(ByVal urlText As String) As String
Dim basePath As String
Dim qPos As Long
Dim hashPos As Long
Dim slashPos As Long
Dim dotPos As Long
Dim fileNamePart As String
Dim ext As String

basePath = urlText

qPos = InStr(basePath, "?")
If qPos > 0 Then
    basePath = Left(basePath, qPos - 1)
End If

hashPos = InStr(basePath, "#")
If hashPos > 0 Then
    basePath = Left(basePath, hashPos - 1)
End If

slashPos = InStrRev(basePath, "/")
If slashPos > 0 Then
    fileNamePart = Mid(basePath, slashPos + 1)
Else
    fileNamePart = basePath
End If

dotPos = InStrRev(fileNamePart, ".")
If dotPos > 0 Then
    ext = LCase(Mid(fileNamePart, dotPos))
    Select Case ext
        Case ".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".pdf"
            GetFileExtensionFromUrl = ext
            Exit Function
    End Select
End If

GetFileExtensionFromUrl = ".jpg"


End Function

' ==============================================================================
' Helper: SanitizeFileNamePart
' Strips characters that are illegal in Windows filenames.
' ==============================================================================
Private Function SanitizeFileNamePart(ByVal rawText As String) As String
Dim s As String
Dim badChars As Variant
Dim ch As Variant

s = Trim(rawText)
badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
For Each ch In badChars
    s = Replace(s, CStr(ch), "")
Next ch

SanitizeFileNamePart = s


End Function

' ==============================================================================
' Helper: DownloadFileFromUrl
' Downloads a binary file from the given URL and saves it to savePath.
' Retries up to 3 times with a 2-second wait on timeouts or temporary errors.
' Uses Excel's native Application.Wait (100% 32-bit & 64-bit compatible).
' ==============================================================================
Private Function DownloadFileFromUrl(ByVal urlText As String, ByVal savePath As String, ByRef errMessage As String) As Boolean
Dim httpReq As Object
Dim binStream As Object
Dim attempt As Long
Dim maxAttempts As Long
Dim httpStatus As Long
Dim httpStatusText As String
Dim bodySize As Long
Dim shouldRetry As Boolean

maxAttempts = 3
DownloadFileFromUrl = False
errMessage = ""

For attempt = 1 To maxAttempts
    shouldRetry = True
    Err.Clear

    On Error Resume Next
    Set httpReq = CreateObject("MSXML2.ServerXMLHTTP.6.0")

    ' Timeouts (ms): 5s resolve, 5s connect, 10s send, 15s receive (safe for large PDFs/images)
    httpReq.setTimeouts 5000, 5000, 10000, 15000
    httpReq.Open "GET", urlText, False
    httpReq.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    httpReq.setRequestHeader "Accept", "*/*"
    httpReq.send

    If Err.Number = 0 Then
        httpStatus = httpReq.Status
        httpStatusText = httpReq.statusText

        If httpStatus = 200 Then
            bodySize = LenB(httpReq.responseBody)
            If bodySize > 512 Then
                Set binStream = CreateObject("ADODB.Stream")
                binStream.Type = 1
                binStream.Open
                binStream.Write httpReq.responseBody
                binStream.SaveToFile savePath, 2
                binStream.Close

                If Err.Number = 0 Then
                    DownloadFileFromUrl = True
                    Set binStream = Nothing
                    Set httpReq = Nothing
                    On Error GoTo 0
                    Exit Function
                Else
                    errMessage = "File save error: " & Err.Description
                End If
            Else
                errMessage = "Empty or incomplete file received (" & bodySize & " bytes)"
            End If
        Else
            errMessage = "HTTP Status " & httpStatus & " (" & httpStatusText & ")"
            ' Do not waste time retrying permanent "Not Found" or "Bad Request" errors
            If httpStatus = 404 Or httpStatus = 400 Or httpStatus = 410 Then
                shouldRetry = False
            End If
        End If
    Else
        errMessage = Err.Description
    End If

    ' Clean up objects after a failed attempt
    If Not binStream Is Nothing Then
        If binStream.State = 1 Then binStream.Close
    End If
    Set binStream = Nothing
    Set httpReq = Nothing
    On Error GoTo 0

    ' Wait 2 seconds before the next attempt using Excel's native Wait
    If shouldRetry And attempt < maxAttempts Then
        DoEvents
        Application.Wait Now + TimeSerial(0, 0, 2)
    Else
        Exit For
    End If
Next attempt


End Function

' ==============================================================================
' Helper: WriteErrorsSheet
' Creates or resets the Download_Errors worksheet and populates all failed items.
' ==============================================================================
Private Sub WriteErrorsSheet(ByVal wb As Workbook, ByVal errorItems As Collection)
Dim errWs As Worksheet
Dim i As Long
Dim entry As Variant

Set errWs = GetWorksheetByName(wb, ERROR_SHEET_NAME)
If errWs Is Nothing Then
    Set errWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    errWs.Name = ERROR_SHEET_NAME
Else
    errWs.Cells.Clear
End If

' Write headers
errWs.Cells(1, 1).Value = "Row"
errWs.Cells(1, 2).Value = "SAP ID"
errWs.Cells(1, 3).Value = "Target Filename"
errWs.Cells(1, 4).Value = "URL"
errWs.Cells(1, 5).Value = "Error Reason"
errWs.Range("A1:E1").Font.Bold = True

' Write error entries
For i = 1 To errorItems.Count
    entry = errorItems(i)
    errWs.Cells(i + 1, 1).Value = entry(0)
    errWs.Cells(i + 1, 2).Value = entry(1)
    errWs.Cells(i + 1, 3).Value = entry(2)
    errWs.Cells(i + 1, 4).Value = entry(3)
    errWs.Cells(i + 1, 5).Value = entry(4)
Next i

errWs.Columns("A:E").AutoFit


End Sub

' ==============================================================================
' Helper: ClearErrorsSheetIfExists
' Clears data rows on Download_Errors when all downloads succeed.
' ==============================================================================
Private Sub ClearErrorsSheetIfExists(ByVal wb As Workbook)
Dim errWs As Worksheet
Set errWs = GetWorksheetByName(wb, ERROR_SHEET_NAME)
If Not errWs Is Nothing Then
errWs.Cells.Clear
errWs.Cells(1, 1).Value = "Row"
errWs.Cells(1, 2).Value = "SAP ID"
errWs.Cells(1, 3).Value = "Target Filename"
errWs.Cells(1, 4).Value = "URL"
errWs.Cells(1, 5).Value = "Error Reason"
errWs.Range("A1:E1").Font.Bold = True
End If
End Sub

' ==============================================================================
' Helper: GetWorksheetByName
' Safely returns a worksheet by name, or Nothing if it does not exist.
' ==============================================================================
Private Function GetWorksheetByName(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
Dim ws As Worksheet
For Each ws In wb.Worksheets
If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
Set GetWorksheetByName = ws
Exit Function
End If
Next ws
Set GetWorksheetByName = Nothing
End Function
