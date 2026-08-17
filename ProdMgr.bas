Attribute VB_Name = "ProdMgr"
Option Explicit

' ===========================================================
' CONFIGURATION
' ===========================================================
Private Const EST_ROOT As String = "M:\Estimating\Estimates\"
Private Const REPORTS_SUBFOLDER As String = "Final Reports"


' ===========================================================
' MAIN ENTRY POINT
' ===========================================================
Public Sub EmailProdMgr()
    On Error GoTo fail

    Dim ProdMgr As String
    ProdMgr = "jferguson@coreslab.com"

    ' ---- Prompt user: JobNo [RevNo]
    Dim jobNo As String, revNo As String
    If Not GetJobAndRevision(jobNo, revNo) Then Exit Sub

    ' ---- Locate Final Reports folder + revision folder name (for subject)
    Dim reportsFolder As String
    Dim revResolved As String
    Dim revFolderName As String   ' folder name above Final Reports (subject)

    reportsFolder = FindFinalReportsFolderEx(EST_ROOT, jobNo, revNo, revResolved, revFolderName)

    If reportsFolder = "" Then
        If revNo = "" Then
            MsgBox "Could not find any '" & REPORTS_SUBFOLDER & "' folder for job " & jobNo & ".", vbExclamation
        Else
            MsgBox "Could not find '" & REPORTS_SUBFOLDER & "' folder for job " & jobNo & " revision " & revNo & ".", vbExclamation
        End If
        Exit Sub
    End If

    ' ===========================================================
    ' SUBJECT + FILE NAME RULES
    ' ===========================================================
    Dim subjectText As String
    subjectText = revFolderName

    ' ===========================================================
    ' PREFIXES
    ' Because you run the rename batch first, the PDFs are prefixed with:
    '   "{SubjectText}_"
    ' and the "Crystal Reports - " text has been removed.
    '
    ' So we match:
    '   {Subject}_Project Information
    '   {Subject}_4
    '   {Subject}_8
    ' ===========================================================
    Dim prefixes As Variant
    prefixes = BuildRenamedPdfPrefixes(subjectText)

    ' ---- Collect matching PDFs in Final Reports (and subfolders)
    Dim files As Collection
    Set files = CollectPrefixedPdfs(reportsFolder, prefixes)

    If files Is Nothing Or files.Count = 0 Then
        MsgBox "No matching PDFs found under: " & reportsFolder & vbCrLf & _
               "Expected renamed prefixes starting with: " & subjectText & "_...", vbExclamation
        Exit Sub
    End If

    ' ---- Create draft email (do not send)
    Dim mail As Outlook.MailItem
    Set mail = Application.CreateItem(olMailItem)

    With mail
        .To = ProdMgr
        .Subject = subjectText & " Full Estimate"

        .Display  ' ensures Outlook signature is inserted

        Dim introHtml As String
        introHtml = "Please review the attached full estimate for <b>" & subjectText & "</b>."

        ' Attach the individual PDFs (no Bluebeam stapling/combining)
        Dim i As Long
        For i = 1 To files.Count
            If Len(Dir$(files(i))) > 0 Then .Attachments.Add files(i)
        Next i

        .HTMLBody = introHtml & "<br><br>" & .HTMLBody
    End With

    Exit Sub

fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical, "EmailProdMgr"
End Sub


' ===========================================================
' BUILD PREFIXES FOR RENAMED PDFs
' Your batch prefixes each PDF with:
'   ParentFolderName + "_" + (original name without "Crystal Reports - ")
'
' So if subjectText = "26029 01 Roanoke Hotel Garage", we match:
'   "26029 01 Roanoke Hotel Garage_Project Information"
'   "26029 01 Roanoke Hotel Garage_4"
'   "26029 01 Roanoke Hotel Garage_8"
' ===========================================================
Private Function BuildRenamedPdfPrefixes(ByVal subjectText As String) As Variant
    Dim basePrefix As String
    basePrefix = subjectText & "_"

    ' Only send files: Project Information, 4, 8
    BuildRenamedPdfPrefixes = Array( _
        basePrefix & "Project Information", _
        basePrefix & "4", _
        basePrefix & "8" _
    )
End Function


' ===========================================================
' INPUT PARSING / VALIDATION
' Accepts:
'   "26029"
'   "26029 1"
'   "26029 01"
' Validates job is exactly 5 digits; rev normalized to 2 digits if provided
' ===========================================================
Private Function GetJobAndRevision(ByRef jobNo As String, ByRef revNo As String) As Boolean
    Dim userInput As String
    userInput = Trim(InputBox( _
        "Enter 5-digit Job Number and optional Revision:" & vbCrLf & _
        "Examples:" & vbCrLf & _
        "  26029" & vbCrLf & _
        "  26029 1" & vbCrLf & _
        "  26029 01", _
        "Job / Revision"))

    If userInput = "" Then Exit Function

    userInput = CollapseSpaces(userInput)

    Dim parts() As String
    parts = Split(userInput, " ")

    jobNo = Trim$(parts(0))
    revNo = ""

    ' Validate job number (exactly 5 digits)
    If Len(jobNo) <> 5 Or Not IsNumeric(jobNo) Then
        MsgBox "Job number must be exactly 5 digits (e.g. 26029).", vbExclamation
        Exit Function
    End If

    ' If revision provided, normalize to 2 digits
    If UBound(parts) >= 1 Then
        If Not IsNumeric(parts(1)) Then
            MsgBox "Revision must be numeric (e.g. 1 or 01).", vbExclamation
            Exit Function
        End If
        revNo = Format$(CLng(parts(1)), "00")  ' 1 -> 01
    End If

    GetJobAndRevision = True
End Function

Private Function CollapseSpaces(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CollapseSpaces = Trim$(s)
End Function


' ===========================================================
' FIND FINAL REPORTS FOLDER
' Structure:
'   EST_ROOT\{jobNo}*\{jobNo} {rev}*\Final Reports
'
' If revNo blank -> choose highest numeric revision that has Final Reports
'
' Returns:
'   reportsFolder path
'   revResolved (00 format)
'   revFolderName (folder name above Final Reports) -> email subject
' ===========================================================
Private Function FindFinalReportsFolderEx( _
    ByVal rootPath As String, _
    ByVal jobNo As String, _
    ByVal revNo As String, _
    ByRef revResolved As String, _
    ByRef revFolderName As String) As String

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(rootPath) Then Exit Function

    Dim jobFolder As Object, revFolder As Object
    Dim bestRev As Long: bestRev = -1
    Dim bestPath As String, bestRevStr As String, bestFolderName As String

    For Each jobFolder In fso.GetFolder(rootPath).SubFolders

        ' First level folder must start with jobNo
        If Left$(jobFolder.Name, Len(jobNo)) = jobNo Then

            For Each revFolder In jobFolder.SubFolders

                ' Second level must start with "jobNo "
                If Left$(revFolder.Name, Len(jobNo) + 1) = jobNo & " " Then

                    ' Next two chars are revision (expects "01", "02", etc.)
                    Dim revPart As String
                    revPart = Mid$(revFolder.Name, Len(jobNo) + 2, 2)

                    If IsNumeric(revPart) Then
                        Dim thisRev As Long
                        thisRev = CLng(revPart)

                        Dim reportsPath As String
                        reportsPath = revFolder.path & "\" & REPORTS_SUBFOLDER

                        If fso.FolderExists(reportsPath) Then

                            If revNo <> "" Then
                                If Format$(thisRev, "00") = revNo Then
                                    revResolved = revNo
                                    revFolderName = revFolder.Name
                                    FindFinalReportsFolderEx = reportsPath
                                    Exit Function
                                End If
                            Else
                                If thisRev > bestRev Then
                                    bestRev = thisRev
                                    bestRevStr = Format$(thisRev, "00")
                                    bestPath = reportsPath
                                    bestFolderName = revFolder.Name
                                End If
                            End If

                        End If
                    End If
                End If

            Next revFolder
        End If

    Next jobFolder

    If revNo = "" And bestRev >= 0 Then
        revResolved = bestRevStr
        revFolderName = bestFolderName
        FindFinalReportsFolderEx = bestPath
    End If
End Function


' ===========================================================
' COLLECT PDFs BY PREFIXES (ordered)
' Searches target folder AND subfolders
' ===========================================================
Private Function CollectPrefixedPdfs(ByVal basePath As String, ByVal prefixList As Variant) As Collection
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(basePath) Then Exit Function

    Dim col As New Collection
    Dim i As Long, pattern As String

    For i = LBound(prefixList) To UBound(prefixList)
        pattern = prefixList(i) & "*.pdf"
        AddMatching col, basePath, pattern, True
    Next i

    Set CollectPrefixedPdfs = col
End Function

Private Sub AddMatching(ByRef col As Collection, ByVal folderPath As String, ByVal pattern As String, ByVal recurse As Boolean)
    Dim f As String

    f = Dir$(folderPath & "\" & pattern, vbNormal)
    Do While Len(f) > 0
        col.Add folderPath & "\" & f
        f = Dir$
    Loop

    If Not recurse Then Exit Sub

    Dim d As String
    d = Dir$(folderPath & "\*", vbDirectory)
    Do While Len(d) > 0
        If d <> "." And d <> ".." Then
            If (GetAttr(folderPath & "\" & d) And vbDirectory) = vbDirectory Then
                AddMatching col, folderPath & "\" & d, pattern, True
            End If
        End If
        d = Dir$
    Loop
End Sub
