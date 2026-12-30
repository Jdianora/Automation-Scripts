Attribute VB_Name = "PDFFill"
Option Explicit

' Requires Adobe Acrobat Pro/Standard (not Reader).
' No references needed (Dictionary is late-bound).

' ---- SHARED FOLDER (works for everyone) ----
' BASE_RELATIVE is the folder that holds the roles workbook, template and locations file,
' as it appears inside each person's OneDrive. Today that's your own "Documents\automation test".
' After moving it to SharePoint, have each person click "Add shortcut to My files" on the
' SharePoint folder and change this to the shortcut's name, e.g. "New Hire Automation".
Private Const BASE_RELATIVE As String = "IT Onboarding - Documents\New Hire Automation"
Private Const ORG_SYNC_FOLDER As String = "Contoso Health"   ' where synced SharePoint libraries appear under the user profile
Private Const ROLES_FILE As String = "New Hire IT What is needed.xlsm"
' The roles workbook lives in the IT Team library (the master copy), under each person's synced "Contoso Health" folder
Private Const ROLES_RELATIVE As String = "IT - Documents\05 - Onboarding, Offboarding and Replacement Devices\Onboarding\New Hire IT What is needed.xlsm"
Private Const TEMPLATE_FILE As String = "orientation_packet_template.pdf"
Private Const LOCATIONS_FILE As String = "Locations and Phone numbers.ods"
Private Const OUTPUT_RELATIVE As String = "IT Onboarding - Documents"   ' packets go in <this folder>\<start date>\
Private Const DATE_FOLDER_FORMAT As String = "yyyy-mm-dd"        ' start-date folder name, e.g. 2026-11-30
Private Const LOG_FILE As String = "PDF automation log.txt"       ' used by FillUpcomingPDFsQuiet

' ---- AUTOMATIC RUNS (FillUpcomingPDFs) ----
Private Const ONBOARD_SHEET As String = "Onboarding"
Private Const COL_DATE As String = "A"            ' start date
Private Const COL_STATUS As String = "B"          ' status
Private Const AUTO_STATUS As String = "starting on time"
Private Const AUTO_DAYS_AHEAD As Long = 14        ' make packets for start dates from today up to this many days ahead
' ---- ROLES WORKBOOK LAYOUT ----
Private Const ROLES_SHEET As String = "New Hire"   ' tab name in the roles workbook
Private Const FIRST_ROLE_ROW As Long = 4           ' row 3 is the header row
Private Const ACCOUNTS_COL As Long = 3             ' C = Account Needs
Private Const EQUIP_COL As Long = 5                ' E = Equipment needed
Private Const DEPT_COL As Long = 2                 ' B = Department (used as a fallback match, e.g. "CNA")
Private Const ABBREV_HEADER As String = "Abbreviation" ' roles-sheet column header for job abbreviations
                                                     ' (one cell can hold several, comma-separated)
' ---- LOCATIONS WORKBOOK ----
Private Const LOC_SHEET As String = ""             ' tab name, "" = first tab
Private Const LOC_NAME_COL As Long = 1             ' A = full location name
Private Const LOC_CODE_COL As Long = 3             ' C = abbreviation used in the main sheet
Private Const REMOTE_BRANCHES As String = "RMT;REMOTE"  ' codes that mean a remote start; separate with ;
Private Const REMOTE_TEXT As String = "Contoso Health"   ' what Branch Location says for a remote start
Private Const BRANCH_ALIASES As String = "NORTHSIDE=NTH;SUMMIT=SMT"  ' main-sheet code = locations code; separate pairs with ;
' Branches whose packet name isn't their legal name in the locations file (code=name to print; separate with ;)
Private Const BRANCH_NAME_OVERRIDES As String = "SMT=Contoso Health of Summit"
Private Const ROLE_ALIASES As String = "SW=Social Worker;HCC=Health Care Consultant;CNA=Certified Nursing Assistant;LPN=Licensed Practical Nurse;Triage RN=RN Triage;" & _
    "DBD=Regional Director of Business Development;RDBD=Regional Director of Business Development;" & _
    "Director of Business Development=Regional Director of Business Development;" & _
    "DCO=Regional Director of Clinical Operations;RDCO=Regional Director of Clinical Operations;" & _
    "Director of Clinical Operations=Regional Director of Clinical Operations;" & _
    "Director of Clinical Ops=Regional Director of Clinical Operations;Regional Director of Clinical Ops=Regional Director of Clinical Operations;" & _
    "Sales Recruiter=Recruiter;Contract Recruiter=Recruiter"
' What the Position line on the packet says for these (so a DBD isn't labelled "Regional")
Private Const POSITION_TITLES As String = "DBD=Director of Business Development;RDBD=Regional Director of Business Development;" & _
    "Director of Business Development=Director of Business Development;" & _
    "DCO=Director of Clinical Operations;RDCO=Regional Director of Clinical Operations;" & _
    "Director of Clinical Operations=Director of Clinical Operations;Director of Clinical Ops=Director of Clinical Operations;" & _
    "Sales Recruiter=Sales Recruiter;Contract Recruiter=Contract Recruiter"
Private Const SKIP_ITEM As String = "<skip>"        ' marks roles-sheet items with no checkbox

' ---- loaded once per run ----
Private m_roleDict As Object, m_deptCount As Object, m_branchDict As Object, m_acro As Object, m_quiet As Boolean
Private m_base As String, m_root As String

' ---- MAIN SHEET COLUMNS ----
' Set these to the column letter that holds each value, or leave "" to skip that field.
Private Const COL_FIRST As String = "C"       ' first name
Private Const COL_LAST As String = "D"        ' last name
Private Const COL_ROLE As String = "G"        ' job
Private Const COL_EMAIL As String = "L"       ' employee email
Private Const COL_USERID As String = "N"      ' employee / user ID
Private Const COL_BRANCH As String = "E"      ' branch code, looked up in the locations workbook

' ---- DETAILS FOR TICKED ITEMS ----
' Each line: PDF field, main-sheet column letter, checkbox that must be ticked for it to fill.
' The middle spot can be a column letter ("M") or part of a header name ("Training");
' a header name is looked up in the top 5 rows of the main sheet. "" = not set up yet, skipped.
' Start it with = to always use that exact text instead, e.g. "=You will receive an invite via email".
' Leave the last spot "" to fill the field for every employee.
Private Function DetailMap() As Variant
    DetailMap = Array( _
        Array("provided_number", "Q", "phone_charger"), _
        Array("phone_pin", "N", "phone_charger"), _
        Array("prod_id", "N", "PointOfCare_box"), _
        Array("training_id", "O", "PointOfCare_box"), _
        Array("setup_code", "", "PointOfCare_box"), _
        Array("user_email_provided", "L", "EHR_R2_box"), _
        Array("temp_pass", "=ChangeMe!123", "EHR_R2_box"), _
        Array("eRx_username", "J", "eRx_box"), _
        Array("eRx_password", "K", "eRx_box"), _
        Array("users_email", "L", "dme_box"), _
        Array("invite", "=You will receive an invite via email", "otc_box") _
    )
End Function

' =====================================================================
'  FillPDFForm       - select one row or a whole group of rows and run it.
'                      One packet per person, saved in a folder named after
'                      their start date (column A).
'  FillUpcomingPDFs  - no selection needed: makes packets for everyone on the
'                      Onboarding tab who is "starting on time", starts within
'                      the next AUTO_DAYS_AHEAD days, has an email and user ID,
'                      and doesn't have a packet yet. Safe to run every day.
'  Existing packets are never duplicated: they're skipped (or, when you run
'  FillPDFForm yourself, you can choose to recreate them).
' =====================================================================
Sub FillPDFForm()
    Dim rowList As Collection, cell As Range, rng As Range
    Set rowList = New Collection
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection.EntireRow, ActiveSheet.UsedRange, ActiveSheet.Columns(1))
    If Not rng Is Nothing Then
        For Each cell In rng.Cells
            If cell.Row > 1 And Not cell.EntireRow.Hidden Then rowList.Add cell.Row
        Next cell
    End If
    If rowList.Count = 0 Then
        MsgBox "Select a cell in one or more employee rows first.", vbExclamation
        Exit Sub
    End If
    RunPackets ActiveSheet, rowList, False
End Sub

Sub FillUpcomingPDFs()
    RunPackets Nothing, Nothing, True
End Sub

' Same as FillUpcomingPDFs, but writes to the log file instead of showing pop-ups
' (for a scheduled run when nobody is at the computer)
Sub FillUpcomingPDFsQuiet()
    m_quiet = True
    RunPackets Nothing, Nothing, True
    m_quiet = False
End Sub

Private Sub RunPackets(wsMain As Worksheet, rowList As Collection, autoMode As Boolean)
    Dim r As Variant, i As Long, existing As Long, overwrite As Boolean, stepName As String
    Dim made As String, skipped As String, problems As String, nMade As Long, result As Long, note As String
    Dim lastRow As Long, startDate As Variant, target As String

    On Error GoTo Fail
    stepName = "finding the automation folder"
    If BaseFolder() = "" Then GoTo Done

    ' Automatic mode: pick the rows ourselves
    If autoMode Then
        Set wsMain = FindSheet(ThisWorkbook, ONBOARD_SHEET)
        If wsMain Is Nothing Then Err.Raise vbObjectError + 20, , "No '" & ONBOARD_SHEET & "' tab in this workbook."
        Set rowList = New Collection
        lastRow = wsMain.Cells(wsMain.Rows.Count, COL_FIRST).End(xlUp).Row
        For i = 2 To lastRow
            startDate = wsMain.Range(COL_DATE & i).Value
            If IsDate(startDate) Then
                If CDate(startDate) >= Date And CDate(startDate) <= Date + AUTO_DAYS_AHEAD _
                   And InStr(1, CStr(wsMain.Range(COL_STATUS & i).Value), AUTO_STATUS, vbTextCompare) > 0 Then
                    If CellText(wsMain, COL_EMAIL, i) = "" Or CellText(wsMain, COL_USERID, i) = "" Then
                        skipped = skipped & vbCrLf & "  - " & RowName(wsMain, i) & ": not ready (needs email and user ID)"
                    ElseIf Not PacketExists(wsMain, CLng(i)) Then
                        rowList.Add i
                    End If
                End If
            End If
        Next i
        If rowList.Count = 0 Then
            Report "No new packets needed." & IIf(skipped <> "", vbCrLf & vbCrLf & "Waiting on info:" & skipped, ""), vbInformation
            GoTo Done
        End If
    Else
        ' Ask once what to do with packets that already exist
        For Each r In rowList
            If PacketExists(wsMain, CLng(r)) Then existing = existing + 1
        Next r
        If existing > 0 Then
            Select Case MsgBox(existing & " of the selected people already have a packet." & vbCrLf & vbCrLf & _
                               "Yes = make them again (replaces the old file)" & vbCrLf & _
                               "No = skip them, only make the missing ones" & vbCrLf & _
                               "Cancel = stop", vbYesNoCancel + vbQuestion + vbDefaultButton2, "FillPDFForm")
                Case vbYes: overwrite = True
                Case vbCancel: GoTo Done
            End Select
        End If
    End If

    stepName = "reading the roles and locations workbooks"
    LoadLookups
    stepName = "starting Acrobat"
    Set m_acro = CreateObject("AcroExch.App")

    For Each r In rowList
        stepName = "making the packet for row " & r
        result = MakePacket(wsMain, CLng(r), overwrite, note)
        Select Case result
            Case 1: nMade = nMade + 1: made = made & vbCrLf & "  - " & note
            Case 0: skipped = skipped & vbCrLf & "  - " & note
            Case Else: problems = problems & vbCrLf & "  - " & note
        End Select
    Next r

    Report IIf(nMade > 0, "Packets created (" & nMade & "):" & made, "No packets were created.") & _
           IIf(problems <> "", vbCrLf & vbCrLf & "Check these:" & problems, "") & _
           IIf(skipped <> "", vbCrLf & vbCrLf & "Skipped:" & skipped, ""), _
           IIf(problems <> "", vbExclamation, vbInformation)

Done:
    On Error Resume Next
    If Not m_acro Is Nothing Then
        If m_acro.GetNumAVDocs = 0 Then m_acro.Exit
    End If
    Set m_acro = Nothing
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Report "Error " & Err.Number & " while " & stepName & ":" & vbCrLf & vbCrLf & Err.Description, vbCritical
    Resume Done
End Sub

' Makes one packet. Returns 1 = created, 0 = skipped, -1 = problem. note gets the line for the summary.
Private Function MakePacket(wsMain As Worksheet, r As Long, overwrite As Boolean, ByRef note As String) As Long
    Dim firstName As String, lastName As String, currentRole As String, who As String
    Dim matchedKey As String, ambiguous As String, cand As Variant, roleInfo As Variant
    Dim PDDoc As Object, JSO As Object, docOpen As Boolean, newFilePath As String
    Dim positionText As String, branch As String, listText As String, missing As String
    Dim items() As String, itemName As String, fieldName As String, j As Long, pass As Long
    Dim checked As Object, d As Variant, detailVal As String, colSpec As String, colLetter As String
    Dim blanks As String, warn As String

    On Error GoTo RowFail
    firstName = Trim$(CStr(wsMain.Range(COL_FIRST & r).Value))
    lastName = Trim$(CStr(wsMain.Range(COL_LAST & r).Value))
    currentRole = Trim$(CStr(wsMain.Range(COL_ROLE & r).Value))
    who = Trim$(firstName & " " & lastName)
    If who = "" Then note = "Row " & r & ": no name": MakePacket = 0: Exit Function
    who = who & " (row " & r & ")"

    newFilePath = PacketPath(wsMain, r)
    If FileExistsQ(newFilePath) And Not overwrite Then
        note = who & ": already has a packet": MakePacket = 0: Exit Function
    End If

    ' ---- job ----
    For Each cand In RoleCandidates(currentRole)
        If Len(cand) > 0 Then
            If m_roleDict.Exists(CStr(cand)) Then matchedKey = CStr(cand): Exit For
            If ambiguous = "" And m_deptCount.Exists(CStr(cand)) Then ambiguous = CStr(cand)
        End If
    Next cand
    If matchedKey = "" Then
        For Each cand In RoleCandidates(currentRole)
            If Len(cand) > 0 Then matchedKey = WordOrderMatch(m_roleDict, CStr(cand))
            If matchedKey <> "" Then Exit For
        Next cand
    End If
    If matchedKey = "" Then
        If ambiguous <> "" Then
            note = who & ": job '" & currentRole & "' matches more than one job - add it to ROLE_ALIASES or the Abbreviation column"
        Else
            note = who & ": job '" & currentRole & "' not found - add it to ROLE_ALIASES or the Abbreviation column"
        End If
        MakePacket = -1: Exit Function
    End If
    roleInfo = m_roleDict(matchedKey)

    ' ---- folder for the start date ----
    MakeFolders Left$(newFilePath, InStrRev(newFilePath, "\") - 1)

    ' ---- fill the template ----
    Set PDDoc = CreateObject("AcroExch.PDDoc")
    If Not PDDoc.Open(TEMPLATE_PATH) Then Err.Raise vbObjectError + 1, , "Could not open the PDF template: " & TEMPLATE_PATH
    docOpen = True
    Set JSO = PDDoc.GetJSObject

    positionText = PositionTitle(currentRole, CStr(roleInfo(2)))
    FillText JSO, "employee_name", firstName & " " & lastName, missing
    FillText JSO, "position", positionText, missing
    FillText JSO, "user_id", CellDisplay(wsMain, COL_USERID, r), missing
    FillText JSO, "employee_email", CellDisplay(wsMain, COL_EMAIL, r), missing

    branch = CellText(wsMain, COL_BRANCH, r)
    If IsRemoteBranch(branch) Then
        FillText JSO, "branch_location", REMOTE_TEXT, missing
    ElseIf branch <> "" Then
        If LookupBranch(m_branchDict, branch) <> "" Then
            FillText JSO, "branch_location", LookupBranch(m_branchDict, branch), missing
        Else
            blanks = blanks & ", branch '" & branch & "' not in locations file"
        End If
    End If

    ' checkboxes - software (Account Needs) then equipment
    Set checked = CreateObject("Scripting.Dictionary"): checked.CompareMode = vbTextCompare
    For pass = 1 To 2
        If pass = 1 Then listText = CStr(roleInfo(1)) Else listText = CStr(roleInfo(3))
        listText = Replace(Replace(Replace(Replace(Replace(listText, ";", ","), vbCr, ","), vbLf, ","), "/", ","), "&", ",")
        items = Split(listText, ",")
        For j = LBound(items) To UBound(items)
            itemName = Trim$(items(j))
            If Len(itemName) > 0 Then
                fieldName = MapItemToField(itemName)
                If fieldName <> "" And fieldName <> SKIP_ITEM Then
                    If CheckPdfBox(JSO, fieldName) Then checked(fieldName) = True
                End If
            End If
        Next j
    Next pass

    ' Devices actually listed for this person (P, R, T): a laptop serial ticks Laptop,
    ' a 15-digit IMEI ticks Phone (column P) or Tablet (R / T)
    Dim dc As Variant, dk As String
    For Each dc In Array("P", "R", "T")
        dk = DeviceKey(wsMain.Range(dc & r).Value)
        If Len(dk) >= 5 And dk Like "*[0-9]*" Then
            If Not dk Like "*[!0-9]*" Then
                If Len(dk) = 15 Then
                    fieldName = IIf(dc = "P", "phone_charger", "tablet_charger")
                    If CheckPdfBox(JSO, fieldName) Then checked(fieldName) = True
                End If
            Else
                ' Keyboard / monitors come from the job's Equipment in the roles sheet, not from here
                If CheckPdfBox(JSO, "laptop_charger") Then checked("laptop_charger") = True
            End If
        End If
    Next dc

    ' details for ticked boxes
    For Each d In DetailMap()
        colSpec = CStr(d(1))
        If colSpec <> "" Then
            If CStr(d(2)) = "" Or checked.Exists(CStr(d(2))) Then
                If Left$(colSpec, 1) = "=" Then
                    FillText JSO, CStr(d(0)), Mid$(colSpec, 2), missing
                Else
                    colLetter = ResolveColumn(wsMain, colSpec)
                    If colLetter <> "" Then
                        detailVal = CellDisplay(wsMain, colLetter, r)
                        If detailVal = "" Then
                            blanks = blanks & ", " & d(0) & " (col " & colLetter & ")"
                        Else
                            FillText JSO, CStr(d(0)), detailVal, missing
                        End If
                    End If
                End If
            End If
        End If
    Next d

    If Not PDDoc.Save(1, newFilePath) Then Err.Raise vbObjectError + 2, , "Could not save " & newFilePath & " - is it open?"
    PDDoc.Close: docOpen = False

    note = who & " - " & positionText & "  ->  " & Mid$(newFilePath, InStrRev(newFilePath, "\", InStrRev(newFilePath, "\") - 1) + 1)
    If missing <> "" Then warn = warn & "; fields not in template:" & Replace(missing, vbCrLf & "  - ", " ")
    If blanks <> "" Then warn = warn & "; missing info: " & Mid$(blanks, 3)
    If warn <> "" Then note = note & vbCrLf & "      ! " & Mid$(warn, 3)
    MakePacket = 1
    Exit Function

RowFail:
    note = who & ": error - " & Err.Description
    MakePacket = -1
    On Error Resume Next
    If docOpen Then PDDoc.Close
End Function

' Reads the roles and locations workbooks once per run
Private Sub LoadLookups()
    Dim extWB As Workbook, wsRoles As Worksheet, openedHere As Boolean, lastRow As Long, i As Long, a As Long
    Dim roleData As Variant, roleKey As String, abbrevs() As String, hdr As Range, abbrevCol As Long
    Dim deptDict As Object, dept As String, k As Variant

    Set m_roleDict = CreateObject("Scripting.Dictionary"): m_roleDict.CompareMode = vbTextCompare
    Set deptDict = CreateObject("Scripting.Dictionary"): deptDict.CompareMode = vbTextCompare
    Set m_deptCount = CreateObject("Scripting.Dictionary"): m_deptCount.CompareMode = vbTextCompare

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    Set extWB = Workbooks(ROLES_FILE)
    On Error GoTo 0
    If extWB Is Nothing Then
        If Dir(ROLES_PATH) = "" Then Err.Raise vbObjectError + 21, , "Roles workbook not found: " & ROLES_PATH
        Set extWB = Workbooks.Open(ROLES_PATH, ReadOnly:=True)
        openedHere = True
    End If

    Set wsRoles = FindSheet(extWB, ROLES_SHEET)
    If wsRoles Is Nothing Then Err.Raise vbObjectError + 3, , "No tab named '" & ROLES_SHEET & "' in " & extWB.Name & "." & SheetList(extWB)
    lastRow = wsRoles.Cells(wsRoles.Rows.Count, "A").End(xlUp).Row
    Set hdr = FindHeader(wsRoles, ABBREV_HEADER)
    If Not hdr Is Nothing Then abbrevCol = hdr.Column

    For i = FIRST_ROLE_ROW To lastRow
        ' (0) = abbreviation, (1) = software, (2) = full job title, (3) = equipment
        roleData = Array("", CStr(wsRoles.Cells(i, ACCOUNTS_COL).Value), _
                         Trim$(CStr(wsRoles.Cells(i, 1).Value)), CStr(wsRoles.Cells(i, EQUIP_COL).Value))
        If abbrevCol > 0 Then roleData(0) = Trim$(CStr(wsRoles.Cells(i, abbrevCol).Value))

        roleKey = roleData(2)
        If Len(roleKey) > 0 And Not m_roleDict.Exists(roleKey) Then m_roleDict.Add roleKey, roleData
        abbrevs = Split(Replace(CStr(roleData(0)), ";", ","), ",")
        For a = LBound(abbrevs) To UBound(abbrevs)
            roleKey = Trim$(abbrevs(a))
            If Len(roleKey) > 0 And Not m_roleDict.Exists(roleKey) Then m_roleDict.Add roleKey, roleData
        Next a

        dept = Trim$(CStr(wsRoles.Cells(i, DEPT_COL).Value))
        If Len(dept) > 0 And Len(roleData(2)) > 0 Then
            If deptDict.Exists(dept) Then
                m_deptCount(dept) = m_deptCount(dept) + 1
            Else
                deptDict.Add dept, roleData
                m_deptCount(dept) = 1
            End If
        End If
    Next i
    For Each k In deptDict.Keys
        If m_deptCount(k) = 1 And Not m_roleDict.Exists(k) Then m_roleDict.Add k, deptDict(k)
    Next k

    If openedHere Then extWB.Close SaveChanges:=False
    Application.EnableEvents = True

    Set m_branchDict = LoadBranches()
End Sub

' <output>\<start date>\First_Last_Packet.pdf
Private Function PacketPath(wsMain As Worksheet, r As Long) As String
    Dim v As Variant, sub1 As String
    v = wsMain.Range(COL_DATE & r).Value
    If IsDate(v) Then sub1 = Format$(CDate(v), DATE_FOLDER_FORMAT) Else sub1 = "No start date"
    PacketPath = OUTPUT_FOLDER & sub1 & "\" & _
                 CleanFileName(Trim$(CStr(wsMain.Range(COL_FIRST & r).Value)) & "_" & Trim$(CStr(wsMain.Range(COL_LAST & r).Value))) & _
                 "_Packet.pdf"
End Function

Private Function PacketExists(wsMain As Worksheet, r As Long) As Boolean
    PacketExists = FileExistsQ(PacketPath(wsMain, r))
End Function

Private Function FileExistsQ(p As String) As Boolean
    FileExistsQ = CreateObject("Scripting.FileSystemObject").FileExists(p)
End Function

' Creates a folder and any missing parent folders
Private Sub MakeFolders(ByVal p As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(p) Then Exit Sub
    MakeFolders fso.GetParentFolderName(p)
    fso.CreateFolder p
End Sub

Private Function RowName(ws As Worksheet, r As Long) As String
    RowName = Trim$(ws.Range(COL_FIRST & r).Value & " " & ws.Range(COL_LAST & r).Value) & " (row " & r & ")"
End Function

' Pop-up normally; appended to the log file during a quiet (scheduled) run
Private Sub Report(ByVal msg As String, ByVal icon As VbMsgBoxStyle)
    Dim f As Integer
    If m_quiet Then
        On Error Resume Next
        f = FreeFile
        Open IIf(m_base <> "", m_base, Environ$("TEMP")) & "\" & LOG_FILE For Append As #f
        Print #f, String(60, "-")
        Print #f, Format$(Now, "yyyy-mm-dd hh:nn") & "  (" & Environ$("USERNAME") & ")"
        Print #f, msg
        Close #f
    Else
        MsgBox msg, icon, "FillPDFForm"
    End If
End Sub

' ---- shared folder: found per person, so everyone can run it ----
' Looks for BASE_RELATIVE inside the person's OneDrive (work), OneDrive, or synced
' SharePoint folders. Returns "" (after explaining) if it can't be found.
Private Function BaseFolder() As String
    Dim found As String, c As Variant, tried As String, fso As Object
    If m_base <> "" Then BaseFolder = m_base: Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each c In Array(Environ$("OneDriveCommercial"), Environ$("OneDrive"), _
                        Environ$("USERPROFILE") & "\" & ORG_SYNC_FOLDER, Environ$("USERPROFILE"))
        If CStr(c) <> "" Then
            tried = tried & vbCrLf & "  " & c & "\" & BASE_RELATIVE
            If fso.FolderExists(c & "\" & BASE_RELATIVE) Then found = c & "\" & BASE_RELATIVE: m_root = c: Exit For
        End If
    Next c
    If found = "" Then
        Report "Couldn't find the automation folder. Looked in:" & tried & vbCrLf & vbCrLf & _
               "Sync the SharePoint folder (or 'Add shortcut to My files') and check BASE_RELATIVE at the top of the module.", vbExclamation
    End If
    m_base = found
    BaseFolder = found
End Function

Private Function ROLES_PATH() As String
    ROLES_PATH = Environ$("USERPROFILE") & "\" & ORG_SYNC_FOLDER & "\" & ROLES_RELATIVE
End Function

Private Function TEMPLATE_PATH() As String
    TEMPLATE_PATH = BaseFolder() & "\" & TEMPLATE_FILE
End Function

Private Function LOCATIONS_PATH() As String
    LOCATIONS_PATH = BaseFolder() & "\" & LOCATIONS_FILE
End Function

Private Function OUTPUT_FOLDER() As String
    If BaseFolder() = "" Then Exit Function
    OUTPUT_FOLDER = m_root & "\" & OUTPUT_RELATIVE & "\"     ' same OneDrive/SharePoint root as BASE_RELATIVE
End Function

' What the packet's Position line says. Keeps the title typed in the sheet ("Contract Recruiter",
' "PRN Social Worker") and only expands abbreviations ("PRN SW" -> "PRN Social Worker").
Private Function PositionTitle(typed As String, rolesTitle As String) As String
    Dim s As String, noNote As String, noPrn As String, prefix As String, base As String, w As Variant
    s = Trim$(typed)
    noNote = s
    If InStr(noNote, " - ") > 0 Then noNote = Trim$(Left$(noNote, InStr(noNote, " - ") - 1))

    ' Remember PRN / Part Time so it stays on the packet
    If InStr(1, " " & Replace(noNote, "-", " ") & " ", " PRN ", vbTextCompare) > 0 Or InStr(1, noNote, "(PRN)", vbTextCompare) > 0 Then
        prefix = "PRN "
    ElseIf InStr(1, noNote, "Part Time", vbTextCompare) > 0 Or InStr(1, noNote, "Part-Time", vbTextCompare) > 0 Then
        prefix = "Part Time "
    End If
    noPrn = " " & Replace(noNote, "PRN-", "PRN ", 1, -1, vbTextCompare) & " "
    For Each w In Array("(PRN)", "PRN", "Part Time", "Part-Time")
        noPrn = Replace(noPrn, " " & w & " ", " ", 1, -1, vbTextCompare)
    Next w
    noPrn = Application.WorksheetFunction.Trim(noPrn)

    base = PairLookup(POSITION_TITLES, noPrn)                     ' listed spelling, e.g. DBD
    If base = "" Then
        If InStr(noPrn, " ") = 0 Then                             ' one word = abbreviation (SW, CNA, RNCM)
            base = rolesTitle
        Else
            base = noPrn                                          ' full title as typed (Contract Recruiter)
        End If
    End If
    If base = "" Then base = rolesTitle
    PositionTitle = prefix & base
End Function

' "KEY=Value;KEY2=Value2" lookup, case-insensitive; "" if not listed
Private Function PairLookup(ByVal list As String, ByVal key As String) As String
    Dim p As Variant, parts() As String
    For Each p In Split(list, ";")
        parts = Split(CStr(p), "=")
        If UBound(parts) = 1 Then
            If StrComp(Trim$(parts(0)), Trim$(key), vbTextCompare) = 0 Then PairLookup = Trim$(parts(1)): Exit Function
        End If
    Next p
End Function

' Translates the names used in the roles sheet into the template's checkbox field names.
' Matching ignores case, spaces and punctuation, so "EHR - R2", "ehr r2" and "EHR" all work.
Private Function MapItemToField(ByVal itemName As String) As String
    Static map As Object
    If map Is Nothing Then
        Set map = CreateObject("Scripting.Dictionary")
        ' Items in the roles sheet that have no checkbox on the packet - ignored quietly
        AddAliases map, SKIP_ITEM, "relias", "knox", "dialpad", "zendesk", "ehr analytics", "ehr ac", "plotador", "badge", _
                   "office365", "office 365", "**indicate via form", "indicate via form", "n/a", "none"

        AddAliases map, "phone_charger", "phone", "phone + charger", "cell phone", "phone_charger"
        AddAliases map, "tablet_charger", "tablet", "tablet + charger", "ipad", "tablet_charger"
        AddAliases map, "keyboard", "keyboard"
        AddAliases map, "laptop_charger", "laptop", "laptop + charger", "computer", "laptop_charger"
        AddAliases map, "monitors", "monitors", "monitor", "two monitors", "mouse", "headset", _
                   "usb headset", "two hdmi", "hdmi", "usbc hub", "usb-c hub"
        AddAliases map, "PointOfCare_box", "PointOfCare", "point care", "PointOfCare_box"
        AddAliases map, "EHR_R2_box", "ehr", "ehr r2", "ehr - r2", "EHR_R2_box"
        AddAliases map, "eRx_box", "eRx", "eRx", "eRx_box"
        AddAliases map, "nVoq_box", "nvoq", "nVoq_box"
        AddAliases map, "Forcura_Box", "forcura", "forcura - mobile", "forcura - office", "Forcura_Box"
        AddAliases map, "Vitalis_Box", "vitalis", "vitalis vantage", "capstonecare", "capstone", "Vitalis_Box"
        AddAliases map, "dme_box", "dme", "dme track", "dmetrack", "dme_box"
        AddAliases map, "otc_box", "on the clock", "otc", "ontheclock", "otc_box"
    End If

    Dim k As String
    k = NormalizeKey(itemName)
    If map.Exists(k) Then MapItemToField = map(k): Exit Function

    ' Not an exact match - look for key words ("Dell Laptop", "Monitors (2)", "Wireless Keyboard")
    If InStr(k, "laptop") > 0 Then
        MapItemToField = "laptop_charger"
    ElseIf InStr(k, "monitor") > 0 Or InStr(k, "headset") > 0 Or InStr(k, "mouse") > 0 Then
        MapItemToField = "monitors"
    ElseIf InStr(k, "keyboard") > 0 Then
        MapItemToField = "keyboard"
    End If
End Function

Private Sub AddAliases(map As Object, fieldName As String, ParamArray aliases() As Variant)
    Dim a As Variant, k As String
    For Each a In aliases
        k = NormalizeKey(CStr(a))
        If Not map.Exists(k) Then map.Add k, fieldName
    Next a
End Sub

' Lowercase, letters and digits only
Private Function NormalizeKey(ByVal s As String) As String
    Dim i As Long, ch As String, outStr As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then outStr = outStr & ch
    Next i
    NormalizeKey = outStr
End Function

' Turns "M" into "M", or finds the column whose header (rows 1-5) contains the text, e.g. "Training"
Private Function ResolveColumn(ws As Worksheet, spec As String) As String
    Dim c As Range
    If spec Like "[A-Za-z]" Or spec Like "[A-Za-z][A-Za-z]" Or spec Like "[A-Za-z][A-Za-z][A-Za-z]" Then
        ResolveColumn = UCase$(spec)
        Exit Function
    End If
    Set c = FindHeader(ws, spec)
    If Not c Is Nothing Then ResolveColumn = Split(c.Address(True, False), "$")(0)
End Function

Private Function FindHeader(ws As Worksheet, spec As String) As Range
    Dim rw As Long, col As Long, lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For rw = 1 To 5
        If ws.Cells(rw, ws.Columns.Count).End(xlToLeft).Column > lastCol Then lastCol = ws.Cells(rw, ws.Columns.Count).End(xlToLeft).Column
    Next rw
    For rw = 1 To 5
        For col = 1 To lastCol
            If InStr(1, CStr(ws.Cells(rw, col).Text), spec, vbTextCompare) > 0 Then
                Set FindHeader = ws.Cells(rw, col)
                Exit Function
            End If
        Next col
    Next rw
End Function

Private Function HeaderText(ws As Worksheet, spec As String) As String
    Dim c As Range
    Set c = FindHeader(ws, spec)
    If Not c Is Nothing Then HeaderText = Trim$(c.Text)
End Function

' Returns the cell as it's displayed (keeps phone formatting and leading zeros)
Private Function CellDisplay(ws As Worksheet, colLetter As String, r As Long) As String
    Dim c As Range
    If colLetter = "" Then Exit Function
    Set c = ws.Range(colLetter & r)
    CellDisplay = Trim$(c.Text)
    If Len(CellDisplay) > 0 And Replace(CellDisplay, "#", "") = "" Then CellDisplay = Trim$(CStr(c.Value)) ' column too narrow
End Function

Private Function CellText(ws As Worksheet, colLetter As String, r As Long) As String
    If colLetter = "" Then Exit Function
    CellText = Trim$(CStr(ws.Range(colLetter & r).Value))
End Function

' True for RMT, Remote, "Remote Start", etc.
Private Function IsRemoteBranch(ByVal code As String) As Boolean
    Dim c As Variant
    code = Trim$(code)
    If code = "" Then Exit Function
    For Each c In Split(REMOTE_BRANCHES, ";")
        If Len(Trim$(c)) > 0 Then
            If StrComp(code, Trim$(c), vbTextCompare) = 0 Then IsRemoteBranch = True: Exit Function
        End If
    Next c
    If InStr(1, code, "remote", vbTextCompare) > 0 Then IsRemoteBranch = True
End Function

' Finds a branch by code, then by the aliases at the top, then by its name in column A
Private Function LookupBranch(d As Object, ByVal code As String) As String
    Dim pair As Variant, parts() As String, k As Variant
    If d.Exists(code) Then LookupBranch = d(code): Exit Function

    For Each pair In Split(BRANCH_ALIASES, ";")
        parts = Split(CStr(pair), "=")
        If UBound(parts) = 1 Then
            If StrComp(Trim$(parts(0)), code, vbTextCompare) = 0 Then
                If d.Exists(Trim$(parts(1))) Then LookupBranch = d(Trim$(parts(1))): Exit Function
            End If
        End If
    Next pair

    If d.Exists("name:" & code) Then LookupBranch = d("name:" & code): Exit Function

    If Len(code) >= 4 Then                     ' e.g. "NORTHSIDE" inside "Northside County"
        For Each k In d.Keys
            If Left$(CStr(k), 5) = "name:" Then
                If InStr(1, Mid$(CStr(k), 6), code, vbTextCompare) > 0 Then LookupBranch = d(k): Exit Function
            End If
        Next k
    End If
End Function

'Name overrides - e.g. SMT's legal name is "Northpeak Health Inc" but packets say "Contoso Health of Summit"
Private Sub ApplyNameOverrides(d As Object)
    Dim pair As Variant, k As String, v As String
    For Each pair In Split(BRANCH_NAME_OVERRIDES, ";")
        If InStr(pair, "=") > 0 Then
            k = Trim$(Split(pair, "=")(0)): v = Trim$(Mid$(pair, InStr(pair, "=") + 1))
            If Len(k) > 0 And Len(v) > 0 Then d(k) = v
        End If
    Next pair
End Sub

'Reads the locations workbook into code -> "Contoso Health of <full name>"
Private Function LoadBranches() As Object
    Dim d As Object, wb As Workbook, ws As Worksheet, openedHere As Boolean
    Dim i As Long, lastRow As Long, code As String, fullName As String

    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    Set LoadBranches = d

    On Error Resume Next
    Set wb = Workbooks(Mid$(LOCATIONS_PATH, InStrRev(LOCATIONS_PATH, "\") + 1))
    On Error GoTo Fail
    If wb Is Nothing Then
        If Dir(LOCATIONS_PATH) = "" Then Err.Raise vbObjectError + 4, , "Locations workbook not found:" & vbCrLf & LOCATIONS_PATH
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Set wb = Workbooks.Open(LOCATIONS_PATH, ReadOnly:=True)
        openedHere = True
    End If

    If LOC_SHEET = "" Then
        Set ws = wb.Worksheets(1)
    Else
        Set ws = FindSheet(wb, LOC_SHEET)
        If ws Is Nothing Then Err.Raise vbObjectError + 5, , "No tab named '" & LOC_SHEET & "' in the locations workbook." & SheetList(wb)
    End If

    lastRow = ws.Cells(ws.Rows.Count, LOC_CODE_COL).End(xlUp).Row
    For i = 1 To lastRow
        code = Trim$(CStr(ws.Cells(i, LOC_CODE_COL).Value))
        fullName = Trim$(CStr(ws.Cells(i, LOC_NAME_COL).Value))
        If Len(code) > 0 And Len(fullName) > 0 And Not d.Exists(code) Then
            If LCase$(Left$(fullName, 15)) <> "contoso health" Then fullName = "Contoso Health of " & fullName
            d.Add code, fullName
        End If
        ' Also allow the branch to be found by its name ("Northside", "Lakeview")
        code = Trim$(CStr(ws.Cells(i, LOC_NAME_COL).Value))
        If Len(code) > 0 And Len(fullName) > 0 And Not d.Exists("name:" & code) Then d.Add "name:" & code, fullName
    Next i
    ApplyNameOverrides d

Done:
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then Err.Clear
    Exit Function
Fail:
    Dim msg As String
    msg = Err.Description
    If openedHere Then wb.Close SaveChanges:=False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Err.Raise vbObjectError + 6, , msg
End Function

' Versions of the job to try: as typed, without a " - note", without PRN / part-time words,
' and the full title for a known abbreviation (ROLE_ALIASES). "PRN SW" -> "SW" -> "Social Worker"
Private Function RoleCandidates(ByVal s As String) As Variant
    Dim noNote As String, noPrn As String, w As Variant
    s = Trim$(s)
    noNote = s
    If InStr(noNote, " - ") > 0 Then noNote = Trim$(Left$(noNote, InStr(noNote, " - ") - 1))
    noPrn = " " & Replace(noNote, "PRN-", "PRN ", 1, -1, vbTextCompare) & " "
    For Each w In Array("(PRN)", "PRN", "Part Time", "Part-Time")
        noPrn = Replace(noPrn, " " & w & " ", " ", 1, -1, vbTextCompare)
    Next w
    noPrn = Application.WorksheetFunction.Trim(noPrn)
    RoleCandidates = Array(s, noNote, noPrn, RoleAlias(noNote), RoleAlias(noPrn))
End Function

'Finds a job whose title has exactly the same words in any order. "" if none, or if two different jobs fit.
Private Function WordOrderMatch(d As Object, ByVal s As String) As String
    Dim k As Variant, target As String, hit As String, hitTitle As String, v As Variant
    target = WordKey(s)
    If target = "" Then Exit Function
    For Each k In d.Keys
        If WordKey(CStr(k)) = target Then
            v = d(k)
            If hit = "" Then
                hit = CStr(k): hitTitle = CStr(v(2))
            ElseIf StrComp(CStr(v(2)), hitTitle, vbTextCompare) <> 0 Then
                Exit Function                  ' two different jobs - don't guess
            End If
        End If
    Next k
    WordOrderMatch = hit
End Function

' "RN - Triage" -> "rn triage", "Triage RN" -> "rn triage" (lowercase words, sorted)
Private Function WordKey(ByVal s As String) As String
    Dim i As Long, j As Long, ch As String, clean As String, w() As String, t As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then clean = clean & ch Else clean = clean & " "
    Next i
    clean = Application.WorksheetFunction.Trim(clean)
    If clean = "" Then Exit Function
    w = Split(clean, " ")
    For i = 0 To UBound(w) - 1
        For j = i + 1 To UBound(w)
            If w(j) < w(i) Then t = w(i): w(i) = w(j): w(j) = t
        Next j
    Next i
    WordKey = Join(w, " ")
End Function

' "SW" -> "Social Worker" using ROLE_ALIASES; "" if it isn't listed
Private Function RoleAlias(ByVal s As String) As String
    Dim p As Variant, parts() As String
    For Each p In Split(ROLE_ALIASES, ";")
        parts = Split(CStr(p), "=")
        If UBound(parts) = 1 Then
            If StrComp(Trim$(parts(0)), Trim$(s), vbTextCompare) = 0 Then RoleAlias = Trim$(parts(1)): Exit Function
        End If
    Next p
End Function

' Finds a worksheet by name, ignoring case and extra spaces. Returns Nothing if not found.
Private Function FindSheet(wb As Workbook, sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(Trim$(ws.Name), Trim$(sheetName), vbTextCompare) = 0 Then
            Set FindSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function SheetList(wb As Workbook) As String
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        SheetList = SheetList & vbCrLf & "  - '" & ws.Name & "'"
    Next ws
End Function

' Returns the PDF field object, or Nothing if the field doesn't exist
Private Function GetPdfField(JSO As Object, fieldName As String) As Object
    Dim f As Object
    On Error Resume Next
    Set f = JSO.getField(fieldName)   ' errors (Null result) when field is missing
    If Err.Number = 0 Then Set GetPdfField = f
    On Error GoTo 0
End Function

Private Sub FillText(JSO As Object, fieldName As String, txt As String, ByRef missing As String)
    Dim f As Object
    Set f = GetPdfField(JSO, fieldName)
    If f Is Nothing Then
        missing = missing & vbCrLf & "  - " & fieldName
    Else
        f.Value = txt
    End If
End Sub

' Ticks a checkbox regardless of its export value ("Yes", "On", etc.)
Private Function CheckPdfBox(JSO As Object, fieldName As String) As Boolean
    Dim f As Object
    Set f = GetPdfField(JSO, fieldName)
    If f Is Nothing Then Exit Function
    f.checkThisBox 0, True
    CheckPdfBox = True
End Function

' "HLTCKX3 - Dell - Inspiron 16 5630" -> "HLTCKX3"; IMEIs stay as their 15 digits
Private Function DeviceKey(v As Variant) As String
    Dim s As String, i As Long, ch As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbDecimal Then
        s = Format$(v, "0")
    Else
        s = UCase$(Trim$(CStr(v)))
    End If
    If InStr(s, " - ") > 0 Then s = Left$(s, InStr(s, " - ") - 1)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z0-9]" Then DeviceKey = DeviceKey & ch
    Next i
End Function

Private Function CleanFileName(s As String) As String
    Dim badChars As Variant, c As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each c In badChars
        s = Replace(s, c, "")
    Next c
    CleanFileName = Trim$(s)
End Function
