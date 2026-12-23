Attribute VB_Name = "AssetSync"
Option Explicit

' =====================================================================
'  SyncAssets - run it from either tab of the New Hire IT workbook:
'     Onboarding ............ select one or more new-hire rows
'     Replacement Devices ... select one or more replacement rows
'  Each phone/tablet IMEI or laptop serial is looked up in the Asset
'  workbook's Master tab and assigned:
'     Device Name, Platform, Device Type, Status, Location, Assigned User,
'     Last Modified - plus a Check-out line on the Custody Log tab.
'
'  Rules
'   - In Office - Unused ............ assigned
'   - In Use, same email ............ nothing changes (safe to re-run)
'   - In Use, Device Name is already this person's -> Assigned User etc. corrected
'   - In Use by someone else ........ asks before replacing (No is the default)
'   - Not in Master ................. asks, then adds a new row
'   - Any other status .............. left alone, listed in the summary
'  Location is only written when the row has one.
'  Onboarding columns: P = phone, R = tablet (or laptop serial), T = laptop serial.
'
'  ReceiveDevices - scan returned devices: set to In Office - Unused and clear
'  the Device Name and Assigned User (asks first unless Termed - With Manager).
'
'  Every change is written to a CSV audit log in the IT Team "Change Logs" folder.
' =====================================================================

' ---- ASSET WORKBOOK ----
Private Const ASSET_RELATIVE As String = "IT - Documents\02 - Assets & Devices\Asset_Tracker.xlsm"   ' under each person's synced "Contoso Health" folder
Private Const ASSET_SHEET As String = "Master"
Private Const LOG_SHEET As String = "Custody Log"
Private Const ASSET_PASSWORD As String = ""   ' Master tab's protection password ("" = ask each time)
' Master columns are found by their header in row 1 each run, so moving or adding
' columns doesn't break the macro. Optional ones are skipped when the header isn't there.
Private A_IMEI As Long        ' "Serial Number / IMEI"   (required)
Private A_NAME As Long        ' "Device Name"            (required)
Private A_TYPE As Long        ' "Device Type"            (required)
Private A_STATUS As Long      ' "Status"                 (required)
Private A_LOCATION As Long    ' "Location"               (required)
Private A_USER As Long        ' "Assigned User"          (required)
Private A_NOTES As Long       ' "Comments" or "Notes"    (optional - Knox status is read from here)
Private A_PLATFORM As Long    ' "Platform"               (optional)
Private A_MODIFIED As Long    ' "Last Modified"          (optional)
Private A_LASTCOL As Long     ' right-most of these, for copying formatting to a new row

Private Const PLATFORM_SAMSUNG As String = "Knox Android"
Private Const PLATFORM_LAPTOP As String = "Windows"
Private Const NAME_SUFFIX As String = "_Android_"     ' phones/tablets: First.Last_Android_1, _2, ...
Private Const LAPTOP_PREFIX As String = "CH-"         ' laptops: CH-NWD-JJONES
Private Const ST_IN_USE As String = "In Use"
Private Const ST_UNUSED As String = "In Office - Unused"
Private Const LOCATION_ALIASES As String = "NORTHSIDE=NTH"   ' sheet value = Asset location code; separate with ;
Private Const EMAIL_DOMAIN As String = "@contoso.com"
Private Const ST_TERMED_MGR As String = "Termed - With Manager"   ' received devices with this status are cleared without asking
Private Const RECEIVED_LOCATION As String = ""                    ' Location for received devices, e.g. "IT Storage Closet" ("" = leave as is)

' ---- AUDIT LOG ----
' One CSV per run, saved in this folder (found under each person's synced SharePoint libraries)
Private Const ORG_SYNC_FOLDER As String = "Contoso Health"
Private Const AUDIT_RELATIVE As String = "IT - Documents\02 - Assets & Devices\Automations\Change Logs"

' ---- NEW HIRE IT WORKBOOK: Onboarding tab (fixed columns) ----
Private Const ONBOARD_SHEET As String = "Onboarding"
Private Const M_FIRST As String = "C"
Private Const M_LAST As String = "D"
Private Const M_LOCATION As String = "F"       ' "send to"
Private Const M_EMAIL As String = "L"
Private Const M_PHONE_IMEI As String = "P"     ' IMEI Phone
Private Const M_DEVICE2 As String = "R"        ' IMEI Tablet, or laptop serial for a phone + laptop combo
Private Const M_DEVICE3 As String = "T"        ' laptop serial when they get phone + tablet + laptop

' ---- NEW HIRE IT WORKBOOK: Replacement Devices tab (found by the header in row 1) ----
Private Const REPLACE_SHEET As String = "Replacement Devices"
Private Const H_NAME As String = "Name"
Private Const H_DEVICE As String = "Requested Device"
Private Const H_SERIAL As String = "IMEI"         ' matches "IMEI / Serial #"
Private Const H_LOCATION As String = "Location"   ' optional
Private Const H_EMAIL As String = "Email"         ' optional

' ---- shared by SyncAssets and ProcessDevice ----
Private m_wbA As Workbook, m_wsA As Worksheet
Private m_idx As Object, m_dupes As Object, m_tacs As Object, m_emails As Object
Private m_done As String, m_skip As String, m_changed As Long
Private m_log As Collection        ' audit log lines for this run

' ---------------------------------------------------------------------
Sub SyncAssets()
    Dim wsMain As Worksheet, rowList As Collection, r As Variant, openedHere As Boolean
    Dim isReplace As Boolean, stepName As String
    Dim firstName As String, lastName As String, empName As String, email As String, location As String
    Dim cName As Long, cDevice As Long, cSerial As Long, cLoc As Long, cEmail As Long, nameParts As Variant
    Dim typeHint As String, keyVal As Variant, hadDevice As Boolean

    Set wsMain = ActiveSheet
    isReplace = (StrComp(Trim$(wsMain.Name), REPLACE_SHEET, vbTextCompare) = 0)
    If Not isReplace And StrComp(Trim$(wsMain.Name), ONBOARD_SHEET, vbTextCompare) <> 0 Then
        MsgBox "Run this from the " & ONBOARD_SHEET & " or " & REPLACE_SHEET & " tab.", vbExclamation
        Exit Sub
    End If

    If isReplace Then
        cName = HeaderCol(wsMain, H_NAME)
        cDevice = HeaderCol(wsMain, H_DEVICE)
        cSerial = HeaderCol(wsMain, H_SERIAL)
        cLoc = HeaderCol(wsMain, H_LOCATION)
        cEmail = HeaderCol(wsMain, H_EMAIL)
        If cName = 0 Or cSerial = 0 Then
            MsgBox "Couldn't find the '" & H_NAME & "' and '" & H_SERIAL & "' headers in row 1 of " & REPLACE_SHEET & ".", vbExclamation
            Exit Sub
        End If
    End If

    Set rowList = SelectedRows()
    If rowList.Count = 0 Then
        MsgBox "Select a cell in one or more rows first.", vbExclamation
        Exit Sub
    End If

    m_done = "": m_skip = "": m_changed = 0
    Set m_log = New Collection
    On Error GoTo Fail
    stepName = "opening the Asset workbook"
    If Not OpenAssets(m_wbA, m_wsA, openedHere) Then GoTo Done
    stepName = "finding the columns in " & ASSET_SHEET
    If Not MapAssetColumns(m_wsA) Then GoTo Done
    stepName = "unlocking the protected " & ASSET_SHEET & " tab"
    If Not UnlockForMacro(m_wsA) Then GoTo Done
    stepName = "reading " & ASSET_SHEET
    Set m_dupes = CreateObject("Scripting.Dictionary")
    Set m_tacs = CreateObject("Scripting.Dictionary")
    Set m_emails = CreateObject("Scripting.Dictionary"): m_emails.CompareMode = vbTextCompare
    Set m_idx = BuildImeiIndex(m_wsA, m_dupes, m_tacs, m_emails)
    Application.EnableEvents = False          ' we stamp Last Modified ourselves

    For Each r In rowList
        stepName = "processing row " & r
        If isReplace Then
            ' ---- Replacement Devices row ----
            nameParts = SplitName(CStr(wsMain.Cells(r, cName).Value))
            firstName = nameParts(0): lastName = nameParts(1)
            empName = Trim$(firstName & " " & lastName)
            location = ""
            If cLoc > 0 Then location = MapLocation(Trim$(CStr(wsMain.Cells(r, cLoc).Value)))
            typeHint = "Phone"
            If cDevice > 0 Then typeHint = DeviceHint(CStr(wsMain.Cells(r, cDevice).Value))
            keyVal = wsMain.Cells(r, cSerial).Value

            If empName <> "" Then
                email = ""
                If cEmail > 0 Then email = Trim$(CStr(wsMain.Cells(r, cEmail).Value))
                If email = "" Then email = FindEmail(wsMain.Parent, firstName, lastName)
                If email = "" And ImeiKey(keyVal) <> "" Then
                    email = Trim$(InputBox("No email found for " & empName & " in " & ONBOARD_SHEET & " or " & ASSET_SHEET & "." & _
                                           vbCrLf & vbCrLf & "Confirm or correct their email:", "Email for " & empName, _
                                           firstName & "." & lastName & EMAIL_DOMAIN))
                End If
                hadDevice = ProcessDevice(keyVal, typeHint, firstName, lastName, email, location, r)
                If Not hadDevice Then m_skip = m_skip & vbCrLf & "  - " & empName & " (row " & r & "): no IMEI / serial"
            End If
        Else
            ' ---- Onboarding row ----
            firstName = CleanName(wsMain.Range(M_FIRST & r).Value)
            lastName = CleanName(wsMain.Range(M_LAST & r).Value)
            empName = Trim$(firstName & " " & lastName)
            email = Trim$(CStr(wsMain.Range(M_EMAIL & r).Value))
            location = MapLocation(Trim$(CStr(wsMain.Range(M_LOCATION & r).Value)))

            If empName <> "" Then
                ' P = phone, R = tablet (or laptop if it's a serial), T = laptop
                hadDevice = ProcessDevice(wsMain.Range(M_PHONE_IMEI & r).Value, "Phone", firstName, lastName, email, location, r)
                If M_DEVICE2 <> "" Then
                    If ProcessDevice(wsMain.Range(M_DEVICE2 & r).Value, "Tablet", firstName, lastName, email, location, r) Then hadDevice = True
                End If
                If M_DEVICE3 <> "" Then
                    If ProcessDevice(wsMain.Range(M_DEVICE3 & r).Value, "Laptop", firstName, lastName, email, location, r) Then hadDevice = True
                End If
                If Not hadDevice Then m_skip = m_skip & vbCrLf & "  - " & empName & " (row " & r & "): no IMEI or serial in " & M_PHONE_IMEI & ", " & M_DEVICE2 & " or " & M_DEVICE3
            End If
        End If
    Next r

    If m_changed > 0 Then
        stepName = "widening the Last Modified column"
        If A_MODIFIED > 0 Then m_wsA.Columns(A_MODIFIED).AutoFit   ' so the date shows instead of ######
        stepName = "saving the Asset workbook"
        m_wbA.Save
    End If

    stepName = "writing the audit log"
    MsgBox IIf(m_changed > 0, "Updated (" & m_changed & "):" & m_done, "No devices were changed.") & _
           IIf(m_skip <> "", vbCrLf & vbCrLf & "Check these:" & m_skip, "") & _
           WriteAuditLog("Onboarding"), _
           IIf(m_skip <> "", vbExclamation, vbInformation), "SyncAssets"

Done:
    On Error Resume Next
    Application.EnableEvents = True
    If openedHere And Not m_wbA Is Nothing Then m_wbA.Close SaveChanges:=False
    Set m_wbA = Nothing: Set m_wsA = Nothing
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    MsgBox "Error " & Err.Number & " while " & stepName & ":" & vbCrLf & vbCrLf & Err.Description & _
           vbCrLf & vbCrLf & "The Asset workbook was not saved.", vbCritical, "SyncAssets"
    Resume Done
End Sub

' Applies the rules to one IMEI / serial. Returns False when the cell had no device number.
Private Function ProcessDevice(keyVal As Variant, typeHint As String, firstName As String, lastName As String, _
                               email As String, location As String, r As Variant) As Boolean
    Dim key As String, isLaptop As Boolean, ar As Long, status As String, curUser As String
    Dim devName As String, guessType As String, why As String, empName As String

    key = ImeiKey(keyVal)
    If Len(key) < 5 Or Not key Like "*[0-9]*" Then Exit Function   ' blank, "Pending", "N/A"...
    ProcessDevice = True
    empName = Trim$(firstName & " " & lastName)

    ' All digits = IMEI, must be 15. Letters = laptop serial.
    If Not key Like "*[!0-9]*" Then
        If Len(key) <> 15 Then
            m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " isn't a valid IMEI (" & Len(key) & " digits, should be 15)"
            Exit Function
        End If
        isLaptop = False
    Else
        isLaptop = True
    End If

    If firstName = "" Or lastName = "" Or email = "" Then
        m_skip = m_skip & vbCrLf & "  - Row " & r & " (" & key & "): needs a first name, last name and email"
        Exit Function
    End If
    If m_dupes.Exists(key) Then
        m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " is listed twice in " & ASSET_SHEET & " (rows " & m_dupes(key) & ") - fix that first"
        Exit Function
    End If

    If Not m_idx.Exists(key) Then
        ' ---- not in Master: offer to add it ----
        If isLaptop Then
            If SameText(typeHint, "Desktop") Then guessType = "Desktop" Else guessType = "Laptop"
        ElseIf m_tacs.Exists(Left$(key, 8)) Then
            guessType = m_tacs(Left$(key, 8))        ' same model already in Master
        Else
            guessType = typeHint
        End If
        If MsgBox(key & " isn't in " & ASSET_SHEET & "." & vbCrLf & vbCrLf & _
                  "Add it as a new " & LCase$(guessType) & " assigned to " & empName & "?" & vbCrLf & vbCrLf & _
                  "(Check the number first - a typo would add a device that doesn't exist.)", _
                  vbYesNo + vbQuestion, "New device") = vbYes Then
            ar = AddDeviceRow(m_wsA, key, IIf(isLaptop, PLATFORM_LAPTOP, PLATFORM_SAMSUNG), guessType)
            m_idx.Add key, ar
            devName = AssignDevice(m_wbA, m_wsA, ar, firstName, lastName, email, location, isLaptop, "New device", why)
            m_changed = m_changed + 1
            m_done = m_done & vbCrLf & "  - " & empName & ": " & key & " ADDED as " & devName & why
        Else
            m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " isn't in " & ASSET_SHEET & " - not added"
        End If
        Exit Function
    End If

    ar = m_idx(key)

    ' Is the device in the column it should be? (e.g. a phone IMEI typed in the tablet column)
    Dim masterType As String
    masterType = Trim$(CStr(m_wsA.Cells(ar, A_TYPE).Value))
    If masterType <> "" And Not isLaptop And (SameText(typeHint, "Phone") Or SameText(typeHint, "Tablet")) Then
        If Not SameText(masterType, typeHint) And (SameText(masterType, "Phone") Or SameText(masterType, "Tablet")) Then
            m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " is a " & LCase$(masterType) & " in " & ASSET_SHEET & _
                     " but was entered in the " & LCase$(typeHint) & " column - assigned as a " & LCase$(masterType) & ", check the sheet"
        End If
    End If

    status = Trim$(CStr(m_wsA.Cells(ar, A_STATUS).Value))
    curUser = Trim$(CStr(m_wsA.Cells(ar, A_USER).Value))

    If SameText(status, ST_IN_USE) And StrComp(curUser, email, vbTextCompare) = 0 Then
        ' already this person's - nothing to change (safe to re-run)

    ElseIf SameText(status, ST_IN_USE) And NameIsTheirs(m_wsA, ar, firstName, lastName, isLaptop) Then
        devName = AssignDevice(m_wbA, m_wsA, ar, firstName, lastName, email, location, isLaptop, curUser, why)
        m_changed = m_changed + 1
        m_done = m_done & vbCrLf & "  - " & empName & ": " & key & " Assigned User corrected (was " & _
                 IIf(curUser <> "", curUser, "blank") & ")" & why

    ElseIf SameText(status, ST_IN_USE) Then
        If AskReplace(m_wsA, ar, key, empName) Then
            devName = AssignDevice(m_wbA, m_wsA, ar, firstName, lastName, email, location, isLaptop, curUser, why)
            m_changed = m_changed + 1
            m_done = m_done & vbCrLf & "  - " & empName & ": " & key & " -> " & devName & _
                     " (replaced " & IIf(curUser <> "", curUser, "previous user") & ")" & why
        Else
            m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " is In Use for " & _
                     IIf(curUser <> "", curUser, "(no user)") & " - not changed"
        End If

    ElseIf SameText(status, ST_UNUSED) Then
        devName = AssignDevice(m_wbA, m_wsA, ar, firstName, lastName, email, location, isLaptop, "", why)
        m_changed = m_changed + 1
        m_done = m_done & vbCrLf & "  - " & empName & ": " & key & " -> " & devName & _
                 IIf(location <> "", " @ " & location, "") & why
    Else
        m_skip = m_skip & vbCrLf & "  - " & empName & ": " & key & " is '" & status & "'" & _
                 IIf(curUser <> "", " for " & curUser, "") & " - not changed"
    End If
End Function

' ---------------------------------------------------------------------
'  ReceiveDevices - for devices that come back (termed / rescinded users).
'  Scan or type each IMEI / serial (or paste several at once). Each device is
'  set to "In Office - Unused" and its Device Name and Assigned User are cleared.
'  "Termed - With Manager" devices are cleared straight away; any other status
'  shows what's on record and asks first. Every change goes in the audit log.
' ---------------------------------------------------------------------
Sub ReceiveDevices()
    Dim openedHere As Boolean, stepName As String, entry As String, tok As Variant, key As String

    m_done = "": m_skip = "": m_changed = 0
    Set m_log = New Collection
    On Error GoTo Fail
    stepName = "opening the Asset workbook"
    If Not OpenAssets(m_wbA, m_wsA, openedHere) Then GoTo Done
    stepName = "finding the columns in " & ASSET_SHEET
    If Not MapAssetColumns(m_wsA) Then GoTo Done
    stepName = "unlocking the protected " & ASSET_SHEET & " tab"
    If Not UnlockForMacro(m_wsA) Then GoTo Done
    stepName = "reading " & ASSET_SHEET
    Set m_dupes = CreateObject("Scripting.Dictionary")
    Set m_tacs = CreateObject("Scripting.Dictionary")
    Set m_emails = CreateObject("Scripting.Dictionary"): m_emails.CompareMode = vbTextCompare
    Set m_idx = BuildImeiIndex(m_wsA, m_dupes, m_tacs, m_emails)
    Application.EnableEvents = False

    Do
        entry = InputBox("Scan or type the IMEI / serial of a device you received." & vbCrLf & _
                         "You can also paste several, separated by spaces, commas or new lines." & vbCrLf & vbCrLf & _
                         "Leave it blank and press OK when you're done." & _
                         IIf(m_changed > 0, vbCrLf & vbCrLf & "Received so far: " & m_changed, ""), "Receive devices")
        If Trim$(entry) = "" Then Exit Do
        entry = Replace(Replace(Replace(Replace(entry, ",", " "), ";", " "), vbCr, " "), vbLf, " ")
        For Each tok In Split(entry, " ")
            key = ImeiKey(CStr(tok))
            If Len(key) >= 5 Then
                stepName = "receiving " & key
                ReceiveOne key
            End If
        Next tok
    Loop

    If m_changed > 0 Then
        stepName = "saving the Asset workbook"
        m_wbA.Save
    End If
    stepName = "writing the audit log"
    MsgBox IIf(m_changed > 0, "Received - now In Office - Unused (" & m_changed & "):" & m_done, "No devices were changed.") & _
           IIf(m_skip <> "", vbCrLf & vbCrLf & "Not changed:" & m_skip, "") & _
           WriteAuditLog("Received"), _
           IIf(m_skip <> "", vbExclamation, vbInformation), "Receive devices"

Done:
    On Error Resume Next
    Application.EnableEvents = True
    If openedHere And Not m_wbA Is Nothing Then m_wbA.Close SaveChanges:=False
    Set m_wbA = Nothing: Set m_wsA = Nothing
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    MsgBox "Error " & Err.Number & " while " & stepName & ":" & vbCrLf & vbCrLf & Err.Description & _
           vbCrLf & vbCrLf & "The Asset workbook was not saved.", vbCritical, "Receive devices"
    Resume Done
End Sub

Private Sub ReceiveOne(key As String)
    Dim ar As Long, status As String, devName As String, user As String, loc As String, devType As String
    Dim person As String, summary As String

    If m_dupes.Exists(key) Then
        m_skip = m_skip & vbCrLf & "  - " & key & ": listed twice in " & ASSET_SHEET & " (rows " & m_dupes(key) & ") - fix that first"
        Exit Sub
    End If
    If Not m_idx.Exists(key) Then
        m_skip = m_skip & vbCrLf & "  - " & key & ": not in " & ASSET_SHEET & " (typo, or a device that was never added)"
        Exit Sub
    End If

    ar = m_idx(key)
    status = Trim$(CStr(m_wsA.Cells(ar, A_STATUS).Value))
    devName = Trim$(CStr(m_wsA.Cells(ar, A_NAME).Value))
    user = Trim$(CStr(m_wsA.Cells(ar, A_USER).Value))
    loc = Trim$(CStr(m_wsA.Cells(ar, A_LOCATION).Value))
    devType = Trim$(CStr(m_wsA.Cells(ar, A_TYPE).Value))

    If SameText(status, ST_UNUSED) And devName = "" And user = "" Then
        m_skip = m_skip & vbCrLf & "  - " & key & ": already In Office - Unused"
        Exit Sub
    End If

    ' Anything other than Termed - With Manager: show what's on record and ask
    If Not SameText(status, ST_TERMED_MGR) Then
        If MsgBox("This device's record needs a check before it's cleared." & vbCrLf & vbCrLf & _
                  "  IMEI / Serial:  " & key & vbCrLf & _
                  "  Device Type:  " & devType & vbCrLf & _
                  "  Status:  " & IIf(status <> "", status, "(blank)") & vbCrLf & _
                  "  Device Name:  " & devName & vbCrLf & _
                  "  Assigned User:  " & user & vbCrLf & _
                  "  Location:  " & loc & vbCrLf & vbCrLf & _
                  StatusWarning(status) & vbCrLf & vbCrLf & _
                  "Change it to " & ST_UNUSED & " and clear the name and email?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Check before receiving") = vbNo Then
            m_skip = m_skip & vbCrLf & "  - " & key & ": left as '" & status & "'" & IIf(user <> "", " for " & user, "")
            Exit Sub
        End If
    End If

    m_wsA.Cells(ar, A_NAME).Value = ""
    m_wsA.Cells(ar, A_USER).Value = ""
    m_wsA.Cells(ar, A_STATUS).Value = ST_UNUSED
    If RECEIVED_LOCATION <> "" Then m_wsA.Cells(ar, A_LOCATION).Value = RECEIVED_LOCATION

    person = PersonFromDevice(devName, user)
    LogCustody m_wbA, CStr(m_wsA.Cells(ar, A_IMEI).Value), IIf(user <> "", user, IIf(devName <> "", devName, status)), _
               IIf(RECEIVED_LOCATION <> "", RECEIVED_LOCATION, "IT"), devName, "Check-in", _
               "Received by IT - was '" & status & "', name and email cleared by macro"

    summary = IIf(person <> "", person & " (Name Removed) ", "") & IIf(user <> "", user & " (Email Removed)", "")
    If summary = "" Then summary = "(no name or email on record)"
    AddAudit "Received", CStr(m_wsA.Cells(ar, A_IMEI).Value), devType, Trim$(summary), devName, "", user, "", _
             status, ST_UNUSED, loc, CStr(m_wsA.Cells(ar, A_LOCATION).Value)

    m_changed = m_changed + 1
    m_done = m_done & vbCrLf & "  - " & key & " (" & IIf(devType <> "", LCase$(devType), "device") & ")" & _
             IIf(user <> "", " from " & user, "") & " - was " & IIf(status <> "", status, "blank")
End Sub

' Plain-English note for the pop-up
Private Function StatusWarning(ByVal status As String) As String
    Select Case True
        Case SameText(status, ST_IN_USE)
            StatusWarning = "It's still marked In Use - make sure this person has actually left or swapped devices."
        Case InStr(1, status, "Lit Hold", vbTextCompare) > 0
            StatusWarning = "It's on a LITIGATION HOLD - check with whoever placed the hold before wiping or reissuing it."
        Case SameText(status, "Lost")
            StatusWarning = "It's marked Lost - it has turned up, so update anyone who reported it."
        Case InStr(1, status, "Not Turned In", vbTextCompare) > 0
            StatusWarning = "It's marked as not turned in yet."
        Case InStr(1, status, "Repair", vbTextCompare) > 0 Or InStr(1, status, "Broken", vbTextCompare) > 0
            StatusWarning = "It's marked as broken or being repaired - make sure it works before reissuing it."
        Case InStr(1, status, "Garbage", vbTextCompare) > 0 Or InStr(1, status, "Retired", vbTextCompare) > 0
            StatusWarning = "It's marked Garbage/Retired - it shouldn't normally go back into use."
        Case status = ""
            StatusWarning = "It has no status on record."
        Case Else
            StatusWarning = "Its status is '" & status & "'."
    End Select
End Function

' "Jody.Bergan_Android_1" -> "Jody Bergan"; falls back to the email's first.last
Private Function PersonFromDevice(ByVal devName As String, ByVal email As String) As String
    Dim s As String
    s = devName
    If InStr(s, "_") > 0 Then s = Left$(s, InStr(s, "_") - 1)
    If InStr(s, ".") = 0 Or Left$(UCase$(s), 3) = "CH-" Then        ' laptop names like CH-NWD-JJONES
        s = ""
        If InStr(email, "@") > 0 Then s = Left$(email, InStr(email, "@") - 1)
    End If
    PersonFromDevice = Application.WorksheetFunction.Proper(Replace(s, ".", " "))
End Function

' ---- audit log ----
Private Sub AddAudit(ByVal action As String, ByVal imei As String, ByVal devType As String, ByVal summary As String, _
                     ByVal nameBefore As String, ByVal nameAfter As String, ByVal userBefore As String, ByVal userAfter As String, _
                     ByVal statusBefore As String, ByVal statusAfter As String, ByVal locBefore As String, ByVal locAfter As String)
    If m_log Is Nothing Then Set m_log = New Collection
    m_log.Add Array(Format$(Now, "mm/dd/yyyy"), Format$(Now, "h:mm AM/PM"), UserInitials(), action, imei, devType, _
                    summary & " -- " & imei & " -- " & Format$(Now, "mm/dd/yyyy") & " -- " & UserInitials(), _
                    nameBefore, nameAfter, userBefore, userAfter, statusBefore, statusAfter, locBefore, locAfter)
End Sub

' Writes this run's changes to a CSV in the Change Logs folder. Returns a line for the summary pop-up.
Private Function WriteAuditLog(runType As String) As String
    Dim folder As String, path As String, f As Integer, row As Variant, i As Long, line As String
    If m_log Is Nothing Then Exit Function
    If m_log.Count = 0 Then Exit Function

    On Error GoTo Failed
    folder = AuditFolder()
    path = folder & "\Asset changes " & Format$(Now, "yyyy-mm-dd hhnn") & " " & UserInitials() & " " & runType & ".csv"
    f = FreeFile
    Open path For Output As #f
    Print #f, "Date,Time,Initials,Action,IMEI / Serial,Device Type,Summary,Device Name Before,Device Name After," & _
              "Assigned User Before,Assigned User After,Status Before,Status After,Location Before,Location After"
    For Each row In m_log
        line = ""
        For i = LBound(row) To UBound(row)
            line = line & IIf(i > LBound(row), ",", "") & CsvCell(CStr(row(i)), i = 4)
        Next i
        Print #f, line
    Next row
    Close #f
    WriteAuditLog = vbCrLf & vbCrLf & "Audit log saved: " & Mid$(path, InStrRev(path, "\") + 1)
    Exit Function
Failed:
    On Error Resume Next
    Close #f
    WriteAuditLog = vbCrLf & vbCrLf & "!! The audit log couldn't be saved (" & Err.Description & ")." & vbCrLf & _
                    "Looked for: " & folder
End Function

' Quotes a CSV value; IMEIs are written as text so Excel doesn't turn them into 3.54E+14
Private Function CsvCell(ByVal s As String, asText As Boolean) As String
    If asText And s <> "" Then
        CsvCell = "=""" & s & """"
    Else
        CsvCell = """" & Replace(s, """", """""") & """"
    End If
End Function

' The Change Logs folder for whoever is running it (synced IT Team library)
Private Function AuditFolder() As String
    Dim c As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each c In Array(Environ$("USERPROFILE") & "\" & ORG_SYNC_FOLDER, Environ$("OneDriveCommercial"))
        If CStr(c) <> "" Then
            If fso.FolderExists(c & "\" & AUDIT_RELATIVE) Then AuditFolder = c & "\" & AUDIT_RELATIVE: Exit Function
        End If
    Next c
    Err.Raise vbObjectError + 30, , "Change Logs folder not found - sync the IT Team library (looked for ...\" & ORG_SYNC_FOLDER & "\" & AUDIT_RELATIVE & ")"
End Function

' "Alex Admin" -> "JD" (from Office's user name, else the Windows login)
Private Function UserInitials() As String
    Dim parts() As String, i As Long, s As String
    s = Application.WorksheetFunction.Trim(Application.UserName)
    If s = "" Then s = Environ$("USERNAME")
    parts = Split(s, " ")
    If UBound(parts) >= 1 Then
        UserInitials = UCase$(Left$(parts(0), 1) & Left$(parts(UBound(parts)), 1))
    Else
        UserInitials = UCase$(Left$(s, 2))
    End If
End Function

' Full path to the asset tracker for whoever is running the macro:
' C:\Users\<their name>\Contoso Health\IT - Documents\02 - Assets & Devices\Asset_Tracker.xlsm
Private Function ASSET_PATH() As String
    ASSET_PATH = Environ$("USERPROFILE") & "\" & ORG_SYNC_FOLDER & "\" & ASSET_RELATIVE
End Function

' Column number of the first row-1 header containing the text, 0 if none
Private Function HeaderCol(ws As Worksheet, headerText As String) As Long
    Dim c As Long, lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If InStr(1, CStr(ws.Cells(1, c).Value), headerText, vbTextCompare) > 0 Then HeaderCol = c: Exit Function
    Next c
End Function

' "Jessica Fleischman" -> ("Jessica", "Fleischman"); "Mary Ann Smith" -> ("Mary", "AnnSmith")
Private Function SplitName(ByVal full As String) As Variant
    Dim p As Long
    full = Application.WorksheetFunction.Trim(full)
    p = InStr(full, " ")
    If p = 0 Then
        SplitName = Array(CleanName(full), "")
    Else
        SplitName = Array(CleanName(Left$(full, p - 1)), CleanName(Mid$(full, p + 1)))
    End If
End Function

' "Tablet", "cell phone", "Laptop" -> Device Type
Private Function DeviceHint(ByVal s As String) As String
    s = LCase$(s)
    If InStr(s, "tablet") > 0 Then
        DeviceHint = "Tablet"
    ElseIf InStr(s, "laptop") > 0 Then
        DeviceHint = "Laptop"
    ElseIf InStr(s, "desktop") > 0 Then
        DeviceHint = "Desktop"
    Else
        DeviceHint = "Phone"
    End If
End Function

' Email for a replacement: newest matching Onboarding row first, then Master's Assigned User column
Private Function FindEmail(wbMain As Workbook, firstName As String, lastName As String) As String
    Dim ws As Worksheet, sh As Worksheet, r As Long, lastRow As Long, e As String, wanted As String
    wanted = LCase$(firstName & "." & lastName)

    For Each sh In wbMain.Worksheets
        If StrComp(Trim$(sh.Name), ONBOARD_SHEET, vbTextCompare) = 0 Then Set ws = sh
    Next sh
    If Not ws Is Nothing Then
        lastRow = ws.Cells(ws.Rows.Count, M_FIRST).End(xlUp).Row
        For r = lastRow To 2 Step -1
            If StrComp(CleanName(ws.Range(M_FIRST & r).Value), firstName, vbTextCompare) = 0 And _
               StrComp(CleanName(ws.Range(M_LAST & r).Value), lastName, vbTextCompare) = 0 Then
                e = Trim$(CStr(ws.Range(M_EMAIL & r).Value))
                If InStr(e, "@") > 0 Then FindEmail = e: Exit Function
            End If
        Next r
    End If

    If m_emails.Exists(wanted) Then FindEmail = m_emails(wanted)
End Function

' Writes the device's row in Master and a Custody Log line. Returns the Device Name.
' why gets a short note when something couldn't be filled (e.g. laptop with no location).
Private Function AssignDevice(wbA As Workbook, wsA As Worksheet, ar As Long, firstName As String, lastName As String, _
                              email As String, location As String, isLaptop As Boolean, ByVal fromWho As String, _
                              ByRef why As String) As String
    Dim curName As String, baseName As String, locCode As String
    Dim bUser As String, bStatus As String, bLoc As String, summary As String

    why = ""
    curName = Trim$(CStr(wsA.Cells(ar, A_NAME).Value))
    bUser = Trim$(CStr(wsA.Cells(ar, A_USER).Value))
    bStatus = Trim$(CStr(wsA.Cells(ar, A_STATUS).Value))
    bLoc = Trim$(CStr(wsA.Cells(ar, A_LOCATION).Value))

    If isLaptop Then
        ' CH-<location>-<first initial><last name>
        locCode = location
        If locCode = "" Then locCode = Trim$(CStr(wsA.Cells(ar, A_LOCATION).Value))
        If locCode = "" Or InStr(locCode, " ") > 0 Then       ' blank or "IT Storage Closet" - not a code
            AssignDevice = curName
            why = "  [laptop name not changed - needs a location in column " & M_LOCATION & "]"
        Else
            AssignDevice = LaptopName(locCode, firstName, lastName)
        End If
        If A_PLATFORM > 0 Then
            If Trim$(CStr(wsA.Cells(ar, A_PLATFORM).Value)) = "" Then wsA.Cells(ar, A_PLATFORM).Value = PLATFORM_LAPTOP
        End If
        If Trim$(CStr(wsA.Cells(ar, A_TYPE).Value)) = "" Then wsA.Cells(ar, A_TYPE).Value = "Laptop"
    Else
        baseName = firstName & "." & lastName
        If NameNumber(curName, baseName) > 0 Then
            AssignDevice = curName                       ' already theirs - keep the number
        Else
            AssignDevice = baseName & NAME_SUFFIX & (HighestNumber(wsA, baseName, ar) + 1)
        End If
        If A_PLATFORM > 0 Then wsA.Cells(ar, A_PLATFORM).Value = PLATFORM_SAMSUNG
    End If

    If fromWho = "" Then fromWho = Trim$(CStr(wsA.Cells(ar, A_USER).Value))
    If fromWho = "" Then fromWho = Trim$(CStr(wsA.Cells(ar, A_LOCATION).Value))
    If fromWho = "" Then fromWho = ST_UNUSED

    If AssignDevice <> "" Then wsA.Cells(ar, A_NAME).Value = AssignDevice
    wsA.Cells(ar, A_STATUS).Value = ST_IN_USE
    If location <> "" Then wsA.Cells(ar, A_LOCATION).Value = location
    wsA.Cells(ar, A_USER).Value = email
    If A_MODIFIED > 0 Then
        wsA.Cells(ar, A_MODIFIED).Value = Now
        wsA.Cells(ar, A_MODIFIED).NumberFormat = "m/d/yyyy h:mm"
    End If

    LogCustody wbA, CStr(wsA.Cells(ar, A_IMEI).Value), fromWho, email & IIf(location <> "", " / " & location, ""), AssignDevice

    ' Audit log: "Tamica Jackson (Name Added) tamica...@... (Email Added)", plus anyone it replaced
    summary = firstName & " " & lastName & " (Name Added) " & email & " (Email Added)"
    If bUser <> "" And StrComp(bUser, email, vbTextCompare) <> 0 Then
        summary = summary & "; replaced " & PersonFromDevice(curName, bUser) & " (Name Removed) " & bUser & " (Email Removed)"
    End If
    AddAudit IIf(fromWho = "New device", "Added + assigned", "Assigned"), CStr(wsA.Cells(ar, A_IMEI).Value), _
             CStr(wsA.Cells(ar, A_TYPE).Value), summary, curName, CStr(AssignDevice), bUser, email, _
             bStatus, ST_IN_USE, bLoc, CStr(wsA.Cells(ar, A_LOCATION).Value)
End Function

' "NWD", "Alex", "Admin" -> "CH-NWD-AADMIN"
Private Function LaptopName(locCode As String, firstName As String, lastName As String) As String
    LaptopName = UCase$(LAPTOP_PREFIX & locCode & "-" & Left$(LettersOnly(firstName), 1) & LettersOnly(lastName))
End Function

' Is the device's current name already this person's?
Private Function NameIsTheirs(wsA As Worksheet, ar As Long, firstName As String, lastName As String, isLaptop As Boolean) As Boolean
    Dim nm As String, tag As String
    nm = UCase$(Trim$(CStr(wsA.Cells(ar, A_NAME).Value)))
    If nm = "" Then Exit Function
    If isLaptop Then
        ' CH-<anything>-<initial+last>
        tag = UCase$("-" & Left$(LettersOnly(firstName), 1) & LettersOnly(lastName))
        NameIsTheirs = (Right$(nm, Len(tag)) = tag) And (Left$(nm, Len(LAPTOP_PREFIX)) = UCase$(LAPTOP_PREFIX))
    Else
        NameIsTheirs = (NameNumber(nm, firstName & "." & lastName) > 0)
    End If
End Function

' Adds a row under the last device, copying the formatting of the row above
Private Function AddDeviceRow(wsA As Worksheet, key As String, platform As String, devType As String) As Long
    Dim nr As Long
    nr = LastDataRow(wsA) + 1
    wsA.Range(wsA.Cells(nr - 1, 1), wsA.Cells(nr - 1, A_LASTCOL)).Copy
    wsA.Range(wsA.Cells(nr, 1), wsA.Cells(nr, A_LASTCOL)).PasteSpecial xlPasteFormats
    wsA.Range(wsA.Cells(nr - 1, 1), wsA.Cells(nr - 1, A_LASTCOL)).Copy
    wsA.Range(wsA.Cells(nr, 1), wsA.Cells(nr, A_LASTCOL)).PasteSpecial xlPasteValidation   ' keeps the Status / Device Type dropdowns
    Application.CutCopyMode = False
    wsA.Cells(nr, A_IMEI).NumberFormat = "@"
    wsA.Cells(nr, A_IMEI).Value = key
    If A_PLATFORM > 0 Then wsA.Cells(nr, A_PLATFORM).Value = platform
    wsA.Cells(nr, A_TYPE).Value = devType
    AddDeviceRow = nr
End Function

' Adds a Check-out row to the Custody Log tab (skipped quietly if the tab isn't there)
Private Sub LogCustody(wbA As Workbook, ByVal imei As String, ByVal fromWho As String, ByVal toWho As String, ByVal devName As String, _
                       Optional ByVal action As String = "Check-out", Optional ByVal note As String = "")
    Dim ws As Worksheet, sh As Worksheet, nextRow As Long
    For Each sh In wbA.Worksheets
        If StrComp(Trim$(sh.Name), LOG_SHEET, vbTextCompare) = 0 Then Set ws = sh
    Next sh
    If ws Is Nothing Then Exit Sub

    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    ws.Cells(nextRow, 1).Value = Format$(Now, "yyyy-mm-dd hh:mm")
    ws.Cells(nextRow, 2).NumberFormat = "@"
    ws.Cells(nextRow, 2).Value = imei
    ws.Cells(nextRow, 3).Value = action
    ws.Cells(nextRow, 4).Value = fromWho
    ws.Cells(nextRow, 5).Value = toWho
    ws.Cells(nextRow, 6).Value = Application.UserName
    If note = "" Then note = "Assigned by New Hire IT macro as " & devName
    ws.Cells(nextRow, 7).Value = note
End Sub

' Number at the end of "Tamica.Jackson_Android_2" or "Tamica.Jackson_2" for this person, else 0
Private Function NameNumber(ByVal nm As String, baseName As String) As Long
    Dim tail As String
    nm = LCase$(Trim$(nm))
    If Left$(nm, Len(baseName) + 1) <> LCase$(baseName) & "_" Then Exit Function
    tail = Mid$(nm, Len(baseName) + 2)
    If Left$(tail, 8) = "android_" Then tail = Mid$(tail, 9)
    If Len(tail) > 0 And Not tail Like "*[!0-9]*" Then NameNumber = CLng(tail)
End Function

Private Function HighestNumber(wsA As Worksheet, baseName As String, skipRow As Long) As Long
    Dim data As Variant, i As Long, lastRow As Long, n As Long
    lastRow = LastDataRow(wsA)
    If lastRow < 2 Then Exit Function
    data = wsA.Range(wsA.Cells(1, A_NAME), wsA.Cells(lastRow, A_NAME)).Value
    For i = 2 To lastRow
        If i <> skipRow Then
            n = NameNumber(CStr(data(i, 1)), baseName)
            If n > HighestNumber Then HighestNumber = n
        End If
    Next i
End Function

' "NORTHSIDE" -> "NTH" using LOCATION_ALIASES; anything else unchanged
Private Function MapLocation(ByVal loc As String) As String
    Dim p As Variant, parts() As String
    MapLocation = loc
    If loc = "" Then Exit Function
    For Each p In Split(LOCATION_ALIASES, ";")
        parts = Split(CStr(p), "=")
        If UBound(parts) = 1 Then
            If StrComp(Trim$(parts(0)), loc, vbTextCompare) = 0 Then MapLocation = Trim$(parts(1)): Exit Function
        End If
    Next p
End Function

' Name for the Device Name: trims and removes spaces ("Mary Ann" -> "MaryAnn")
Private Function CleanName(v As Variant) As String
    CleanName = Replace(Trim$(CStr(v)), " ", "")
End Function

' In Use by someone else: show who has it and ask whether to replace
Private Function AskReplace(wsA As Worksheet, ar As Long, key As String, empName As String) As Boolean
    AskReplace = (MsgBox("This device is already marked In Use by someone else." & vbCrLf & vbCrLf & _
           "  IMEI / Serial:  " & key & vbCrLf & _
           "  Device Name:  " & wsA.Cells(ar, A_NAME).Value & vbCrLf & _
           "  Assigned User:  " & wsA.Cells(ar, A_USER).Value & vbCrLf & _
           "  Knox (from Comments):  " & IIf(A_NOTES > 0, KnoxStatus(wsA.Cells(ar, A_NOTES).Value), "not listed") & vbCrLf & vbCrLf & _
           "Replace it with " & empName & "'s information?" & vbCrLf & vbCrLf & _
           "Yes = assign it to " & empName & vbCrLf & _
           "No = leave it (check the IMEI isn't a typo)", _
           vbYesNo + vbExclamation + vbDefaultButton2, "Device already In Use") = vbYes)
End Function

Private Function KnoxStatus(v As Variant) As String
    Dim s As String, p As Long
    s = CStr(v)
    p = InStr(1, s, "Knox status:", vbTextCompare)
    If p = 0 Then KnoxStatus = "not listed": Exit Function
    s = Trim$(Mid$(s, p + Len("Knox status:")))
    If InStr(s, "|") > 0 Then s = Trim$(Left$(s, InStr(s, "|") - 1))
    KnoxStatus = s
End Function

Private Function OpenAssets(wb As Workbook, ws As Worksheet, openedHere As Boolean) As Boolean
    Dim sh As Worksheet
    On Error Resume Next
    Set wb = Workbooks(Mid$(ASSET_PATH, InStrRev(ASSET_PATH, "\") + 1))
    On Error GoTo 0

    If wb Is Nothing Then
        If Dir(ASSET_PATH) = "" Then
            MsgBox "Asset workbook not found:" & vbCrLf & ASSET_PATH & vbCrLf & vbCrLf & _
                   "Update ASSET_PATH at the top of the AssetSync module.", vbExclamation
            Exit Function
        End If
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Set wb = Workbooks.Open(ASSET_PATH, UpdateLinks:=0, ReadOnly:=False)
        Application.EnableEvents = True
        openedHere = True
    End If

    If wb.ReadOnly Then
        MsgBox "The Asset workbook opened read-only - usually because someone else has it open." & vbCrLf & _
               "Nothing was changed. Try again once it's closed.", vbExclamation
        If openedHere Then wb.Close SaveChanges:=False
        Set wb = Nothing
        Exit Function
    End If

    For Each sh In wb.Worksheets
        If StrComp(Trim$(sh.Name), ASSET_SHEET, vbTextCompare) = 0 Then Set ws = sh
    Next sh
    If ws Is Nothing Then
        MsgBox "No tab named '" & ASSET_SHEET & "' in the Asset workbook.", vbExclamation
        If openedHere Then wb.Close SaveChanges:=False
        Set wb = Nothing
        Exit Function
    End If
    OpenAssets = True
End Function

' Master is password-protected. Re-protects it with the SAME settings plus UserInterfaceOnly,
' which lets this macro edit cells while people still can't. Returns False if no valid password.
Private Function UnlockForMacro(ws As Worksheet) As Boolean
    Dim pw As String, p As Protection, dObj As Boolean, scen As Boolean
    Dim aFC As Boolean, aFCol As Boolean, aFR As Boolean, aIC As Boolean, aIR As Boolean, aIH As Boolean
    Dim aDC As Boolean, aDR As Boolean, aSort As Boolean, aFilt As Boolean, aPT As Boolean

    If Not ws.ProtectContents Then UnlockForMacro = True: Exit Function

    ' remember how it's protected now
    Set p = ws.Protection
    aFC = p.AllowFormattingCells: aFCol = p.AllowFormattingColumns: aFR = p.AllowFormattingRows
    aIC = p.AllowInsertingColumns: aIR = p.AllowInsertingRows: aIH = p.AllowInsertingHyperlinks
    aDC = p.AllowDeletingColumns: aDR = p.AllowDeletingRows
    aSort = p.AllowSorting: aFilt = p.AllowFiltering: aPT = p.AllowUsingPivotTables
    dObj = ws.ProtectDrawingObjects: scen = ws.ProtectScenarios

    pw = ASSET_PASSWORD
    If Not TryUnprotect(ws, pw) Then
        pw = InputBox("The " & ws.Name & " tab in the Asset workbook is password-protected." & vbCrLf & vbCrLf & _
                      "Enter its password so the macro can update it." & vbCrLf & _
                      "(The protection is put back exactly as it was.)", "Protected sheet")
        If pw = "" Then Exit Function
        If Not TryUnprotect(ws, pw) Then
            MsgBox "That password didn't unlock the " & ws.Name & " tab. Nothing was changed.", vbExclamation, "SyncAssets"
            Exit Function
        End If
    End If

    ws.Protect Password:=pw, DrawingObjects:=dObj, Contents:=True, Scenarios:=scen, UserInterfaceOnly:=True, _
               AllowFormattingCells:=aFC, AllowFormattingColumns:=aFCol, AllowFormattingRows:=aFR, _
               AllowInsertingColumns:=aIC, AllowInsertingRows:=aIR, AllowInsertingHyperlinks:=aIH, _
               AllowDeletingColumns:=aDC, AllowDeletingRows:=aDR, AllowSorting:=aSort, _
               AllowFiltering:=aFilt, AllowUsingPivotTables:=aPT
    UnlockForMacro = True
End Function

Private Function TryUnprotect(ws As Worksheet, pw As String) As Boolean
    If pw = "" Then Exit Function          ' a blank try would pop Excel's own password box
    On Error Resume Next
    ws.Unprotect Password:=pw
    TryUnprotect = (Err.Number = 0 And Not ws.ProtectContents)
    Err.Clear
    On Error GoTo 0
End Function

' Finds Master's columns by header. Returns False (after explaining) if a required one is missing.
Private Function MapAssetColumns(ws As Worksheet) As Boolean
    Dim missing As String
    A_IMEI = HeaderCol(ws, "Serial Number")
    If A_IMEI = 0 Then A_IMEI = HeaderCol(ws, "IMEI")
    A_NAME = HeaderCol(ws, "Device Name")
    A_TYPE = HeaderCol(ws, "Device Type")
    A_STATUS = HeaderCol(ws, "Status")
    A_LOCATION = HeaderCol(ws, "Location")
    A_USER = HeaderCol(ws, "Assigned User")
    A_NOTES = HeaderCol(ws, "Comments")
    If A_NOTES = 0 Then A_NOTES = HeaderCol(ws, "Notes")
    A_PLATFORM = HeaderCol(ws, "Platform")
    A_MODIFIED = HeaderCol(ws, "Last Modified")

    If A_IMEI = 0 Then missing = missing & vbCrLf & "  - Serial Number / IMEI"
    If A_NAME = 0 Then missing = missing & vbCrLf & "  - Device Name"
    If A_TYPE = 0 Then missing = missing & vbCrLf & "  - Device Type"
    If A_STATUS = 0 Then missing = missing & vbCrLf & "  - Status"
    If A_LOCATION = 0 Then missing = missing & vbCrLf & "  - Location"
    If A_USER = 0 Then missing = missing & vbCrLf & "  - Assigned User"
    If missing <> "" Then
        MsgBox "These headers weren't found in row 1 of " & ASSET_SHEET & ":" & missing & vbCrLf & vbCrLf & _
               "Nothing was changed. If a column was renamed, rename it back or tell me the new name.", vbExclamation, "SyncAssets"
        Exit Function
    End If

    A_LASTCOL = Application.WorksheetFunction.Max(A_IMEI, A_NAME, A_TYPE, A_STATUS, A_LOCATION, A_USER, A_NOTES, A_PLATFORM, A_MODIFIED)
    MapAssetColumns = True
End Function

' Last row with something in column A (ignores the helper columns further right)
Private Function LastDataRow(ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Columns(A_IMEI).Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not c Is Nothing Then LastDataRow = c.Row
End Function

' IMEI -> row in Master. IMEIs listed more than once go in dupes (key -> "12, 340").
' tacs: first 8 digits of an IMEI (the model) -> Device Type, used when adding a new device.
' emails: "first.last" -> email, from the Assigned User column.
Private Function BuildImeiIndex(ws As Worksheet, dupes As Object, tacs As Object, emails As Object) As Object
    Dim d As Object, data As Variant, types As Variant, users As Variant, i As Long, lastRow As Long, k As String, t As String, u As String
    Set d = CreateObject("Scripting.Dictionary")
    lastRow = LastDataRow(ws)
    If lastRow >= 2 Then
        data = ws.Range(ws.Cells(1, A_IMEI), ws.Cells(lastRow, A_IMEI)).Value
        types = ws.Range(ws.Cells(1, A_TYPE), ws.Cells(lastRow, A_TYPE)).Value
        users = ws.Range(ws.Cells(1, A_USER), ws.Cells(lastRow, A_USER)).Value
        For i = 2 To lastRow
            k = ImeiKey(data(i, 1))
            If k <> "" Then
                If Not d.Exists(k) Then
                    d.Add k, i
                ElseIf dupes.Exists(k) Then
                    dupes(k) = dupes(k) & ", " & i
                Else
                    dupes.Add k, d(k) & ", " & i
                End If
                u = Trim$(CStr(users(i, 1)))           ' email by "first.last", for replacements
                If InStr(u, "@") > 0 Then
                    If Not emails.Exists(LCase$(Left$(u, InStr(u, "@") - 1))) Then emails.Add LCase$(Left$(u, InStr(u, "@") - 1)), u
                End If
                t = Trim$(CStr(types(i, 1)))
                If IsImei(k) And t <> "" Then
                    If Not tacs.Exists(Left$(k, 8)) Then tacs.Add Left$(k, 8), t
                End If
            End If
        Next i
    End If
    Set BuildImeiIndex = d
End Function

' Same IMEI whether stored as a number or text; drops notes like " - Inspiron"
Private Function ImeiKey(v As Variant) As String
    Dim s As String, i As Long, ch As String, outStr As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbCurrency, vbDecimal, vbLong, vbInteger, vbSingle
            s = Format$(v, "0")
        Case Else
            s = UCase$(Trim$(CStr(v)))
            If InStr(s, " - ") > 0 Then s = Left$(s, InStr(s, " - ") - 1)
    End Select
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z0-9]" Then outStr = outStr & ch
    Next i
    ImeiKey = outStr
End Function

' Phone/tablet IMEIs are 15 digits (laptop serials are skipped)
Private Function IsImei(key As String) As Boolean
    IsImei = (Len(key) = 15 And Not key Like "*[!0-9]*")
End Function

' "In Office - Unused" = "In Office -Unused" = "in office unused"
Private Function SameText(a As String, b As String) As Boolean
    SameText = (LettersOnly(a) = LettersOnly(b))
End Function

Private Function LettersOnly(ByVal s As String) As String
    Dim i As Long, ch As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then LettersOnly = LettersOnly & ch
    Next i
End Function

' Visible rows in the current selection, one entry per row
Private Function SelectedRows() As Collection
    Dim col As New Collection, cell As Range, rng As Range
    Set SelectedRows = col
    If TypeName(Selection) <> "Range" Then Exit Function
    Set rng = Intersect(Selection.EntireRow, ActiveSheet.UsedRange, ActiveSheet.Columns(1))
    If rng Is Nothing Then Exit Function
    For Each cell In rng.Cells
        If cell.Row > 1 And Not cell.EntireRow.Hidden Then col.Add cell.Row
    Next cell
End Function
