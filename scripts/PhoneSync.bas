Attribute VB_Name = "PhoneSync"
Option Explicit

' =====================================================================
'  PushMobilePhones - select rows on the Onboarding tab and run it.
'  Queues each person's mobile phone, manager, and their branch's office name,
'  address, office phone and fax from the locations file:
'    - RMT / Remote starts get MET's details
'    - a branch with no phone or no fax uses MET's number for the missing one
'  It also works out the new hire's 365 groups from their job (column G), using
'  Role Groups - Final.xlsx: the role's groups, plus the branch / state groups the
'  role allows, plus Contoso when column P has a phone IMEI.
'  Then run Set-MobilePhones.ps1 (T = test, L = live) to update Microsoft 365.
'  Everything lives in one local folder: C:\Users\<you>\365 Automation
' =====================================================================

' ---- Automation folder ----
' Holds Set-MobilePhones.ps1, the locations file, and the Queue and Results folders.
' A name on its own means a folder in your user folder (C:\Users\<you>\365 Automation) - outside
' Documents, so Windows' ransomware protection doesn't block the script. A full path also works,
' e.g. the synced SharePoint folder when you're ready to share it.
Private Const AUTOMATION_FOLDER As String = "365 Automation"
Private Const ONBOARD_SHEET As String = "Onboarding"

' ---- Onboarding columns ----
Private Const M_FIRST As String = "C"
Private Const M_LAST As String = "D"
Private Const M_BRANCH As String = "E"        ' branch abbreviation -> office location, phone and fax
Private Const M_MANAGER As String = "H"       ' manager's name
Private Const M_EMAIL As String = "L"
Private Const M_PHONE As String = "Q"
Private Const M_JOB As String = "G"           ' job title / abbreviation -> role groups
Private Const M_PHONE_IMEI As String = "P"    ' a phone IMEI here = they get Contoso

' ---- Role groups ----
Private Const ROLE_GROUPS_FILE As String = "Role Groups - Final.xlsx"   ' kept in the automation folder
Private Const REMOTE_GETS_BRANCH_GROUPS As Boolean = True               ' RMT / Remote starts get MET's branch groups
' Abbreviations used in column G -> the role's name in Role Groups (PRN / Part Time and " - notes" are ignored automatically)
Private Const ROLE_ALIASES As String = "CNA=Certified Nursing Assistant;HCC=Health Care Consultant;SW=Social Worker;MSW=Social Worker;" & _
    "LPN=Licensed Practical Nurse;CNL=Clinical Nurse Liaison;TD=Team Director;ED=Executive Director;Triage RN=RN Triage;" & _
    "Sales Recruiter=Recruiter;Contract Recruiter=Recruiter;RN Case Manager=RNCM;" & _
    "DBD=Area Director of Business Development;Director of Business Development=Area Director of Business Development;" & _
    "RDBD=Regional Director of Business Development;" & _
    "RDCO=Regional Director of Clinical Operations;DCO=Regional Director of Clinical Operations;Director of Clinical Operations=Regional Director of Clinical Operations"

' ---- Locations workbook (a copy kept in the automation folder) ----
Private Const LOCATIONS_FILE As String = "Locations and Phone numbers.ods"
Private Const LOC_NAME_COL As Long = 1        ' A = full location name
Private Const LOC_CODE_COL As Long = 3        ' C = abbreviation
Private Const LOC_PHONE_COL As Long = 0       ' office phone column (0 = find the header with "Phone")
Private Const LOC_FAX_COL As Long = 0         ' fax column (0 = find the header with "Fax")
' Address columns are found by their headers: Address/Street, City, State, Zip/Postal.
' If there's only one "Address" column like "123 Main St, Metro City, MN 55401", it's split up.
Private Const DEFAULT_BRANCH As String = "MET"           ' numbers used when a branch has none listed
Private Const BRANCH_ALIASES As String = "NORTHSIDE=NTH;SUMMIT=SMT"   ' sheet value = locations code; separate with ;
' 365 Office name for branches whose legal name in the locations file isn't what users should see (code=name; separate with ;)
Private Const OFFICE_NAME_OVERRIDES As String = "SMT=Contoso Health of Summit"
Private Const REMOTE_BRANCHES As String = "RMT;REMOTE"   ' remote starts

Sub PushMobilePhones()
    Dim ws As Worksheet, rng As Range, cell As Range
    Dim fso As Object, folder As String, queue As String, csvPath As String
    Dim f As Integer, n As Long, email As String, phone As String, nm As String
    Dim mgr As String, code As String, loc As Variant, locs As Object, notFound As String
    Dim roles As Object, job As String, rg As Variant, roleNote As String, bCode As String, hasPhone As String
    Dim noRole As String, manual As String, nGroups As Long

    Set ws = ActiveSheet
    If StrComp(Trim$(ws.Name), ONBOARD_SHEET, vbTextCompare) <> 0 Then
        MsgBox "Run this from the " & ONBOARD_SHEET & " tab.", vbExclamation
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = AutomationFolder()
    If Not fso.FolderExists(folder) Then
        MsgBox "Create this folder and put Set-MobilePhones.ps1 and the locations file in it:" & vbCrLf & vbCrLf & folder, vbExclamation
        Exit Sub
    End If
    If Not fso.FileExists(folder & "\Set-MobilePhones.ps1") Then
        MsgBox "Set-MobilePhones.ps1 isn't in:" & vbCrLf & folder & vbCrLf & vbCrLf & _
               "Move it there (the name must be exactly Set-MobilePhones.ps1).", vbExclamation
        Exit Sub
    End If

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection.EntireRow, ws.UsedRange, ws.Columns(1))
    If rng Is Nothing Then
        MsgBox "Select a cell in one or more employee rows first.", vbExclamation
        Exit Sub
    End If

    Set locs = LoadLocations(folder & "\" & LOCATIONS_FILE)   ' Nothing if it can't be opened
    Set roles = LoadRoleGroups(folder & "\" & ROLE_GROUPS_FILE) ' Nothing if it can't be opened

    queue = folder & "\Queue"
    If Not fso.FolderExists(queue) Then fso.CreateFolder queue
    csvPath = queue & "\phones_" & Format$(Now, "yyyy-mm-dd_hhnnss") & ".csv"

    f = FreeFile
    Open csvPath For Output As #f
    Print #f, "Name,Email,Phone,Manager,Office,OfficePhone,Fax,Street,City,State,Zip," & _
              "Job,Role,RoleGroups,AllBranch,NursesBranch,CNABranch,HCCState,AreaLeader,BranchCode,BranchState,HasPhone,RoleNote"
    For Each cell In rng.Cells
        If cell.Row > 1 And Not cell.EntireRow.Hidden Then
            email = Trim$(CStr(ws.Range(M_EMAIL & cell.Row).Value))
            phone = Trim$(ws.Range(M_PHONE & cell.Row).Text)
            nm = Trim$(ws.Range(M_FIRST & cell.Row).Value & " " & ws.Range(M_LAST & cell.Row).Value)
            mgr = Application.WorksheetFunction.Trim(CStr(ws.Range(M_MANAGER & cell.Row).Value))
            code = Trim$(CStr(ws.Range(M_BRANCH & cell.Row).Value))
            loc = LocationFor(locs, code)               ' (office, phone, fax, street, city, state, zip)
            If code <> "" And loc(0) = "" Then notFound = notFound & vbCrLf & "  - " & nm & ": '" & code & "'"
            ' ---- groups: role + the location groups the role allows + Contoso if they have a phone ----
            job = Trim$(CStr(ws.Range(M_JOB & cell.Row).Value))
            hasPhone = IIf(IsPhoneImei(ws.Range(M_PHONE_IMEI & cell.Row).Value), "Y", "N")
            rg = Array("", "", "N", "N", "N", "N", "N", False): roleNote = ""
            If roles Is Nothing Then
                roleNote = "Role Groups file not found"
            ElseIf job = "" Then
                roleNote = "No job in column " & M_JOB
            Else
                rg = FindRole(roles, job)
                If IsEmpty(rg) Then
                    rg = Array("", "", "N", "N", "N", "N", "N", False)
                    roleNote = "Job '" & job & "' not in Role Groups - add it to ROLE_ALIASES or the file"
                    noRole = noRole & vbCrLf & "  - " & nm & ": '" & job & "'"
                ElseIf rg(7) Then
                    roleNote = "Not automated - set groups by hand"
                    manual = manual & vbCrLf & "  - " & nm & ": " & rg(0)
                    rg = Array(rg(0), "", "N", "N", "N", "N", "N", True)
                ElseIf rg(6) = "Y" Then
                    roleNote = "Area leader - set their branch groups by hand"
                End If
            End If
            bCode = CStr(loc(7))
            If IsRemote(code) And Not REMOTE_GETS_BRANCH_GROUPS Then bCode = ""
            If email <> "" Then
                Print #f, Quote(nm) & "," & Quote(email) & "," & Quote(phone) & "," & Quote(mgr) & "," & _
                          Quote(CStr(loc(0))) & "," & Quote(CStr(loc(1))) & "," & Quote(CStr(loc(2))) & "," & _
                          Quote(CStr(loc(3))) & "," & Quote(CStr(loc(4))) & "," & Quote(CStr(loc(5))) & "," & Quote(CStr(loc(6))) & "," & _
                          Quote(job) & "," & Quote(CStr(rg(0))) & "," & Quote(CStr(rg(1))) & "," & rg(2) & "," & rg(3) & "," & rg(4) & "," & rg(5) & "," & rg(6) & "," & _
                          Quote(bCode) & "," & Quote(CStr(loc(5))) & "," & hasPhone & "," & Quote(roleNote)
                n = n + 1
                If roleNote = "" Or Left$(roleNote, 4) = "Area" Then nGroups = nGroups + 1
            End If
        End If
    Next cell
    Close #f

    If n = 0 Then
        fso.DeleteFile csvPath
        MsgBox "None of the selected rows have an email in column " & M_EMAIL & ".", vbExclamation
        Exit Sub
    End If

    MsgBox n & " row(s) queued (mobile, manager, office, address, office phone, fax and groups)." & vbCrLf & _
           nGroups & " matched to a role for groups." & vbCrLf & vbCrLf & _
           IIf(roles Is Nothing, "Groups were left out - couldn't open " & ROLE_GROUPS_FILE & " in the automation folder." & vbCrLf & vbCrLf, "") & _
           IIf(noRole <> "", "Job not found in Role Groups (no role groups added):" & noRole & vbCrLf & vbCrLf, "") & _
           IIf(manual <> "", "Not automated - set their groups by hand:" & manual & vbCrLf & vbCrLf, "") & _
           IIf(locs Is Nothing, "Office details were left out - couldn't open " & LOCATIONS_FILE & " in the automation folder." & vbCrLf & vbCrLf, "") & _
           IIf(notFound <> "", "These branch codes weren't in the locations file (office left blank, " & DEFAULT_BRANCH & " numbers used):" & notFound & vbCrLf & vbCrLf, "") & _
           "Next: run Set-MobilePhones.ps1 in" & vbCrLf & folder, vbInformation, "Push to Microsoft 365"
End Sub

' (office, phone, fax, street, city, state, zip) for a branch code.
'   RMT / Remote -> MET's details.  Branch found -> its details, MET's phone/fax for any that are blank.
'   Branch not found -> no office or address, MET's phone and fax.
Private Function LocationFor(d As Object, ByVal code As String) As Variant
    Dim p As Variant, parts() As String, k As Variant, hit As Variant, def As Variant, i As Long

    LocationFor = Array("", "", "", "", "", "", "", "")
    If d Is Nothing Then Exit Function
    If d.Exists(DEFAULT_BRANCH) Then def = d(DEFAULT_BRANCH) Else def = Array("", "", "", "", "", "", "", "")
    If code = "" Then Exit Function

    ' Remote starts get the default branch (MET) as-is
    For Each p In Split(REMOTE_BRANCHES, ";")
        If StrComp(Trim$(p), code, vbTextCompare) = 0 Then LocationFor = def: Exit Function
    Next p
    If InStr(1, code, "remote", vbTextCompare) > 0 Then LocationFor = def: Exit Function

    For Each p In Split(BRANCH_ALIASES, ";")
        parts = Split(CStr(p), "=")
        If UBound(parts) = 1 Then
            If StrComp(Trim$(parts(0)), code, vbTextCompare) = 0 Then code = Trim$(parts(1))
        End If
    Next p

    If d.Exists(code) Then
        hit = d(code)
    ElseIf d.Exists("name:" & code) Then
        hit = d("name:" & code)
    ElseIf Len(code) >= 4 Then
        For Each k In d.Keys
            If Left$(CStr(k), 5) = "name:" Then
                If InStr(1, Mid$(CStr(k), 6), code, vbTextCompare) > 0 Then hit = d(k): Exit For
            End If
        Next k
    End If

    If IsEmpty(hit) Then
        LocationFor = Array("", def(1), def(2), "", "", "", "", code)
    Else
        If Trim$(hit(1)) = "" Then hit(1) = def(1)      ' no office phone -> MET's
        If Trim$(hit(2)) = "" Then hit(2) = def(2)      ' no fax -> MET's
        LocationFor = hit
    End If
End Function

' The automation folder: a name = inside C:\Users\<you>, a full path = used as is
Private Function AutomationFolder() As String
    Dim f As String
    f = Trim$(AUTOMATION_FOLDER)
    If InStr(f, ":") = 0 And Left$(f, 2) <> "\\" Then f = Environ$("USERPROFILE") & "\" & f
    If Right$(f, 1) = "\" Then f = Left$(f, Len(f) - 1)
    AutomationFolder = f
End Function

' Office name override for a code (OFFICE_NAME_OVERRIDES), otherwise the name from the locations file
Private Function OfficeNameFor(ByVal code As String, ByVal fullName As String) As String
    Dim p As Variant
    OfficeNameFor = fullName
    For Each p In Split(OFFICE_NAME_OVERRIDES, ";")
        If InStr(p, "=") > 0 Then
            If StrComp(Trim$(Split(p, "=")(0)), Trim$(code), vbTextCompare) = 0 Then OfficeNameFor = Trim$(Mid$(p, InStr(p, "=") + 1)): Exit Function
        End If
    Next p
End Function

' Locations workbook -> code => (full name, office phone, fax)
Private Function LoadLocations(ByVal path As String) As Object
    Dim wb As Workbook, ws As Worksheet, openedHere As Boolean
    Dim d As Object, i As Long, lastRow As Long, lastCol As Long, c As Long, h As String
    Dim code As String, fullName As String, phoneCol As Long, faxCol As Long, v As Variant
    Dim streetCol As Long, cityCol As Long, stateCol As Long, zipCol As Long, a As Variant

    On Error GoTo Failed
    On Error Resume Next
    Set wb = Workbooks(Mid$(path, InStrRev(path, "\") + 1))
    On Error GoTo Failed
    If wb Is Nothing Then
        If Dir(path) = "" Then Exit Function
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Set wb = Workbooks.Open(path, ReadOnly:=True)
        openedHere = True
    End If
    Set ws = wb.Worksheets(1)

    ' Find the phone and fax columns from the header row (row 1)
    phoneCol = LOC_PHONE_COL: faxCol = LOC_FAX_COL
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If c <> LOC_NAME_COL And c <> LOC_CODE_COL Then
            h = LCase$(CStr(ws.Cells(1, c).Value))
            If faxCol = 0 And InStr(h, "fax") > 0 Then faxCol = c
            If phoneCol = 0 And InStr(h, "fax") = 0 And InStr(h, "address") = 0 And (InStr(h, "phone") > 0 Or InStr(h, "office") > 0 Or InStr(h, "main") > 0) Then phoneCol = c
            If streetCol = 0 And (InStr(h, "address") > 0 Or InStr(h, "street") > 0) Then streetCol = c
            If cityCol = 0 And InStr(h, "city") > 0 Then cityCol = c
            If stateCol = 0 And InStr(h, "state") > 0 Then stateCol = c
            If zipCol = 0 And (InStr(h, "zip") > 0 Or InStr(h, "postal") > 0) Then zipCol = c
        End If
    Next c

    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
    lastRow = ws.Cells(ws.Rows.Count, LOC_NAME_COL).End(xlUp).Row
    For i = 1 To lastRow
        code = Trim$(CStr(ws.Cells(i, LOC_CODE_COL).Value))
        fullName = Trim$(CStr(ws.Cells(i, LOC_NAME_COL).Value))
        If fullName <> "" Then
            v = Array(fullName, "", "", "", "", "", "", code)
            If phoneCol > 0 Then v(1) = Trim$(ws.Cells(i, phoneCol).Text)
            If faxCol > 0 Then v(2) = Trim$(ws.Cells(i, faxCol).Text)
            If streetCol > 0 Then v(3) = Trim$(ws.Cells(i, streetCol).Text)
            If cityCol > 0 Then v(4) = Trim$(ws.Cells(i, cityCol).Text)
            If stateCol > 0 Then v(5) = Trim$(ws.Cells(i, stateCol).Text)
            If zipCol > 0 Then v(6) = Trim$(ws.Cells(i, zipCol).Text)
            ' One combined address cell -> split "123 Main St, Metro City, MN 55401"
            If cityCol = 0 And stateCol = 0 And zipCol = 0 And v(3) <> "" Then
                a = SplitAddress(CStr(v(3)))
                v(3) = a(0): v(4) = a(1): v(5) = a(2): v(6) = a(3)
            End If
            v(0) = OfficeNameFor(code, fullName)
            If code <> "" And Not d.Exists(code) Then d.Add code, v
            If Not d.Exists("name:" & fullName) Then d.Add "name:" & fullName, v
        End If
    Next i
    Set LoadLocations = d

Failed:
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Function

' "123 Main St, Suite 4, Metro City, MN 55401" -> (street, city, state, zip)
Private Function SplitAddress(ByVal s As String) As Variant
    Dim parts() As String, n As Long, last As String, sp As Long, street As String, i As Long
    s = Replace(Replace(s, vbLf, ", "), vbCr, "")
    parts = Split(s, ",")
    n = UBound(parts)
    If n < 2 Then SplitAddress = Array(Trim$(s), "", "", ""): Exit Function
    last = Application.WorksheetFunction.Trim(parts(n))          ' "MN 55401"
    sp = InStr(last, " ")
    For i = 0 To n - 2
        street = street & IIf(i > 0, ", ", "") & Trim$(parts(i))
    Next i
    If sp > 0 Then
        SplitAddress = Array(street, Trim$(parts(n - 1)), Left$(last, sp - 1), Mid$(last, sp + 1))
    Else
        SplitAddress = Array(street, Trim$(parts(n - 1)), last, "")
    End If
End Function

Private Function IsRemote(ByVal code As String) As Boolean
    Dim p As Variant
    For Each p In Split(REMOTE_BRANCHES, ";")
        If StrComp(Trim$(p), Trim$(code), vbTextCompare) = 0 Then IsRemote = True: Exit Function
    Next p
    IsRemote = (InStr(1, code, "remote", vbTextCompare) > 0)
End Function

' Role Groups - Final.xlsx -> key (role name or 365 title) => (role, groups, All, Nurses, CNA, HCC, Area, NotAutomated)
Private Function LoadRoleGroups(ByVal path As String) As Object
    Dim wb As Workbook, ws As Worksheet, openedHere As Boolean, d As Object, r As Long, lastR As Long
    Dim v As Variant, t As Variant, role As String
    On Error Resume Next
    Set wb = Workbooks(Mid$(path, InStrRev(path, "\") + 1))
    On Error GoTo Failed
    If wb Is Nothing Then
        If Dir(path) = "" Then Exit Function
        Application.ScreenUpdating = False
        Set wb = Workbooks.Open(path, ReadOnly:=True)
        openedHere = True
    End If
    Set ws = wb.Worksheets("Role Groups")
    Set d = CreateObject("Scripting.Dictionary")
    lastR = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    For r = 5 To lastR
        role = Trim$(CStr(ws.Cells(r, 2).Value))
        If role <> "" Then
            v = Array(role, Trim$(CStr(ws.Cells(r, 5).Value)), YN(ws.Cells(r, 6)), YN(ws.Cells(r, 7)), YN(ws.Cells(r, 8)), _
                      YN(ws.Cells(r, 9)), YN(ws.Cells(r, 10)), (InStr(1, CStr(ws.Cells(r, 11).Value), "NOT AUTOMATED", vbTextCompare) > 0))
            AddKey d, role, v
            For Each t In Split(CStr(ws.Cells(r, 3).Value), ",")
                If Trim$(t) <> "" And InStr(t, "(none") = 0 Then AddKey d, CStr(t), v
            Next t
        End If
    Next r
    Set LoadRoleGroups = d
Failed:
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
End Function

Private Function YN(c As Range) As String
    If LCase$(Trim$(CStr(c.Value))) = "yes" Then YN = "Y" Else YN = "N"
End Function

Private Sub AddKey(d As Object, ByVal name As String, v As Variant)
    Dim k As String
    k = RoleKey(name)
    If k <> "" And Not d.Exists(k) Then d.Add k, v
End Sub

' "Team Coordinator  / Schedular" -> "teamcoordinatorschedular"
Private Function RoleKey(ByVal s As String) As String
    Dim i As Long, ch As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then RoleKey = RoleKey & ch
    Next i
End Function

' Finds the role for what's typed in column G: as typed, without " - notes", without PRN / Part Time,
' and through ROLE_ALIASES. Returns Empty if there's no match.
Private Function FindRole(d As Object, ByVal job As String) As Variant
    Dim noNote As String, noPrn As String, w As Variant, c As Variant, p As Variant, parts() As String
    noNote = Trim$(job)
    If InStr(noNote, " - ") > 0 Then noNote = Trim$(Left$(noNote, InStr(noNote, " - ") - 1))
    noPrn = " " & Replace(noNote, "PRN-", "PRN ", 1, -1, vbTextCompare) & " "
    For Each w In Array("(PRN)", "PRN", "Part Time", "Part-Time")
        noPrn = Replace(noPrn, " " & w & " ", " ", 1, -1, vbTextCompare)
    Next w
    noPrn = Application.WorksheetFunction.Trim(noPrn)
    For Each c In Array(job, noNote, noPrn)
        If d.Exists(RoleKey(CStr(c))) Then FindRole = d(RoleKey(CStr(c))): Exit Function
        For Each p In Split(ROLE_ALIASES, ";")
            parts = Split(CStr(p), "=")
            If UBound(parts) = 1 Then
                If StrComp(Trim$(parts(0)), Trim$(CStr(c)), vbTextCompare) = 0 Then
                    If d.Exists(RoleKey(parts(1))) Then FindRole = d(RoleKey(parts(1))): Exit Function
                End If
            End If
        Next p
    Next c
End Function

' A real phone IMEI: 15 digits that pass the IMEI check digit (laptop serials don't)
Private Function IsPhoneImei(v As Variant) As Boolean
    Dim s As String, i As Long, d As Long, t As Long
    If IsEmpty(v) Or IsError(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbDecimal Then s = Format$(v, "0") Else s = Trim$(CStr(v))
    s = Replace(Replace(s, " ", ""), "-", "")
    If Len(s) <> 15 Or s Like "*[!0-9]*" Then Exit Function
    For i = 15 To 1 Step -1
        d = CLng(Mid$(s, i, 1))
        If (15 - i) Mod 2 = 1 Then
            d = d * 2
            If d > 9 Then d = d - 9
        End If
        t = t + d
    Next i
    IsPhoneImei = (t Mod 10 = 0)
End Function

Private Function Quote(ByVal s As String) As String
    Quote = """" & Replace(s, """", """""") & """"
End Function
