Attribute VB_Name = "PacketsToTeams"
Option Explicit

' =====================================================================
'  QueuePacketsForTeams - select the new hires on the Onboarding tab and run it.
'  For each person it finds their orientation packet and queues:
'    branch (column F), start date (A), last name (D), tracking (S) and the packet.
'  Then run Send-NewHirePackets.ps1 (T = test, L = live). It posts ONE message per
'  branch with everyone queued for that branch (remote / RMT starts go to their manager):
'        New Hire Info 12-07
'        Henry - 1111 1111 1111
'  with the packets attached, shared with everyone in the chat.
' =====================================================================

Private Const AUTOMATION_FOLDER As String = "365 Automation"     ' C:\Users\<you>\365 Automation (or a full path)
Private Const ONBOARD_SHEET As String = "Onboarding"
Private Const M_DATE As String = "A"          ' start date
Private Const M_FIRST As String = "C"
Private Const M_LAST As String = "D"
Private Const M_BRANCH As String = "F"        ' orientation branch -> which chat (RMT / Remote -> their manager instead)
Private Const M_MANAGER As String = "H"       ' manager - remote starts are sent to them directly
Private Const M_EMAIL As String = "L"
Private Const M_TRACKING As String = "S"
' Where the PDF macro saves packets: <this folder>\<start date folder>\First_Last_Packet.pdf
Private Const PACKET_ROOT As String = "Contoso Health\IT Onboarding - Documents"   ' inside C:\Users\<you>
Private Const DATE_FOLDER_FORMATS As String = "mm-dd-yy|mm-dd-yyyy|yyyy-mm-dd"    ' tried in this order

Sub QueuePacketsForTeams()
    Dim ws As Worksheet, rng As Range, cell As Range, fso As Object
    Dim folder As String, queue As String, csvPath As String, f As Integer, n As Long
    Dim firstName As String, lastName As String, branch As String, tracking As String, email As String
    Dim startV As Variant, startTxt As String, pdf As String, note As String
    Dim noPacket As String, noTracking As String, noBranch As String, mgr As String

    Set ws = ActiveSheet
    If StrComp(Trim$(ws.Name), ONBOARD_SHEET, vbTextCompare) <> 0 Then
        MsgBox "Run this from the " & ONBOARD_SHEET & " tab.", vbExclamation
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection.EntireRow, ws.UsedRange, ws.Columns(1))
    If rng Is Nothing Then
        MsgBox "Select a cell in one or more new hire rows first.", vbExclamation
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = Trim$(AUTOMATION_FOLDER)
    If InStr(folder, ":") = 0 And Left$(folder, 2) <> "\\" Then folder = Environ$("USERPROFILE") & "\" & folder
    If Not fso.FileExists(folder & "\Send-NewHirePackets.ps1") Then
        MsgBox "Send-NewHirePackets.ps1 isn't in:" & vbCrLf & folder, vbExclamation
        Exit Sub
    End If
    queue = folder & "\Teams Queue"
    If Not fso.FolderExists(queue) Then fso.CreateFolder queue
    csvPath = queue & "\packets_" & Format$(Now, "yyyy-mm-dd_hhnnss") & ".csv"

    f = FreeFile
    Open csvPath For Output As #f
    Print #f, "Name,LastName,Email,StartDate,Branch,Tracking,PacketPath,Note,Manager"
    For Each cell In rng.Cells
        If cell.Row > 1 And Not cell.EntireRow.Hidden Then
            firstName = Trim$(CStr(ws.Range(M_FIRST & cell.Row).Value))
            lastName = Trim$(CStr(ws.Range(M_LAST & cell.Row).Value))
            If firstName <> "" Or lastName <> "" Then
                branch = UCase$(Trim$(CStr(ws.Range(M_BRANCH & cell.Row).Value)))
                tracking = Trim$(ws.Range(M_TRACKING & cell.Row).Text)
                email = Trim$(CStr(ws.Range(M_EMAIL & cell.Row).Value))
                mgr = Application.WorksheetFunction.Trim(CStr(ws.Range(M_MANAGER & cell.Row).Value))
                startV = ws.Range(M_DATE & cell.Row).Value
                If IsDate(startV) Then startTxt = Format$(CDate(startV), "mm-dd") Else startTxt = ""
                pdf = FindPacket(fso, startV, firstName, lastName)
                note = ""
                If pdf = "" Then note = "Packet not found": noPacket = noPacket & vbCrLf & "  - " & firstName & " " & lastName
                If tracking = "" Then noTracking = noTracking & vbCrLf & "  - " & firstName & " " & lastName
                If branch = "" Then noBranch = noBranch & vbCrLf & "  - " & firstName & " " & lastName
                Print #f, Q(firstName & " " & lastName) & "," & Q(lastName) & "," & Q(email) & "," & Q(startTxt) & "," & _
                          Q(branch) & "," & Q(tracking) & "," & Q(pdf) & "," & Q(note) & "," & Q(mgr)
                n = n + 1
            End If
        End If
    Next cell
    Close #f

    If n = 0 Then
        fso.DeleteFile csvPath
        MsgBox "The selected rows don't have any names.", vbExclamation
        Exit Sub
    End If
    MsgBox n & " new hire(s) queued for Teams." & vbCrLf & vbCrLf & _
           IIf(noPacket <> "", "No packet found yet (run the PDF macro first):" & noPacket & vbCrLf & vbCrLf, "") & _
           IIf(noTracking <> "", "No tracking number in column " & M_TRACKING & ":" & noTracking & vbCrLf & vbCrLf, "") & _
           IIf(noBranch <> "", "No branch in column " & M_BRANCH & " (can't pick a chat):" & noBranch & vbCrLf & vbCrLf, "") & _
           "Next: run Send-NewHirePackets.ps1 in" & vbCrLf & folder, vbInformation, "Packets to Teams"
End Sub

' <IT Onboarding>\<start date folder>\First_Last_Packet.pdf - tries each date format, then any folder
Private Function FindPacket(fso As Object, startV As Variant, firstName As String, lastName As String) As String
    Dim root As String, fileName As String, fmt As Variant, p As String, sub1 As Object, best As String, bestDate As Date
    root = Environ$("USERPROFILE") & "\" & PACKET_ROOT
    If Not fso.FolderExists(root) Then Exit Function
    fileName = CleanFileName(firstName & "_" & lastName) & "_Packet.pdf"
    If IsDate(startV) Then
        For Each fmt In Split(DATE_FOLDER_FORMATS, "|")
            p = root & "\" & Format$(CDate(startV), CStr(fmt)) & "\" & fileName
            If fso.FileExists(p) Then FindPacket = p: Exit Function
        Next fmt
    End If
    For Each sub1 In fso.GetFolder(root).SubFolders          ' fall back: newest copy in any folder
        p = sub1.Path & "\" & fileName
        If fso.FileExists(p) Then
            If best = "" Or fso.GetFile(p).DateLastModified > bestDate Then best = p: bestDate = fso.GetFile(p).DateLastModified
        End If
    Next sub1
    FindPacket = best
End Function

Private Function CleanFileName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, c, "")
    Next c
    CleanFileName = Trim$(s)
End Function

Private Function Q(ByVal s As String) As String
    Q = """" & Replace(s, """", """""") & """"
End Function
