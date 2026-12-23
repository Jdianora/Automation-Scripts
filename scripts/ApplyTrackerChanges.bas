Attribute VB_Name = "ApplyTrackerChanges"
Option Explicit

' =====================================================================
'  ApplyTrackerChanges - applies the audit's change list to your live
'  Asset Tracker, matching every change by IMEI (not row number).
'
'  1. Open your live Asset Tracker.
'  2. Run this macro and pick "Tracker Changes 2026-12-03.xlsx".
'  Each change is only made if the cell still holds the value it had at
'  audit time, so anything edited since then is skipped, not overwritten.
'  The Result column in the changes file says what happened to each line.
'  Nothing is saved automatically - review, then save the tracker.
'
'  Field "Serial / IMEI" changes column A itself (Old Value = what is
'  there now, New Value = the corrected IMEI / serial). It is skipped if
'  the new value is already on another row.
' =====================================================================

Sub ApplyTrackerChanges()
    Dim chgPath As Variant, wbC As Workbook, wsC As Worksheet
    Dim wbT As Workbook, wsT As Worksheet, wb As Workbook, sh As Worksheet
    Dim cImei As Long, cName As Long, cType As Long, cStatus As Long, cUser As Long, cComm As Long
    Dim idx As Object, r As Long, lastC As Long, lastT As Long, tr As Long, col As Long
    Dim imei As String, fld As String, oldV As String, newV As String, cur As String
    Dim nApplied As Long, nDone As Long, nSkipped As Long, nAdded As Long
    Dim wasProt As Boolean, pw As String
    Dim aFC As Boolean, aFCol As Boolean, aFR As Boolean, aIR As Boolean, aDR As Boolean, aSort As Boolean, aFilt As Boolean

    ' ---- the tracker: the open workbook with a Master tab ----
    For Each wb In Workbooks
        For Each sh In wb.Worksheets
            If StrComp(sh.Name, "Master", vbTextCompare) = 0 Then
                If InStr(1, CStr(sh.Range("A1").Value), "Serial", vbTextCompare) > 0 Then Set wbT = wb: Set wsT = sh
            End If
        Next sh
        If Not wbT Is Nothing Then Exit For
    Next wb
    If wbT Is Nothing Then
        MsgBox "Open your live Asset Tracker first, then run this again.", vbExclamation, "Apply Tracker Changes"
        Exit Sub
    End If

    ' ---- the changes file ----
    chgPath = Application.GetOpenFilename("Excel files (*.xlsx), *.xlsx", , "Pick the Tracker Changes file")
    If chgPath = False Then Exit Sub
    Set wbC = Workbooks.Open(chgPath)
    Set wsC = wbC.Worksheets("Changes")
    lastC = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row

    If MsgBox("Apply " & lastC - 1 & " changes to:" & vbCrLf & wbT.Name & "?" & vbCrLf & vbCrLf & _
              "Anything edited since the audit is skipped, not overwritten." & vbCrLf & _
              "Nothing is saved until you save the tracker yourself.", vbYesNo + vbQuestion, "Apply Tracker Changes") = vbNo Then Exit Sub

    ' ---- columns by header ----
    cImei = HeaderCol(wsT, "Serial Number"): cName = HeaderCol(wsT, "Device Name"): cType = HeaderCol(wsT, "Device Type")
    cStatus = HeaderCol(wsT, "Status"): cUser = HeaderCol(wsT, "Assigned User"): cComm = HeaderCol(wsT, "Comments")
    If cImei * cName * cType * cStatus * cComm = 0 Then   ' Assigned User is optional
        MsgBox "Couldn't find all the column headers on Master (Serial Number, Device Name, Device Type, Status, Comments).", vbExclamation
        Exit Sub
    End If

    ' ---- unlock Master if protected (put the protection back the same way at the end) ----
    wasProt = wsT.ProtectContents
    If wasProt Then
        With wsT.Protection    ' remember how it's protected before unlocking
            aFC = .AllowFormattingCells: aFCol = .AllowFormattingColumns: aFR = .AllowFormattingRows
            aIR = .AllowInsertingRows: aDR = .AllowDeletingRows: aSort = .AllowSorting: aFilt = .AllowFiltering
        End With
        On Error Resume Next
        wsT.Unprotect ""
        On Error GoTo 0
        If wsT.ProtectContents Then
            pw = InputBox("The Master tab is password-protected. Enter its password:", "Apply Tracker Changes")
            On Error Resume Next
            wsT.Unprotect pw
            On Error GoTo 0
            If wsT.ProtectContents Then MsgBox "That password didn't work. Nothing was changed.", vbExclamation: Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' ---- IMEI -> row ----
    Set idx = CreateObject("Scripting.Dictionary")
    lastT = wsT.Cells(wsT.Rows.Count, cImei).End(xlUp).Row
    For tr = 2 To lastT
        imei = NormKey(wsT.Cells(tr, cImei).Value)
        If imei <> "" And Not idx.Exists(imei) Then idx.Add imei, tr
    Next tr

    ' ---- apply each change ----
    For r = 2 To lastC
        imei = NormKey(wsC.Cells(r, 1).Value)
        fld = Trim$(CStr(wsC.Cells(r, 2).Value))
        oldV = Trim$(CStr(wsC.Cells(r, 3).Value))
        newV = Trim$(CStr(wsC.Cells(r, 4).Value))
        If imei = "" Then GoTo NextChange

        If fld = "New Device" Then
            If idx.Exists(imei) Then
                wsC.Cells(r, 7).Value = "Skipped - already on the tracker (row " & idx(imei) & ")": nSkipped = nSkipped + 1
            Else
                lastT = lastT + 1
                wsT.Cells(lastT, cImei).NumberFormat = "@"
                wsT.Cells(lastT, cImei).Value = CStr(wsC.Cells(r, 1).Value)
                wsT.Cells(lastT, cType).Value = CStr(wsC.Cells(r, 5).Value)
                wsT.Cells(lastT, cStatus).Value = newV
                wsT.Cells(lastT, cComm).Value = CStr(wsC.Cells(r, 6).Value)
                idx.Add imei, lastT
                wsC.Cells(r, 7).Value = "Added on row " & lastT: nAdded = nAdded + 1
            End If
            GoTo NextChange
        End If

        If Not idx.Exists(imei) Then
            wsC.Cells(r, 7).Value = "Skipped - IMEI not on the tracker": nSkipped = nSkipped + 1: GoTo NextChange
        End If

        If fld = "Serial / IMEI" Or fld = "IMEI" Or fld = "Serial" Then
            tr = idx(imei)
            If newV = "" Then
                wsC.Cells(r, 7).Value = "Skipped - no new IMEI / serial": nSkipped = nSkipped + 1
            ElseIf NormKey(newV) = imei Then
                wsC.Cells(r, 7).Value = "Already done (row " & tr & ")": nDone = nDone + 1
            ElseIf idx.Exists(NormKey(newV)) Then
                wsC.Cells(r, 7).Value = "Skipped - " & newV & " is already on row " & idx(NormKey(newV)): nSkipped = nSkipped + 1
            Else
                wsT.Cells(tr, cImei).NumberFormat = "@"
                wsT.Cells(tr, cImei).Value = newV
                idx.Remove imei
                idx.Add NormKey(newV), tr
                wsC.Cells(r, 7).Value = "Applied (row " & tr & ")": nApplied = nApplied + 1
            End If
            GoTo NextChange
        End If

        Select Case fld
            Case "Device Name": col = cName
            Case "Device Type": col = cType
            Case "Status": col = cStatus
            Case "Assigned User"
                col = cUser
                If col = 0 Then wsC.Cells(r, 7).Value = "Skipped - this tracker has no Assigned User column": nSkipped = nSkipped + 1: GoTo NextChange
            Case "Comments": col = cComm
            Case Else: wsC.Cells(r, 7).Value = "Skipped - unknown field": nSkipped = nSkipped + 1: GoTo NextChange
        End Select
        tr = idx(imei)
        cur = Trim$(CStr(wsT.Cells(tr, col).Value))
        If cur = newV Then
            wsC.Cells(r, 7).Value = "Already done (row " & tr & ")": nDone = nDone + 1
        ElseIf cur <> oldV Then
            wsC.Cells(r, 7).Value = "Skipped - changed since the audit (now: " & cur & ")": nSkipped = nSkipped + 1
        Else
            If newV = "" Then wsT.Cells(tr, col).ClearContents Else wsT.Cells(tr, col).Value = newV
            wsC.Cells(r, 7).Value = "Applied (row " & tr & ")": nApplied = nApplied + 1
        End If
NextChange:
    Next r

    ' ---- make sure "Network Locked" is in the Status dropdown list ----
    AddToStatusList wbT, "Network Locked"

    ' ---- put protection back ----
    If wasProt Then
        wsT.Protect Password:=pw, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
            AllowFormattingCells:=aFC, AllowFormattingColumns:=aFCol, AllowFormattingRows:=aFR, _
            AllowInsertingRows:=aIR, AllowDeletingRows:=aDR, AllowSorting:=aSort, AllowFiltering:=aFilt
    End If
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    wbT.Activate

    MsgBox "Done:" & vbCrLf & _
           "  Applied: " & nApplied & vbCrLf & _
           "  New devices added: " & nAdded & vbCrLf & _
           "  Already done: " & nDone & vbCrLf & _
           "  Skipped: " & nSkipped & IIf(nSkipped > 0, "  (see the Result column in the changes file)", "") & vbCrLf & vbCrLf & _
           "Review the tracker, then save it.", vbInformation, "Apply Tracker Changes"
End Sub

Private Function HeaderCol(ws As Worksheet, txt As String) As Long
    Dim c As Long
    For c = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If InStr(1, CStr(ws.Cells(1, c).Value), txt, vbTextCompare) > 0 Then HeaderCol = c: Exit Function
    Next c
End Function

' Same IMEI whether stored as a number or text
Private Function NormKey(v As Variant) As String
    Dim s As String, i As Long, ch As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbDecimal Then s = Format$(v, "0") Else s = UCase$(Trim$(CStr(v)))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z0-9]" Then NormKey = NormKey & ch
    Next i
End Function

Private Sub AddToStatusList(wb As Workbook, statusName As String)
    Dim ws As Worksheet, r As Long, lastR As Long
    On Error Resume Next
    Set ws = wb.Worksheets("Lists")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    On Error Resume Next                 ' if the Lists tab is locked, just skip this
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), statusName, vbTextCompare) = 0 Then Exit Sub
    Next r
    ws.Cells(lastR + 1, 1).Value = statusName
End Sub
