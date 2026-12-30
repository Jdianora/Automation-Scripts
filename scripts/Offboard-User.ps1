<#
  Offboard-User.ps1 - offboards a termed user, one email at a time.

  HOW TO RUN (from the 365 Automation folder):
      .\Offboard-User.ps1              type an email, check what it found, type Y, and it offboards them
      .\Offboard-User.ps1 -TestOnly    the same, but only shows what it WOULD do - nothing is changed
      .\Offboard-User.ps1 -CalendarOnly jane.doe@contoso.com
                                       re-runs just the "decline their meetings" step (if it ran out of time)

  For each user it:
    1. Finds them in 365 and shows you everything first (title, manager, mailbox, licenses, groups,
       devices on the Asset Tracker, software for their role). Nothing changes until you type Y.
    2. Blocks sign-in, resets the password and signs them out everywhere.
    3. Cancels the meetings they organized (attendees get the cancellation) and declines the meetings
       they were invited to (organizers see them drop off).
    4. Converts the mailbox to a shared mailbox, gives the manager Full Access (shows up in the manager's
       Outlook by itself) and hides it from the address book.
    5. Clears their phone numbers from their 365 profile.
    6. Removes them from all groups and distribution lists.
    7. Removes their licenses - unless the mailbox is over 50 GB or has an archive.
       LIT HOLD users (asked on the confirm screen) are handled differently: they get Exchange Online (Plan 2)
       in place of their other licenses, Litigation Hold is turned on, their calendar and email are not
       touched (no cancelling / declining), and their devices go to Pending Lit Hold - Not Turned In.
    8. Adds a row to the Termination Spreadsheet (HR SharePoint): User (A), Term Date (B), Manager (E).
    9. Updates the Asset Tracker (Master tab only): their In Use devices -> Termed - Not Turned In and
       "Updated <date>" in Comments. If you have the tracker open, it updates and saves your open copy.
   10. Posts an equipment request to their branch's New Hire chat (remote = the manager's 1:1 chat).
   11. Shows what's left by hand: lock devices (Okta / Knox), remove software for their role, and asks
       about call forwarding (gives the manager's number if Y). Then it asks for the next email.
   12. Logs it in Offboarding Log.xlsx: the Log tab gets one row per user (name, email, devices provided,
       who ran it, what was done, the to-do list) and the Changes tab gets every change made,
       old value -> new value, to undo if something breaks.
       Emails everyone in $NotifyEmail when someone else runs it.

  Needs: Exchange admin + User admin + Groups admin + License admin (or Global admin).
  Module (installed automatically the first time): ExchangeOnlineManagement. Microsoft 365 / Graph calls use the
  sign-in library that comes with it, so the Graph PowerShell module isn't needed (the two clash on some PCs).
  Excel is NOT needed. The Asset Tracker, roles sheet and Locations file are read from the synced IT folders,
  and the Asset Tracker, Offboarding Log and Termination Spreadsheet are written through SharePoint online, so
  they can be open by others and the tracker's sheet protection doesn't get in the way. You need edit access
  to those files and the IT Team / IT Onboarding libraries synced.
#>
param(
    [switch]$TestOnly,
    [string]$CalendarOnly,
    [switch]$SwitchUser          # sign in as a different Microsoft 365 account (browser account picker)
)
$ErrorActionPreference = 'Stop'
$ScriptVersion = '2026-12-30'          # shown at the start, in the log and in the email - tells you who's on an old copy
# keep the window open if anything goes wrong, so you can read the error
trap { Write-Host "`nERROR: $(($_.Exception.Message -split "`n")[0])" -ForegroundColor Red; Write-Host "  at line $($_.InvocationInfo.ScriptLineNumber)" -ForegroundColor DarkGray; Read-Host 'Press Enter to close'; break }

# ---------------- settings ----------------
$SyncRoot       = Join-Path $env:USERPROFILE 'Contoso Health'      # where the SharePoint libraries sync
$OffboardFolder = Join-Path $SyncRoot 'IT - Documents\05 - Onboarding, Offboarding and Replacement Devices'
$TermSheetUrl   = 'https://contoso.sharepoint.com/sites/HumanResources/HR%20DOCS/Termination%20Spreadsheet.xlsx'   # edited in SharePoint directly - no sync needed
$TermSheetTab   = 'Devices Returned'    # tab the termed users go on (next empty row)
$TermColUser    = 1                     # A
$TermColDate    = 2                     # B
$TermColManager = 5                     # E
$TermUserIs     = 'Name'                # what goes in column A: 'Name' (Jane Doe) or 'Email'
$TrackerPath    = Join-Path $SyncRoot 'IT - Documents\02 - Assets & Devices\Asset_Tracker.xlsx'   # the .xlsm is still used if there's no .xlsx
$TrackerTab     = 'Master'
$RolesPath      = Join-Path $OffboardFolder 'Onboarding\New Hire IT What is needed.xlsm'
$RolesTab       = 'New Hire'            # A = role, B = department, C = Account Needs (software), header row 3
$NewTrackerStatus = 'Termed - Not Turned In'
$LitHoldTrackerStatus = 'Pending Lit Hold - Not Turned In'   # device status for Lit Hold users
$LitHoldSku     = 'EXCHANGEENTERPRISE'  # Exchange Online (Plan 2) - what Lit Hold users are given (keeps the mailbox on hold)
$HideFromGAL    = $true
$ClearFields    = @('mobilePhone', 'businessPhones')     # 365 profile fields emptied (title / department are kept for records)
$LogBookPath    = Join-Path $OffboardFolder 'Offboarding\Offboarding Log.xlsx'   # Log tab = one row per user (what was printed), Changes tab = every change old -> new
$TrackerPassword = ''                   # Master tab protection password ('' = asks once per run, never saved)
# who gets the summary email whenever someone ELSE runs it - add more addresses separated by commas,
# e.g. @('Alex.Admin@contoso.com', 'Jane.Doe@contoso.com')
$NotifyEmail    = @('Alex.Admin@contoso.com')
$NotifyOnTestRuns = $false                              # $true = also email for -TestOnly runs
$CalendarYears  = 3                     # how far ahead to cancel / decline meetings

# Teams - same rules as Send-NewHirePackets.ps1 (and it reads the same "Teams Chats.csv" if you have one)
$ChatMustContain = 'New Hire|New User'
$TestChatName    = ''                   # e.g. 'Packet Test' - while set, the equipment request goes to this chat instead
$BranchAliases   = @{ 'NORTHSIDE' = 'NTH'; 'SUMMIT' = 'SMT'; 'LAKEVIEW' = 'LKV'; 'BAYSIDE' = 'BAY'; 'RIVERTON' = 'RVT'; 'HBX' = 'HBR'; 'HARBOR' = 'HBR' }
$RemoteBranches  = @('RMT', 'REMOTE')
$FollowUpDays    = 3                    # already asked this many days ago (or more) -> post the follow-up instead
# 365 Office field -> branch code, from the same locations file the PDF / phone macros use (A = full name, C = code)
$LocationsFile   = 'Locations and Phone numbers.ods'      # looked for next to this script, then in the New Hire Automation folder
$LocationsFolder2 = 'IT Onboarding - Documents\New Hire Automation'

# folder this script (or the .exe made from it) is in
$here = if ($PSScriptRoot) { $PSScriptRoot } else {
    $exe = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    if ($exe -and $exe -notmatch '(?i)\\(powershell|pwsh)(_ise)?\.exe$') { Split-Path -Parent $exe } else { (Get-Location).Path } }
# results (checklists + CSV backups) go in the shared Automations\Results folder;
# if that folder can't be written to, they go in the person's own user folder instead
$ResultsFolder = Join-Path $OffboardFolder 'Offboarding\Automations\Results'
$ResultsFallback = Join-Path $env:USERPROFILE 'Offboarding Results'
$G             = 'https://graph.microsoft.com/v1.0'
$script:xl     = $null
$script:rows   = @()

# ---------------- Microsoft 365 (Graph) sign-in ----------------
# Uses the sign-in library (MSAL) that the Exchange module already loaded, with Microsoft's
# "Graph Command Line Tools" app - the same app Connect-MgGraph uses, so nothing new to approve.
$GraphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$GraphScopes = [string[]]@('User.ReadWrite.All', 'Directory.AccessAsUser.All', 'GroupMember.ReadWrite.All', 'Group.Read.All',
    'Organization.Read.All', 'Calendars.ReadWrite.Shared', 'Files.ReadWrite.All', 'Sites.ReadWrite.All', 'Mail.Send',
    'Chat.ReadBasic', 'Chat.Read', 'ChatMember.Read', 'ChatMessage.Send' | ForEach-Object { "https://graph.microsoft.com/$_" })
function Get-ConsoleHandle {
    # the window the Windows sign-in pop-up should sit on top of
    if (-not ('Offboard.ConsoleWnd' -as [type])) {
        Add-Type -Namespace Offboard -Name ConsoleWnd -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
'@
    }
    return [Offboard.ConsoleWnd]::GetAncestor([Offboard.ConsoleWnd]::GetConsoleWindow(), 3)
}
function Connect-Graph([string]$hint, [switch]$Browser) {
    # Default: the Windows sign-in (same as before) - signs in with the account you're logged into Windows
    # with, usually without asking. -Browser (used by -SwitchUser) or if Windows sign-in isn't available:
    # a browser tab instead.
    $useBroker = $false
    $bld = [Microsoft.Identity.Client.PublicClientApplicationBuilder]::Create($GraphClientId)
    $bld = $bld.WithAuthority('https://login.microsoftonline.com/organizations', $true)
    if (-not $Browser) {
        try {
            $opts = New-Object Microsoft.Identity.Client.BrokerOptions ([Microsoft.Identity.Client.BrokerOptions+OperatingSystems]::Windows)
            $bld = [Microsoft.Identity.Client.Broker.BrokerExtension]::WithBroker($bld, $opts)
            $bld = $bld.WithRedirectUri("ms-appx-web://microsoft.aad.brokerplugin/$GraphClientId")
            $useBroker = $true
        } catch {
            $bld = [Microsoft.Identity.Client.PublicClientApplicationBuilder]::Create($GraphClientId)
            $bld = $bld.WithAuthority('https://login.microsoftonline.com/organizations', $true)
        }
    }
    if (-not $useBroker) { $bld = $bld.WithRedirectUri('http://localhost') }
    $script:msal = $bld.Build()

    if ($useBroker) {
        # 1) silent: the account already signed in to Windows / Exchange
        try {
            $acct = $null
            if ($hint) { $acct = @($script:msal.GetAccountsAsync().GetAwaiter().GetResult()) | Where-Object { $_.Username -ieq $hint } | Select-Object -First 1 }
            if (-not $acct) { $acct = [Microsoft.Identity.Client.PublicClientApplication]::OperatingSystemAccount }
            $t = $script:msal.AcquireTokenSilent($GraphScopes, $acct).ExecuteAsync().GetAwaiter().GetResult()
            if (-not $hint -or $t.Account.Username -ieq $hint) { $script:tok = $t; return $t.Account.Username }
        } catch {}
    }
    # 2) interactive: Windows sign-in pop-up (or browser tab)
    $b = $script:msal.AcquireTokenInteractive($GraphScopes)
    if ($useBroker) { $b = $b.WithParentActivityOrWindow((Get-ConsoleHandle)) } else { $b = $b.WithUseEmbeddedWebView($false) }
    if ($hint) { $b = $b.WithLoginHint($hint) } else { $b = $b.WithPrompt([Microsoft.Identity.Client.Prompt]::SelectAccount) }
    $script:tok = $b.ExecuteAsync().GetAwaiter().GetResult()
    return $script:tok.Account.Username
}
function Get-GraphToken {
    if ($script:tok.ExpiresOn -lt [DateTimeOffset]::UtcNow.AddMinutes(5)) {
        $script:tok = $script:msal.AcquireTokenSilent($GraphScopes, $script:tok.Account).ExecuteAsync().GetAwaiter().GetResult()
    }
    return $script:tok.AccessToken
}
# same name and parameters as the Graph module's command, so the rest of the script is unchanged
function Invoke-MgGraphRequest {
    param([string]$Method = 'GET', [string]$Uri, $Body, [string]$ContentType = 'application/json', [hashtable]$Headers)
    $h = @{ Authorization = "Bearer $(Get-GraphToken)" }
    if ($Headers) { foreach ($k in $Headers.Keys) { $h[$k] = $Headers[$k] } }
    $req = @{ Method = $Method; Uri = $Uri; Headers = $h; UseBasicParsing = $true; ErrorAction = 'Stop' }
    if ($null -eq $Body -and $Method -match '^(?i)(POST|PATCH|PUT)$') { $Body = '' }   # Graph wants a length on these
    if ($null -ne $Body) { $req.Body = [Text.Encoding]::UTF8.GetBytes([string]$Body); $req.ContentType = "$ContentType; charset=utf-8" }
    try { return Invoke-RestMethod @req }
    catch {
        $m = $_.ErrorDetails.Message
        try { $j = $m | ConvertFrom-Json; if ($j.error.message) { $m = "$($j.error.code): $($j.error.message)" } } catch {}
        if (-not $m) { $m = $_.Exception.Message }
        throw $m
    }
}

# ---------------- helpers ----------------
function GetAll([string]$uri) {
    $out = @()
    while ($uri) { $r = Invoke-MgGraphRequest -Method GET -Uri $uri; $out += $r.value; $uri = $r.'@odata.nextLink' }
    return $out
}
function Letters([string]$s) { ($s -replace '[^A-Za-z]', '').ToLower() }
function SafeName([string]$s) { ($s -replace '[^\w\s\.-]', '').Trim() }
function Html([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }
function FirstLine($e) { ((("" + $e.Exception.Message) -split "`n")[0]).Trim() }
function CellText($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) { if ($v -eq [math]::Floor($v)) { return ('{0:0}' -f $v) } else { return "$v" } }
    return ("" + $v).Trim()
}
function New-Password {
    $c = [char[]]'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%*'
    $b = New-Object byte[] 24
    [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($b)
    return (-join ($b | ForEach-Object { $c[$_ % $c.Length] })) + 'Aa1!'
}
function Ask([string]$q, [string]$default) {
    $a = Read-Host ($(if ($default) { "$q [$default]" } else { $q }))
    if ([string]::IsNullOrWhiteSpace($a)) { return $default } else { return $a.Trim() }
}
function Log([string]$step, [string]$result, [string]$detail) {
    $color = switch ($result) { 'Done' { 'Green' } 'Preview' { 'Cyan' } 'Skipped' { 'Yellow' } default { 'Red' } }
    Write-Host ("  {0,-22} {1,-8} {2}" -f $step, $result, $detail) -ForegroundColor $color
    $script:rows += [pscustomobject]@{ RunBy = $script:runBy; User = $script:cur; Step = $step; Result = $result; Detail = $detail; Time = (Get-Date -Format 'MM/dd/yyyy h:mm tt') }
}
function Run-Step([string]$stepName, [string]$previewText, [scriptblock]$action) {
    if ($TestOnly) { Log $stepName 'Preview' $previewText; return }
    try { $d = & $action; Log $stepName 'Done' (($d | Where-Object { $_ }) -join '; ') }
    catch { Log $stepName 'FAILED' (FirstLine $_) }
}

# every change is recorded: old value -> new value, so anything can be put back
$script:changes = @()
function Track([string]$system, [string]$item, [string]$field, $old, $new) {
    $script:changes += [pscustomobject]@{
        Date = (Get-Date -Format 'MM/dd/yyyy h:mm:ss tt'); RunBy = $script:runBy; TermedUser = $script:curName; Email = $script:cur
        System = $system; Item = $item; Field = $field; OldValue = ("" + $old); NewValue = ("" + $new)
    }
}
function Save-Csv($rows, [string]$name) {
    # local backup copy in Results (always)
    if ($rows) { $rows | Export-Csv -LiteralPath (Join-Path $ResultsFolder $name) -NoTypeInformation -Append }
}

# ---------------- Excel ----------------
function Register-ComRetry {
    # Excel says "Call was rejected by callee" (RPC_E_CALL_REJECTED) while it's busy - e.g. still opening a
    # file OneDrive is downloading. This standard OLE message filter makes Windows wait and retry the call
    # (for up to a minute) instead of failing.
    if (-not ('Offboard.MessageFilter' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Offboard {
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter {
        [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
        [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
        [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
    }
    public class MessageFilter : IOleMessageFilter {
        [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
        public static void Register() { IOleMessageFilter old; CoRegisterMessageFilter(new MessageFilter(), out old); }
        public static void Revoke() { IOleMessageFilter old; CoRegisterMessageFilter(null, out old); }
        int IOleMessageFilter.HandleInComingCall(int a, IntPtr b, int c, IntPtr d) { return 0; }
        int IOleMessageFilter.RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType) {
            if ((dwRejectType == 1 || dwRejectType == 2) && dwTickCount < 60000) { return 250; }   // try again in 0.25 s
            return -1;
        }
        int IOleMessageFilter.MessagePending(IntPtr a, int b, int c) { return 2; }
    }
}
'@
    }
    if (-not $script:comRetry) {
        if ([Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA') { [Offboard.MessageFilter]::Register(); $script:comRetry = $true }
    }
}
function Get-Excel {
    if (-not $script:comRetry) { try { Register-ComRetry } catch { Write-Host "  (couldn't set up the Excel retry: $(FirstLine $_))" -ForegroundColor DarkGray; $script:comRetry = $true } }
    if (-not $script:xl) {
        $script:xl = New-Object -ComObject Excel.Application
        $script:xl.Visible = $false
        $script:xl.DisplayAlerts = $false
        $script:xl.EnableEvents = $false
        $script:xl.AutomationSecurity = 3      # don't run the workbooks' macros
    }
    return $script:xl
}
function Invoke-ExcelJob([scriptblock]$job) {
    # Excel sometimes gets stuck (a hidden pop-up, a file still syncing, a leftover Excel from an earlier run):
    # "Call was rejected by callee" / "Microsoft Excel cannot access the file". Then: close the background
    # Excel, wait a moment, and try once more with a fresh one.
    try { return & $job }
    catch {
        if ((FirstLine $_) -notmatch '(?i)rejected by callee|cannot access the file|0x80010001|0x8001010A|RPC server') { throw }
        Write-Host "     Excel was busy ($(FirstLine $_)) - restarting it and trying again..." -ForegroundColor DarkGray
        Close-Excel
        Start-Sleep -Seconds 5
        return & $job
    }
}
function Close-Excel {
    if ($script:xl) {
        try { $script:xl.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:xl)
        $script:xl = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}
function Find-Sheet($wb, [string]$tab, [switch]$Quiet) {
    if (-not $tab) { return $wb.Worksheets.Item(1) }
    # match the tab name loosely (case / spaces / punctuation), the same way the PDF macro does
    $want = Letters $tab
    foreach ($w in $wb.Worksheets) { if ((Letters $w.Name) -eq $want) { return $w } }
    foreach ($w in $wb.Worksheets) { if ((Letters $w.Name).StartsWith($want)) { return $w } }
    if ($Quiet) { return $null }
    $names = @(); foreach ($w in $wb.Worksheets) { $names += $w.Name }
    throw "no '$tab' tab in $($wb.Name) - tabs are: $($names -join ', ')"
}
function Open-Workbook([string]$path, [string]$what) {
    # 1) already open in this person's own Excel? use that copy (saving it there is what unlocks it)
    $leaf = Split-Path -Leaf $path
    try { $live = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { $live = $null }
    if ($live -and $live -ne $script:xl) {
        foreach ($w in $live.Workbooks) {
            if ($w.Name -ieq $leaf) {
                if ($w.ReadOnly) { break }
                $a = Ask "  $what is open in your Excel - update it there and save it? (anything else you changed in it is saved too) Y/N" 'Y'
                if ($a -match '^(?i)y') { return @{ Wb = $w; Theirs = $true } }
                throw "$what is open in your Excel - skipped"
            }
        }
    }
    # 2) open it in the background
    while ($true) {
        $wb = (Get-Excel).Workbooks.Open($path, 0, $false)
        if (-not $wb.ReadOnly) { return @{ Wb = $wb; Theirs = $false } }
        $wb.Close($false)
        $a = Ask "  $what can't be edited right now (open read-only, or still syncing). Close it if you have it open, then R = retry, S = skip" 'R'
        if ($a -notmatch '^(?i)r') { throw "$what was locked - skipped" }
    }
}
function Close-Workbook($h, [switch]$Save) {
    if ($Save) { $h.Wb.Save() }
    if (-not $h.Theirs) { $h.Wb.Close($false) }
}
function Read-Tab([string]$path, [string]$tab) {
    $wb = (Get-Excel).Workbooks.Open($path, 0, $true)
    try { $ws = Find-Sheet $wb $tab; return , $ws.UsedRange.Value2 }
    finally { $wb.Close($false) }
}

function Find-Devices([string]$first, [string]$last) {
    $f = Letters $first; $l = Letters $last
    if (-not $f -or -not $l -or -not $script:tracker) { return @() }
    return @($script:tracker | Where-Object {
        $n = $_.Name
        if (-not $n) { return $false }
        $parts = $n -split '-'
        if ($n -match '^(?i)CH-' -and $parts.Count -ge 3) {
            # laptops: CH-BRANCH-FLAST (e.g. CH-RMT-BBOGERT, CH-Eau-KDALTON1)
            $rest = Letters (($parts[2..($parts.Count - 1)]) -join '')
            return ($rest.StartsWith($f.Substring(0, 1)) -and $rest.EndsWith($l) -and $rest.Length -le ($l.Length + 3))
        }
        # phones / tablets: First.Last_Android_1, First.Last_2
        return (Letters $n).StartsWith($f + $l)
    })
}

function Find-File([string]$path) {
    # the same file can sync under "Contoso Health" or under OneDrive - try both
    if (Test-Path -LiteralPath $path) { return $path }
    $rel = $path.Substring($SyncRoot.Length).TrimStart('\')
    foreach ($root in @($env:OneDriveCommercial, $env:OneDrive, $env:USERPROFILE)) {
        if ($root -and (Test-Path -LiteralPath (Join-Path $root $rel))) { return (Join-Path $root $rel) }
    }
    throw "file not found: $path"
}
function Get-TrackerLocal {
    # Asset_Tracker.xlsx (edited live online) - falls back to the old Asset_Tracker.xlsm if that's all there is
    try { return (Find-File $TrackerPath) }
    catch {
        $old = [IO.Path]::ChangeExtension($TrackerPath, '.xlsm')
        try { return (Find-File $old) } catch { throw "file not found: $TrackerPath" }
    }
}
function Get-Software([string]$role) {
    if (-not $role -or -not $script:roles) { return $null }
    $t = Letters $role
    $hit = $script:roles | Where-Object { (Letters $_.Title) -eq $t } | Select-Object -First 1
    if (-not $hit) { $hit = $script:roles | Where-Object { $_.Abbrevs -contains $t } | Select-Object -First 1 }
    if (-not $hit) { $hit = $script:roles | Where-Object { (Letters $_.Dept) -eq $t } | Select-Object -First 1 }
    if (-not $hit) { return $null }
    $items = @($hit.Accounts -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } |
               Where-Object { $_ -and $_ -notmatch '(?i)^(n/?a|none|office ?365|knox|\**\s*indicate via form)$' })
    return [pscustomobject]@{ Role = $hit.Title; Items = $items }
}

function Get-BranchCode([string]$office) {
    # same idea as the PDF macro: full location name <-> code
    if (-not $office) { return '' }
    # just "Contoso Health" = MET or remote - the main loop asks which
    $k = (Letters $office) -replace '^contoso(of)?', ''
    if (-not $k) { return '?MET' }
    if (-not $script:locs) { return '' }
    $hit = $script:locs | Where-Object { $_.Key -eq $k } | Select-Object -First 1
    if (-not $hit) { $hit = $script:locs | Where-Object { $_.Code -ieq $office.Trim() } | Select-Object -First 1 }
    if (-not $hit -and $k.Length -ge 4) { $hit = $script:locs | Where-Object { $_.Key.Length -ge 4 -and ($_.Key.Contains($k) -or $k.Contains($_.Key)) } | Select-Object -First 1 }
    if ($hit) { return $hit.Code } else { return '' }
}

# ================= Files without Excel =================
# The Asset Tracker, roles sheet and Locations file are read straight from the file (an .xlsx/.xlsm/.ods is a zip
# of XML files), and the Asset Tracker / Offboarding Log are written through SharePoint online. Excel isn't needed,
# so nothing can get stuck in a hidden Excel, and it works for people who only have Excel online.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$NsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function ColNum([string]$letters) { $n = 0; foreach ($ch in $letters.ToUpper().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }; return $n }
function Read-ZipXml($zip, [string]$name) {
    $e = $zip.GetEntry($name)
    if ($null -eq $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open())
    try { $txt = $sr.ReadToEnd() } finally { $sr.Close() }
    $x = New-Object Xml.XmlDocument
    $x.PreserveWhitespace = $true
    $x.LoadXml($txt)
    return , $x            # the comma stops PowerShell from unrolling the XML document
}
function Write-ZipXml($zip, [string]$name, $doc) {
    $e = $zip.GetEntry($name)
    if ($null -ne $e) { $e.Delete() }
    $n = $zip.CreateEntry($name)
    $w = New-Object IO.StreamWriter($n.Open(), (New-Object Text.UTF8Encoding $false))
    try { $doc.Save($w) } finally { $w.Close() }
}
function Get-XlsxSheetPath($zip, [string]$tab) {
    $wbx = Read-ZipXml $zip 'xl/workbook.xml'
    $sheets = @($wbx.GetElementsByTagName('sheet', $NsMain))
    $s = $null
    if ($tab) {
        $want = Letters $tab
        foreach ($x in $sheets) { if ((Letters $x.GetAttribute('name')) -eq $want) { $s = $x; break } }
        if ($null -eq $s) { foreach ($x in $sheets) { if ((Letters $x.GetAttribute('name')).StartsWith($want)) { $s = $x; break } } }
        if ($null -eq $s) { throw "no '$tab' tab - tabs are: " + (($sheets | ForEach-Object { $_.GetAttribute('name') }) -join ', ') }
    } else { $s = $sheets[0] }
    $rid = $s.GetAttribute('id', $NsRel)
    $rels = Read-ZipXml $zip 'xl/_rels/workbook.xml.rels'
    foreach ($r in $rels.DocumentElement.ChildNodes) {
        if ($r.LocalName -eq 'Relationship' -and $r.GetAttribute('Id') -eq $rid) {
            $t = $r.GetAttribute('Target')
            if ($t.StartsWith('/')) { return $t.TrimStart('/') } else { return 'xl/' + $t }
        }
    }
    throw "couldn't find the '$tab' tab's data in the file"
}
function Get-SharedStrings($zip) {
    $list = New-Object System.Collections.Generic.List[string]
    $x = Read-ZipXml $zip 'xl/sharedStrings.xml'
    if ($null -ne $x) {
        foreach ($si in $x.DocumentElement.ChildNodes) {
            if ($si.LocalName -ne 'si') { continue }
            $parts = @(); foreach ($t in $si.GetElementsByTagName('t', $NsMain)) { if ($t.ParentNode.LocalName -ne 'rPh') { $parts += $t.InnerText } }
            $list.Add(($parts -join ''))
        }
    }
    return , $list
}
function Get-CellValue($c, $ss) {
    $t = $c.GetAttribute('t')
    if ($t -eq 'inlineStr') { $parts = @(); foreach ($x in $c.GetElementsByTagName('t', $NsMain)) { $parts += $x.InnerText }; return ($parts -join '').Trim() }
    $v = $null
    foreach ($ch in $c.ChildNodes) { if ($ch.LocalName -eq 'v') { $v = $ch.InnerText } }
    if ($null -eq $v) { return '' }
    if ($t -eq 's') { return ("" + $ss[[int]$v]).Trim() }
    if ($t -eq 'str' -or $t -eq 'b' -or $t -eq 'e') { return $v.Trim() }
    $d = 0.0
    if ([double]::TryParse($v, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) {
        if ($d -eq [math]::Floor($d) -and [math]::Abs($d) -lt 1e16) { return $d.ToString('0', [Globalization.CultureInfo]::InvariantCulture) }
    }
    return $v
}
function Get-RowCell($rowEl, [string]$col, $ss) {
    foreach ($c in $rowEl.ChildNodes) { if ($c.LocalName -eq 'c' -and ($c.GetAttribute('r') -replace '\d', '') -eq $col) { return (Get-CellValue $c $ss) } }
    return ''
}
function Set-XlsxCell($doc, $rowEl, [string]$col, [int]$rowNum, [string]$text) {
    # writes text into one cell (keeps the cell's formatting; protection, validation etc. are untouched)
    $cell = $null; $after = $null
    foreach ($c in @($rowEl.ChildNodes)) {
        if ($c.LocalName -ne 'c') { continue }
        $cc = $c.GetAttribute('r') -replace '\d', ''
        if ($cc -eq $col) { $cell = $c; break }
        if ((ColNum $cc) -gt (ColNum $col)) { $after = $c; break }
    }
    if ($null -eq $cell) {
        $cell = $doc.CreateElement('c', $NsMain)
        $cell.SetAttribute('r', "$col$rowNum")
        if ($null -ne $after) { [void]$rowEl.InsertBefore($cell, $after) } else { [void]$rowEl.AppendChild($cell) }
    }
    foreach ($ch in @($cell.ChildNodes)) { [void]$cell.RemoveChild($ch) }
    $cell.SetAttribute('t', 'inlineStr')
    $is = $doc.CreateElement('is', $NsMain); $t = $doc.CreateElement('t', $NsMain)
    $t.InnerText = $text
    [void]$is.AppendChild($t); [void]$cell.AppendChild($is)
}
function Read-Xlsx([string]$path, [string]$tab) {
    # every row of one tab: Row number + Cells (column letter -> text)
    $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    $zip = $null
    try {
        $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read)
        $ss = Get-SharedStrings $zip
        $sx = Read-ZipXml $zip (Get-XlsxSheetPath $zip $tab)
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sx.GetElementsByTagName('row', $NsMain)) {
            $h = @{}
            foreach ($c in $row.ChildNodes) { if ($c.LocalName -eq 'c') { $h[($c.GetAttribute('r') -replace '\d', '')] = Get-CellValue $c $ss } }
            $rows.Add([pscustomobject]@{ Row = [int]$row.GetAttribute('r'); Cells = $h })
        }
        return , $rows
    } finally { if ($null -ne $zip) { $zip.Dispose() }; $fs.Dispose() }
}
function Read-Ods([string]$path) {
    # first sheet of an .ods file -> list of rows (string arrays)
    $nsT = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'; $nsX = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'; $nsO = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
    $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    $zip = $null
    try {
        $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read)
        $cx = Read-ZipXml $zip 'content.xml'
        $tbl = @($cx.GetElementsByTagName('table', $nsT))[0]
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($tr in $tbl.GetElementsByTagName('table-row', $nsT)) {
            $vals = New-Object System.Collections.Generic.List[string]
            foreach ($tc in $tr.ChildNodes) {
                if ($tc.LocalName -ne 'table-cell' -and $tc.LocalName -ne 'covered-table-cell') { continue }
                $rep = 1; $ra = $tc.GetAttribute('number-columns-repeated', $nsT); if ($ra) { $rep = [math]::Min([int]$ra, 30) }
                $parts = @(); foreach ($pp in $tc.GetElementsByTagName('p', $nsX)) { $parts += $pp.InnerText }
                $val = ($parts -join ' ').Trim()
                if (-not $val) { $val = $tc.GetAttribute('value', $nsO) }
                for ($i = 0; $i -lt $rep; $i++) { $vals.Add($val) }
            }
            $rows.Add($vals.ToArray())
        }
        return , $rows
    } finally { if ($null -ne $zip) { $zip.Dispose() }; $fs.Dispose() }
}

# ---- SharePoint: find the online copy of a synced file ----
function Resolve-SpItem([string]$url) {
    $url = ($url -split '\?')[0]
    $enc = 'u!' + ([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($url)).TrimEnd('=').Replace('/', '_').Replace('+', '-'))
    try { $it = Invoke-MgGraphRequest -Method GET -Uri "$G/shares/$enc/driveItem?`$select=id,name,parentReference" }
    catch {
        # fallback: site -> library -> file
        $u = [uri]$url
        $segs = @($u.AbsolutePath.Trim('/') -split '/' | ForEach-Object { [uri]::UnescapeDataString($_) })
        $site = Invoke-MgGraphRequest -Method GET -Uri "$G/sites/$($u.Host):/$($segs[0])/$($segs[1])"
        $lib  = @(GetAll "$G/sites/$($site.id)/drives") | Where-Object { [uri]::UnescapeDataString(($_.webUrl -split '/')[-1]) -ieq $segs[2] -or $_.name -ieq $segs[2] } | Select-Object -First 1
        if (-not $lib) { throw "can't find the '$($segs[2])' library online" }
        $rest = ($segs[3..($segs.Count - 1)] | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
        $it = Invoke-MgGraphRequest -Method GET -Uri "$G/drives/$($lib.id)/root:/$($rest)?`$select=id,name,parentReference"
    }
    return @{ Drive = $it.parentReference.driveId; Id = $it.id; Name = $it.name }
}
function Get-SpUrlForLocal([string]$local) {
    # OneDrive records which SharePoint library each synced folder comes from
    $best = $null
    foreach ($k in @(Get-ChildItem 'HKCU:\Software\SyncEngines\Providers\OneDrive' -ErrorAction SilentlyContinue)) {
        $pp = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
        if (-not $pp -or -not $pp.MountPoint -or -not $pp.UrlNamespace) { continue }
        $mp = ("" + $pp.MountPoint).TrimEnd('\')
        if ($local.StartsWith($mp + '\', [StringComparison]::OrdinalIgnoreCase) -and ($null -eq $best -or $mp.Length -gt $best.Mount.Length)) { $best = @{ Mount = $mp; Url = "" + $pp.UrlNamespace } }
    }
    if ($null -eq $best) { throw "can't tell which SharePoint library '$local' is synced from" }
    $rel = $local.Substring($best.Mount.Length).TrimStart('\') -replace '\\', '/'
    return [uri]::EscapeUriString([uri]::UnescapeDataString($best.Url.TrimEnd('/') + '/' + $rel))
}
function Get-SpItemForLocal([string]$local) { return (Resolve-SpItem (Get-SpUrlForLocal $local)) }
function Save-SpCopy($item, [string]$ext) {
    # downloads the current online copy to a temp file (used when the synced file is locked or to get the newest version)
    $meta = Invoke-MgGraphRequest -Method GET -Uri "$G/drives/$($item.Drive)/items/$($item.Id)"
    $tmp = Join-Path $env:TEMP ("offboard-" + [guid]::NewGuid().ToString('N') + $ext)
    Invoke-WebRequest -Uri $meta.'@microsoft.graph.downloadUrl' -OutFile $tmp -UseBasicParsing
    return $tmp
}
function Get-ReadablePath([string]$local) {
    # the synced file if it can be read; if it's locked (open in Excel on this PC, etc.) the online copy instead
    try { $fs = [IO.File]::Open($local, 'Open', 'Read', 'ReadWrite'); $fs.Dispose(); return @{ Path = $local; Temp = $false } }
    catch { return @{ Path = (Save-SpCopy (Get-SpItemForLocal $local) ([IO.Path]::GetExtension($local))); Temp = $true } }
}

# ---- the loaders (read the synced files directly) ----
function Load-Tracker {
    # the newest copy online (also avoids "being used by another process"); the synced file if that doesn't work
    $local = Get-TrackerLocal
    $rows = $null
    try {
        if (-not $script:trackerItem) { $script:trackerItem = Get-SpItemForLocal $local }
        $tmp = Save-SpCopy $script:trackerItem ([IO.Path]::GetExtension($script:trackerItem.Name))
        try { $rows = Read-Xlsx $tmp $TrackerTab } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    } catch {
        $rp = Get-ReadablePath $local
        try { $rows = Read-Xlsx $rp.Path $TrackerTab } finally { if ($rp.Temp) { Remove-Item -LiteralPath $rp.Path -Force -ErrorAction SilentlyContinue } }
    }
    $hdr = $null; foreach ($r in $rows) { if ($r.Row -eq 1) { $hdr = $r.Cells; break } }
    if ($null -eq $hdr) { throw "no header row on $TrackerTab" }
    $cols = @{}
    foreach ($k in @($hdr.Keys | Sort-Object { ColNum $_ })) {
        $h = $hdr[$k]
        if (-not $cols.Imei -and $h -match '(?i)serial|imei') { $cols.Imei = $k }
        elseif ($h -match '(?i)device name') { $cols.Name = $k }
        elseif ($h -match '(?i)device type') { $cols.Type = $k }
        elseif ($h -match '(?i)^status') { $cols.Status = $k }
        elseif ($h -match '(?i)^comment') { $cols.Comm = $k }
    }
    if (-not ($cols.Imei -and $cols.Name -and $cols.Status)) { throw "couldn't find the Serial / Device Name / Status columns on $TrackerTab" }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        if ($r.Row -le 1) { continue }
        $imei = "" + $r.Cells[$cols.Imei]
        if (-not $imei) { continue }
        $list.Add([pscustomobject]@{
            Imei = $imei; Name = ("" + $r.Cells[$cols.Name])
            Type = $(if ($cols.Type) { "" + $r.Cells[$cols.Type] } else { '' })
            Status = ("" + $r.Cells[$cols.Status])
            Comments = $(if ($cols.Comm) { "" + $r.Cells[$cols.Comm] } else { '' })
        })
    }
    return $list
}
function Load-Roles {
    $rp = Get-ReadablePath (Find-File $RolesPath)
    try { $rows = Read-Xlsx $rp.Path $RolesTab } finally { if ($rp.Temp) { Remove-Item -LiteralPath $rp.Path -Force -ErrorAction SilentlyContinue } }
    $abbr = $null
    foreach ($r in $rows) { if ($r.Row -eq 3) { foreach ($k in $r.Cells.Keys) { if ($r.Cells[$k] -match '(?i)abbreviation') { $abbr = $k } } } }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        if ($r.Row -lt 4) { continue }
        $title = "" + $r.Cells['A']
        if (-not $title) { continue }
        $ab = if ($abbr) { @(("" + $r.Cells[$abbr]) -split '[,;]' | ForEach-Object { Letters $_ } | Where-Object { $_ }) } else { @() }
        $list.Add([pscustomobject]@{ Title = $title; Dept = ("" + $r.Cells['B']); Accounts = ("" + $r.Cells['C']); Abbrevs = $ab })
    }
    return $list
}
function Load-Locations {
    $path = Join-Path $here $LocationsFile
    if (-not (Test-Path -LiteralPath $path)) {
        $path = $null
        foreach ($root in @($env:OneDriveCommercial, $env:OneDrive, $SyncRoot, $env:USERPROFILE)) {
            if ($root -and (Test-Path -LiteralPath (Join-Path $root "$LocationsFolder2\$LocationsFile"))) { $path = Join-Path $root "$LocationsFolder2\$LocationsFile"; break }
        }
        if (-not $path) { throw "$LocationsFile not found next to the script or in $LocationsFolder2" }
    }
    $list = New-Object System.Collections.Generic.List[object]
    $rp = Get-ReadablePath $path
    try { $odsRows = Read-Ods $rp.Path } finally { if ($rp.Temp) { Remove-Item -LiteralPath $rp.Path -Force -ErrorAction SilentlyContinue } }
    foreach ($v in $odsRows) {
        $name = if ($v.Count -gt 0) { ("" + $v[0]).Trim() } else { '' }
        $code = if ($v.Count -gt 2) { ("" + $v[2]).Trim() } else { '' }
        if ($name -and $code -and $code -notmatch '(?i)abbrev|code') {
            $list.Add([pscustomobject]@{ Name = $name; Code = $code.ToUpper(); Key = ((Letters $name) -replace '^contoso(of)?', '') })
            # also match the short name in column B, e.g. a 365 Office of "Contoso Health of Summit" -> SMT (legal name "Northpeak Health Inc")
            $short = if ($v.Count -gt 1) { ("" + $v[1]).Trim() } else { '' }
            if ($short) { $list.Add([pscustomobject]@{ Name = $name; Code = $code.ToUpper(); Key = ((Letters $short) -replace '^contoso(of)?', '') }) }
        }
    }
    return $list
}

# ---- Asset Tracker update through SharePoint (no Excel, no password) ----
function Edit-TrackerFile([string]$path, $devices) {
    $out = @(); $pending = @()
    $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $ss = Get-SharedStrings $zip
        $sheetPath = Get-XlsxSheetPath $zip $TrackerTab
        $sx = Read-ZipXml $zip $sheetPath
        $rowsByNum = @{}
        foreach ($row in $sx.GetElementsByTagName('row', $NsMain)) { $rowsByNum[[int]$row.GetAttribute('r')] = $row }
        if (-not $rowsByNum.ContainsKey(1)) { throw "no header row on $TrackerTab" }
        $cols = @{}
        $hdrCells = @($rowsByNum[1].ChildNodes | Where-Object { $_.LocalName -eq 'c' })
        foreach ($c in ($hdrCells | Sort-Object { ColNum ($_.GetAttribute('r') -replace '\d', '') })) {
            $h = Get-CellValue $c $ss; $l = $c.GetAttribute('r') -replace '\d', ''
            if (-not $cols.Imei -and $h -match '(?i)serial|imei') { $cols.Imei = $l }
            elseif ($h -match '(?i)^status') { $cols.Status = $l }
            elseif ($h -match '(?i)^comment') { $cols.Comm = $l }
        }
        if (-not ($cols.Imei -and $cols.Status)) { throw "couldn't find the Serial / Status columns on $TrackerTab" }
        $imeiRow = @{}
        foreach ($rn in @($rowsByNum.Keys)) {
            if ($rn -le 1) { continue }
            $v = Get-RowCell $rowsByNum[$rn] $cols.Imei $ss
            if ($v -and -not $imeiRow.ContainsKey($v)) { $imeiRow[$v] = $rn }
        }
        $stamp = 'Updated {0} - termed {1}' -f (Get-Date -Format 'MM/dd/yyyy'), $script:curTermDate
        foreach ($d in $devices) {
            if (-not $imeiRow.ContainsKey($d.Imei)) { $out += "$($d.Imei) not found on the tracker any more"; continue }
            $rn = $imeiRow[$d.Imei]; $rowEl = $rowsByNum[$rn]
            $oldS = Get-RowCell $rowEl $cols.Status $ss
            if ($oldS -ne 'In Use') { $out += "$($d.Imei) is now '$oldS' - left as is"; continue }
            $oldC = if ($cols.Comm) { Get-RowCell $rowEl $cols.Comm $ss } else { '' }
            $st = if ($d.PSObject.Properties['NewStatus'] -and $d.NewStatus) { $d.NewStatus } else { $script:devStatus }
            $sp = if ($d.PSObject.Properties['Stamp'] -and $d.Stamp) { $d.Stamp } else { $stamp }
            $newC = if ($oldC) { "$oldC | $sp" } else { $sp }
            Set-XlsxCell $sx $rowEl $cols.Status $rn $st
            if ($cols.Comm) { Set-XlsxCell $sx $rowEl $cols.Comm $rn $newC }
            $pending += , @($d, $rn, $oldS, $oldC, $newC, [bool]$cols.Comm, $st)
            $out += "$($d.Type) $($d.Imei) -> $st"
        }
        if ($pending.Count) {
            Write-ZipXml $zip $sheetPath $sx
            # the other tabs are formulas off Master - have Excel recalculate them when the file is next opened
            $wbx = Read-ZipXml $zip 'xl/workbook.xml'
            $cp = @($wbx.GetElementsByTagName('calcPr', $NsMain))
            if ($cp.Count) { $cp[0].SetAttribute('fullCalcOnLoad', '1'); Write-ZipXml $zip 'xl/workbook.xml' $wbx }
        }
    } finally { $zip.Dispose() }
    return @{ Out = $out; Pending = $pending }
}
function Push-TrackerEditsFile($devices) {
    # .xlsm only - one round: download the newest copy online, change the cells, upload only if nobody saved in between.
    # Throws "LOCKED: ..." when SharePoint has the file locked (someone has it open in the Excel desktop app).
    if (-not $script:trackerItem) { $script:trackerItem = Get-SpItemForLocal (Get-TrackerLocal) }
    $it = $script:trackerItem
    for ($try = 1; $try -le 4; $try++) {
        $meta = Invoke-MgGraphRequest -Method GET -Uri "$G/drives/$($it.Drive)/items/$($it.Id)"
        $tmp = Join-Path $env:TEMP ("offboard-tracker-" + [guid]::NewGuid().ToString('N') + '.xlsm')
        try {
            Invoke-WebRequest -Uri $meta.'@microsoft.graph.downloadUrl' -OutFile $tmp -UseBasicParsing
            $res = Edit-TrackerFile $tmp $devices
            if (-not $res.Pending.Count) { return $res }
            try {
                Invoke-RestMethod -Method PUT -Uri "$G/drives/$($it.Drive)/items/$($it.Id)/content" -UseBasicParsing -ContentType 'application/octet-stream' `
                    -Headers @{ Authorization = "Bearer $(Get-GraphToken)"; 'If-Match' = $meta.eTag } -Body ([IO.File]::ReadAllBytes($tmp)) | Out-Null
                return $res
            } catch {
                $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
                if ($code -eq 412 -and $try -lt 4) { Write-Host "     someone saved the tracker at the same moment - trying again..." -ForegroundColor DarkGray; Start-Sleep -Seconds 5; continue }
                if ($code -eq 423 -or $code -eq 409) {
                    if ($try -lt 3) { Write-Host "     the tracker is locked - trying again in 15 seconds ($try/2)..." -ForegroundColor DarkGray; Start-Sleep -Seconds 15; continue }
                    throw 'LOCKED: the Asset Tracker is open in the Excel desktop app by someone, so SharePoint has it locked'
                }
                $m = $_.ErrorDetails.Message; try { $j = $m | ConvertFrom-Json; if ($j.error.message) { $m = $j.error.message } } catch {}
                if (-not $m) { $m = $_.Exception.Message }
                throw "couldn't save the tracker online ($code $m)"
            }
        } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
    throw 'LOCKED: the Asset Tracker kept changing while saving'
}
function Push-TrackerEdits($devices) {
    # .xlsx: change just the cells in the live workbook (works while people have it open)
    # .xlsm: the old way - download, edit, upload a new copy (blocked while it's open in desktop Excel)
    if (-not $script:trackerItem) { $script:trackerItem = Get-SpItemForLocal (Get-TrackerLocal) }
    if ($script:trackerItem.Name -match '(?i)\.xlsx$') { return (Push-TrackerEditsLive $devices) }
    return (Push-TrackerEditsFile $devices)
}
function TrackKey($v) { return (((CellText $v).ToUpper()) -replace '[^A-Z0-9]', '') }
function Push-TrackerEditsLive($devices) {
    $it = $script:trackerItem
    $base = "$G/drives/$($it.Drive)/items/$($it.Id)/workbook"
    $isLock = { param($e) "$e" -match '(?i)lock|423|409|conflict|EditMode|resourceBusy|ServiceUnavailable' }
    $sid = $null
    try { $sid = (Invoke-MgGraphRequest -Method POST -Uri "$base/createSession" -Body '{"persistChanges":true}').id }
    catch {
        if (& $isLock $_) { throw "LOCKED: SharePoint wouldn't open the Asset Tracker for editing ($(FirstLine $_))" }
        throw "couldn't open the Asset Tracker online ($(FirstLine $_))"
    }
    $hd = @{ 'workbook-session-id' = $sid }
    $out = @(); $pending = @()
    try {
        $su = "$base/worksheets/$([uri]::EscapeDataString($TrackerTab))"
        $ur = Invoke-MgGraphRequest -Method GET -Uri "$su/usedRange(valuesOnly=true)?`$select=address,values" -Headers $hd
        $parts = (($ur.address -split '!')[-1]) -split ':'
        $firstRow = [int]($parts[0] -replace '[^0-9]', ''); $firstCol = ColNum ($parts[0] -replace '[0-9$]', '')
        $vals = @($ur.values)
        if ($firstRow -ne 1 -or -not $vals.Count) { throw "no header row on $TrackerTab" }
        $hdr = @($vals[0]); $ci = @{}
        for ($i = 0; $i -lt $hdr.Count; $i++) {
            $h = CellText $hdr[$i]
            if (-not $ci.ContainsKey('Imei') -and $h -match '(?i)serial|imei') { $ci.Imei = $i }
            elseif (-not $ci.ContainsKey('Status') -and $h -match '(?i)^status') { $ci.Status = $i }
            elseif (-not $ci.ContainsKey('Comm') -and $h -match '(?i)^comment') { $ci.Comm = $i }
        }
        if (-not ($ci.ContainsKey('Imei') -and $ci.ContainsKey('Status'))) { throw "couldn't find the Serial / Status columns on $TrackerTab" }
        $imeiRow = @{}
        for ($i = 1; $i -lt $vals.Count; $i++) {
            $k = TrackKey (@($vals[$i])[$ci.Imei])
            if ($k -and -not $imeiRow.ContainsKey($k)) { $imeiRow[$k] = $i }
        }
        $stCol = ColLetter ($firstCol + $ci.Status)
        $cmCol = if ($ci.ContainsKey('Comm')) { ColLetter ($firstCol + $ci.Comm) } else { $null }
        $stamp = 'Updated {0} - termed {1}' -f (Get-Date -Format 'MM/dd/yyyy'), $script:curTermDate
        $wrote = $false
        foreach ($d in $devices) {
            $k = TrackKey $d.Imei
            if (-not $imeiRow.ContainsKey($k)) { $out += "$($d.Imei) not found on the tracker any more"; continue }
            $i = $imeiRow[$k]; $rn = $firstRow + $i; $r = @($vals[$i])
            $oldS = CellText $r[$ci.Status]
            if ($oldS -ne 'In Use') { $out += "$($d.Imei) is now '$oldS' - left as is"; continue }
            $oldC = if ($cmCol) { CellText $r[$ci.Comm] } else { '' }
            $st = if ($d.PSObject.Properties['NewStatus'] -and $d.NewStatus) { $d.NewStatus } else { $script:devStatus }
            $sp = if ($d.PSObject.Properties['Stamp'] -and $d.Stamp) { $d.Stamp } else { $stamp }
            $newC = if ($oldC) { "$oldC | $sp" } else { $sp }
            try {
                Invoke-MgGraphRequest -Method PATCH -Uri "$su/range(address='$stCol$rn')" -Headers $hd -Body ('{"values":[[' + ($st | ConvertTo-Json) + ']]}') | Out-Null
                if ($cmCol) { Invoke-MgGraphRequest -Method PATCH -Uri "$su/range(address='$cmCol$rn')" -Headers $hd -Body ('{"values":[[' + ($newC | ConvertTo-Json) + ']]}') | Out-Null }
            } catch {
                if (-not $wrote -and (& $isLock $_)) { throw "LOCKED: SharePoint wouldn't let the script edit the Asset Tracker ($(FirstLine $_))" }
                $out += "$($d.Imei) couldn't be changed ($(FirstLine $_))"; continue
            }
            $wrote = $true
            $pending += , @($d, $rn, $oldS, $oldC, $newC, [bool]$cmCol, $st)
            $out += "$($d.Type) $($d.Imei) -> $st"
        }
    } finally {
        try { Invoke-MgGraphRequest -Method POST -Uri "$base/closeSession" -Headers $hd | Out-Null } catch {}
    }
    return @{ Out = $out; Pending = $pending }
}
function Get-LogBase {
    if (-not $script:logItem) { $script:logItem = Get-SpItemForLocal $LogBookPath }
    return "$G/drives/$($script:logItem.Drive)/items/$($script:logItem.Id)/workbook"
}
function Update-Tracker($p) {
    $inUse = @($p.Devices | Where-Object { $_.Status -eq 'In Use' })
    if (-not $inUse) { return 'no In Use devices on the tracker - nothing to change' }
    $script:curTermDate = $p.TermDate.ToString('MM/dd/yyyy')
    try { $res = Push-TrackerEdits $inUse }
    catch {
        $why = FirstLine $_
        if ($why -notlike 'LOCKED:*') { throw }
        # locked: park the change in the Offboarding Log - the next run (by anyone) applies it automatically
        $stamp = 'Updated {0} - termed {1}' -f (Get-Date -Format 'MM/dd/yyyy'), $script:curTermDate
        $q = @($inUse | ForEach-Object { [pscustomobject]@{ Queued = (Get-Date -Format 'MM/dd/yyyy h:mm tt'); RunBy = $script:runBy; Name = $p.Name; Email = $p.Upn
                                                            Imei = $_.Imei; Type = $_.Type; NewStatus = $script:devStatus; Stamp = $stamp; Result = '' } })
        try { Append-GraphRows (Get-LogBase) 'Tracker Queue' $q }
        catch { throw "tracker NOT updated ($($why.Substring(8))) and couldn't queue it ($(FirstLine $_)) - set these to $($script:devStatus) by hand: " + (($inUse | ForEach-Object { DeviceText $_ }) -join ', ') }
        Track 'Asset Tracker' (($inUse | ForEach-Object { DeviceText $_ }) -join ', ') 'queued' '' "$($script:devStatus) (tracker was locked)"
        return "QUEUED - $($why.Substring(8)). Saved on the Tracker Queue tab of the Offboarding Log; the next run of the script (by anyone) applies it once the tracker is closed"
    }
    foreach ($x in $res.Pending) {
        $d = $x[0]
        Track 'Asset Tracker' "$($d.Type) $($d.Imei) (row $($x[1]))" 'Status' $x[2] $x[6]
        if ($x[5]) { Track 'Asset Tracker' "$($d.Type) $($d.Imei) (row $($x[1]))" 'Comments' $x[3] $x[4] }
        $d.Status = $x[6]
    }
    return $res.Out
}
function Invoke-TrackerQueue {
    # applies tracker changes that were parked because the tracker was locked
    $base = Get-LogBase
    $ws = @(GetAll "$base/worksheets") | Where-Object { (Letters $_.name) -eq 'trackerqueue' } | Select-Object -First 1
    if (-not $ws) { return }
    $su = "$base/worksheets/$([uri]::EscapeDataString($ws.id))"
    $ur = Invoke-MgGraphRequest -Method GET -Uri "$su/usedRange(valuesOnly=true)?`$select=address,values"
    $vals = @($ur.values)
    if ($vals.Count -lt 2) { return }
    $parts = (($ur.address -split '!')[-1]) -split ':'
    $firstRow = [int]($parts[0] -replace '[^0-9]', ''); $firstCol = ColNum ($parts[0] -replace '[0-9$]', '')
    $hdr = @($vals[0]); $ix = @{}
    for ($i = 0; $i -lt $hdr.Count; $i++) { $ix["" + $hdr[$i]] = $i }
    foreach ($need in 'Imei', 'Result', 'NewStatus') { if (-not $ix.ContainsKey($need)) { return } }
    $todo = @()
    for ($i = 1; $i -lt $vals.Count; $i++) {
        $r = @($vals[$i])
        if (("" + $r[$ix.Result]).Trim() -or -not ("" + $r[$ix.Imei]).Trim()) { continue }
        $todo += [pscustomobject]@{ Row = $firstRow + $i; Imei = ("" + $r[$ix.Imei]).Trim(); Type = "" + $r[$ix.Type]; NewStatus = "" + $r[$ix.NewStatus]
                                    Stamp = "" + $r[$ix.Stamp]; Name = "" + $r[$ix.Name]; Email = "" + $r[$ix.Email]; Status = 'In Use' }
    }
    if (-not $todo) { return }
    Write-Host "  Applying $($todo.Count) queued Asset Tracker update(s)..." -ForegroundColor DarkGray
    try { $res = Push-TrackerEdits $todo }
    catch { Write-Host "  The tracker is still locked ($(FirstLine $_)) - the queued updates will be tried again next run" -ForegroundColor Yellow; return }
    $done = @{}; foreach ($x in $res.Pending) { $done[$x[0].Imei] = $x }
    $resCol = ColLetter ($firstCol + $ix.Result)
    $chg = @()
    foreach ($d in $todo) {
        if ($done.ContainsKey($d.Imei)) {
            $msg = "Applied $(Get-Date -Format 'MM/dd/yyyy h:mm tt') by $($script:runBy)"
            $x = $done[$d.Imei]
            $chg += [pscustomobject]@{ Date = (Get-Date -Format 'MM/dd/yyyy h:mm:ss tt'); RunBy = $script:runBy; TermedUser = $d.Name; Email = $d.Email; System = 'Asset Tracker'
                                       Item = "$($d.Type) $($d.Imei) (row $($x[1])) - from queue"; Field = 'Status'; OldValue = $x[2]; NewValue = $x[6] }
            if ($x[5]) { $chg += [pscustomobject]@{ Date = (Get-Date -Format 'MM/dd/yyyy h:mm:ss tt'); RunBy = $script:runBy; TermedUser = $d.Name; Email = $d.Email; System = 'Asset Tracker'
                                                    Item = "$($d.Type) $($d.Imei) (row $($x[1])) - from queue"; Field = 'Comments'; OldValue = $x[3]; NewValue = $x[4] } }
        } else {
            $msg = @($res.Out | Where-Object { $_ -match [regex]::Escape($d.Imei) }) | Select-Object -First 1
            if (-not $msg) { $msg = 'not changed' }
        }
        Set-RangeValues $su ("{0}{1}" -f $resCol, $d.Row) @($msg) -Text
    }
    if ($chg) { Append-GraphRows $base 'Changes' $chg }
    Write-Host "  Queued tracker updates applied: $($done.Count) of $($todo.Count)" -ForegroundColor DarkGray
}

# ---- Offboarding Log through SharePoint (Log + Changes tabs) ----
function Set-RangeValues([string]$su, [string]$addr, $vals, [switch]$Text) {
    $j = (@($vals) | ForEach-Object { ("" + $_) | ConvertTo-Json }) -join ','
    $nf = if ($Text) { '"numberFormat":[[' + ((@($vals) | ForEach-Object { '"@"' }) -join ',') + ']],' } else { '' }
    Invoke-MgGraphRequest -Method PATCH -Uri "$su/range(address='$addr')" -Body ('{' + $nf + '"values":[[' + $j + ']]}') -ContentType 'application/json' | Out-Null
}
function Append-GraphRows([string]$base, [string]$tab, $items) {
    $items = @($items)
    if (-not $items.Count) { return }
    $sheets = @(GetAll "$base/worksheets")
    $ws = $sheets | Where-Object { (Letters $_.name) -eq (Letters $tab) } | Select-Object -First 1
    if (-not $ws) { $ws = Invoke-MgGraphRequest -Method POST -Uri "$base/worksheets/add" -Body (@{ name = $tab } | ConvertTo-Json) -ContentType 'application/json' }
    $su = "$base/worksheets/$([uri]::EscapeDataString($ws.id))"
    $ur = Invoke-MgGraphRequest -Method GET -Uri "$su/usedRange(valuesOnly=true)?`$select=address,values"
    $parts = (($ur.address -split '!')[-1]) -split ':'
    $firstRow = [int]($parts[0] -replace '[^0-9]', ''); $lastRow = [int]($parts[-1] -replace '[^0-9]', '')
    $firstCol = ColNum ($parts[0] -replace '[0-9$]', '')
    $vals = @($ur.values)
    $hdr = @{}; $maxCol = 0; $any = $false
    foreach ($rv in $vals) { foreach ($cv in @($rv)) { if (("" + $cv) -ne '') { $any = $true } } }
    if ($firstRow -eq 1 -and $vals.Count) {
        $r0 = @($vals[0])
        for ($i = 0; $i -lt $r0.Count; $i++) { $h = ("" + $r0[$i]).Trim(); if ($h) { $hdr[$h] = $firstCol + $i; if ($firstCol + $i -gt $maxCol) { $maxCol = $firstCol + $i } } }
    }
    $names = @($items[0].PSObject.Properties | ForEach-Object { $_.Name })
    foreach ($n in $names) {
        if (-not $hdr.ContainsKey($n)) { $maxCol++; $hdr[$n] = $maxCol; Set-RangeValues $su ('{0}1' -f (ColLetter $maxCol)) @($n) }
    }
    $next = if ($any) { [math]::Max($lastRow, 1) + 1 } else { 2 }
    foreach ($it in $items) {
        $line = New-Object object[] $maxCol
        for ($i = 0; $i -lt $maxCol; $i++) { $line[$i] = '' }
        foreach ($n in $names) { $line[$hdr[$n] - 1] = "" + $it.$n }
        Set-RangeValues $su ('A{0}:{1}{0}' -f $next, (ColLetter $maxCol)) $line -Text
        $next++
    }
}
function Write-LogGraph($row, $chg) {
    if (-not $script:logItem) {
        try { $script:logItem = Get-SpItemForLocal $LogBookPath }
        catch { throw "Offboarding Log.xlsx isn't in the Offboarding folder online - put the starter file there ($(FirstLine $_))" }
    }
    $base = "$G/drives/$($script:logItem.Drive)/items/$($script:logItem.Id)/workbook"
    Append-GraphRows $base 'Log' @($row)
    if (@($chg).Count) { Append-GraphRows $base 'Changes' $chg }
}

# ---------------- Teams ----------------
function Find-Chat([string]$branch) {
    $branch = $branch.Trim().ToUpper()
    $name = if ($TestChatName) { $TestChatName } elseif ($script:chatMap.ContainsKey($branch)) { $script:chatMap[$branch] } else { $null }
    if ($name) { $hits = @($script:chats | Where-Object { $_.topic -and $_.topic.Trim() -ieq $name.Trim() }) }
    else {
        $code = if ($BranchAliases.ContainsKey($branch)) { $BranchAliases[$branch] } else { $branch }
        $hits = @($script:chats | Where-Object { $_.topic -and $_.topic -match ('(?<![A-Za-z])' + [regex]::Escape($code) + '(?![A-Za-z])') -and $_.topic -match $ChatMustContain })
    }
    if ($hits.Count -eq 1) { return @{ Chat = $hits[0]; Label = $hits[0].topic } }
    if ($hits.Count -eq 0) { return @{ Problem = "no chat found for '$branch' - $($script:runBy) isn't in that branch's New Hire chat (it can only post to chats you're a member of)" } }
    return @{ Problem = "more than one chat matches '$branch': " + (($hits | ForEach-Object { $_.topic }) -join ' / ') + ' - add it to Teams Chats.csv' }
}
function Find-ManagerChat([string]$mgrId, [string]$mgrName) {
    if ($TestChatName) { return Find-Chat 'TEST' }
    $hit = @($script:ones | Where-Object { $_.members | Where-Object { $_.userId -eq $mgrId } }) | Select-Object -First 1
    if ($hit) { return @{ Chat = $hit; Label = "1:1 chat with $mgrName" } }
    return @{ Problem = "no 1:1 Teams chat with $mgrName yet - message them once, then post by hand or re-run" }
}

# ---------------- 365 lookups ----------------
$UserSelect = 'id,displayName,givenName,surname,userPrincipalName,mail,jobTitle,department,officeLocation,mobilePhone,businessPhones,accountEnabled,licenseAssignmentStates'
function Find-User([string]$email) {
    try { return Invoke-MgGraphRequest -Method GET -Uri "$G/users/$([uri]::EscapeDataString($email))?`$select=$UserSelect" } catch {}
    $safe = $email.Replace("'", "''")
    $flt = [uri]::EscapeDataString("mail eq '$safe' or proxyAddresses/any(x:x eq 'smtp:$safe')")
    $r = Invoke-MgGraphRequest -Method GET -Uri "$G/users?`$filter=$flt&`$select=$UserSelect&`$count=true" -Headers @{ ConsistencyLevel = 'eventual' }
    $hits = @($r.value)
    if ($hits.Count -eq 1) { return $hits[0] }
    if ($hits.Count -gt 1) { throw "more than one user has $email" }
    return $null
}
function Get-Manager([string]$id) {
    try { return Invoke-MgGraphRequest -Method GET -Uri "$G/users/$id/manager?`$select=id,displayName,mail,userPrincipalName,mobilePhone,businessPhones" } catch { return $null }
}

function Get-Details([string]$email) {
    $u = Find-User $email
    if (-not $u) { throw "no 365 user found for $email" }
    $first = $u.givenName; $last = $u.surname
    if (-not $first -or -not $last) { $bits = ("" + $u.displayName) -split '\s+'; $first = $bits[0]; $last = $bits[-1] }
    $p = [ordered]@{
        Id = $u.id; Upn = $u.userPrincipalName; Mail = $(if ($u.mail) { $u.mail } else { $u.userPrincipalName })
        Name = $u.displayName; First = $first; Last = $last; Title = $u.jobTitle; Dept = $u.department
        Office = $u.officeLocation; Enabled = $u.accountEnabled; Mobile = $u.mobilePhone; Phones = @($u.businessPhones)
        Manager = Get-Manager $u.id; Mailbox = $null; SizeGB = $null; LitHold = $false; Archive = $false
        Licenses = @(); Groups = @(); Devices = @(); Software = $null; Chat = $null; TermDate = (Get-Date).Date; KeepLicense = $false; IsLitHold = $false; ForwardOnly = $true
        CallForward = ''; ToDo = @()
    }
    # licenses (direct vs from a group)
    foreach ($s in @($u.licenseAssignmentStates)) {
        if (-not $s) { continue }
        $sku = if ($script:skus.ContainsKey("$($s.skuId)")) { $script:skus["$($s.skuId)"] } else { "$($s.skuId)" }
        $p.Licenses += [pscustomobject]@{ SkuId = "$($s.skuId)"; Name = $sku; Direct = (-not $s.assignedByGroup) }
    }
    # groups
    $p.Groups = @(GetAll "$G/users/$($u.id)/memberOf/microsoft.graph.group?`$select=id,displayName,groupTypes,mailEnabled,securityEnabled,mail,onPremisesSyncEnabled&`$top=999")
    # mailbox
    try {
        $mb = Get-EXOMailbox -Identity $p.Upn -Properties LitigationHoldEnabled, ArchiveStatus, RecipientTypeDetails, ForwardingAddress -ErrorAction Stop
        $p.Mailbox = $mb
        $p.LitHold = [bool]$mb.LitigationHoldEnabled
        $p.Archive = ("" + $mb.ArchiveStatus) -eq 'Active'
        $st = Get-EXOMailboxStatistics -Identity $p.Upn -ErrorAction Stop
        if (("" + $st.TotalItemSize) -match '\(([\d,]+) bytes\)') { $p.SizeGB = [math]::Round(([double]($Matches[1] -replace ',', '')) / 1GB, 1) }
    } catch {}
    # devices + software
    $p.Devices = Find-Devices $first $last
    if ($p.Devices | Where-Object { $_.Status -match '(?i)lit hold' }) { $p.LitHold = $true }
    $p.Software = Get-Software $p.Title
    return [pscustomobject]$p
}

function Show-Details($p) {
    Write-Host ''
    Write-Host ("==== {0} ====" -f $p.Name) -ForegroundColor White
    Write-Host ("  Email:      {0}{1}" -f $p.Upn, $(if (-not $p.Enabled) { '   (sign-in already blocked)' } else { '' }))
    Write-Host ("  Title:      {0}   Dept: {1}   Office: {2}" -f $p.Title, $p.Dept, $p.Office)
    Write-Host ("  Manager:    {0}" -f $(if ($p.Manager) { "$($p.Manager.displayName) ($($p.Manager.mail))" } else { 'none in 365' }))
    if ($p.Mailbox) {
        Write-Host ("  Mailbox:    {0}, {1} GB, Lit Hold: {2}, Archive: {3}" -f $p.Mailbox.RecipientTypeDetails, $p.SizeGB, $(if ($p.LitHold) { 'YES' } else { 'no' }), $(if ($p.Archive) { 'yes' } else { 'no' }))
    } else { Write-Host '  Mailbox:    none found' -ForegroundColor Yellow }
    Write-Host ("  Licenses:   {0}" -f $(if ($p.Licenses) { ($p.Licenses | ForEach-Object { $_.Name + $(if ($_.Direct) { '' } else { ' (from a group)' }) }) -join ', ' } else { 'none' }))
    $dyn = @($p.Groups | Where-Object { $_.groupTypes -contains 'DynamicMembership' -or $_.onPremisesSyncEnabled }).Count
    Write-Host ("  Groups:     {0}{1}" -f $p.Groups.Count, $(if ($dyn) { " ($dyn dynamic / synced - those can't be removed here)" } else { '' }))
    Write-Host '  Devices on the Asset Tracker:'
    if ($p.Devices) { foreach ($d in $p.Devices) { Write-Host ("     {0,-7} {1,-17} {2,-34} {3}" -f $d.Type, $d.Imei, $d.Name, $d.Status) } }
    else { Write-Host '     none found under their name' -ForegroundColor Yellow }
    Write-Host ("  Software:   {0}" -f $(if ($p.Software) { "($($p.Software.Role)) " + ($p.Software.Items -join ', ') } else { "role '$($p.Title)' not found in the roles sheet" }))
}

# ---------------- the steps ----------------
function Grant-CalendarAccess([string]$upn) {
    # gives YOU access to their mailbox + calendar so their meetings can be declined. Done at the START of the
    # offboard so it has time to kick in while the other steps run; removed again once the declines are done.
    $me = $script:runBy
    $has = Get-MailboxPermission -Identity $upn -User $me -ErrorAction SilentlyContinue | Where-Object { ($_.AccessRights -join ',') -match 'FullAccess' }
    if (-not $has) { Add-MailboxPermission -Identity $upn -User $me -AccessRights FullAccess -AutoMapping $false -Confirm:$false | Out-Null }
    try { Add-MailboxFolderPermission -Identity "$($upn):\Calendar" -User $me -AccessRights Editor -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
}
function Remove-CalendarAccess([string]$upn) {
    $me = $script:runBy
    try { Remove-MailboxPermission -Identity $upn -User $me -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
    try { Remove-MailboxFolderPermission -Identity "$($upn):\Calendar" -User $me -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
}
function Decline-Meetings([string]$upn, [int]$tries = 8) {
    $start = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $end   = (Get-Date).AddYears($CalendarYears).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $uri = "$G/users/$upn/calendar/calendarView?startDateTime=$start&endDateTime=$end&`$select=id,isOrganizer,isCancelled,responseStatus,seriesMasterId&`$top=200"
    $ev = $null
    for ($try = 1; $try -le $tries; $try++) {
        try { $ev = @(GetAll $uri); break }
        catch {
            if ($try -eq $tries) { throw "can't open their calendar yet (access can take up to an hour to kick in). Finish it later with 'Finish Calendar.cmd' (or: .\Offboard-User.ps1 -CalendarOnly $upn)" }
            Write-Host "     waiting for access to their calendar ($try/$tries)..." -ForegroundColor DarkGray
            Start-Sleep -Seconds 30
        }
    }
    $ids = @($ev | Where-Object { -not $_.isOrganizer -and -not $_.isCancelled -and $_.responseStatus.response -ne 'declined' } |
             ForEach-Object { if ($_.seriesMasterId) { $_.seriesMasterId } else { $_.id } } | Select-Object -Unique)
    $n = 0; $del = 0; $bad = 0
    $body = @{ comment = ''; sendResponse = $true } | ConvertTo-Json
    foreach ($id in $ids) {
        $eid = [uri]::EscapeDataString($id)
        try { Invoke-MgGraphRequest -Method POST -Uri "$G/users/$upn/events/$eid/decline" -Body $body -ContentType 'application/json' | Out-Null; $n++ }
        catch {
            # couldn't send a decline - at least take it off their calendar
            try { Invoke-MgGraphRequest -Method DELETE -Uri "$G/users/$upn/events/$eid" | Out-Null; $del++ } catch { $bad++ }
        }
    }
    Remove-CalendarAccess $upn
    return "$n meeting(s) declined" + $(if ($del) { ", $del removed from their calendar" } else { '' }) + $(if ($bad) { ", $bad couldn't be changed" } else { '' })
}

function Resolve-TermSheet {
    # finds the file in SharePoint from its link
    $it = Resolve-SpItem $TermSheetUrl
    $base = "$G/drives/$($it.Drive)/items/$($it.Id)/workbook"
    $sheets = @(GetAll "$base/worksheets")
    $ws = if ($TermSheetTab) { $sheets | Where-Object { (Letters $_.name) -eq (Letters $TermSheetTab) } | Select-Object -First 1 } else { $sheets | Sort-Object position | Select-Object -First 1 }
    if (-not $ws) { throw "no '$TermSheetTab' tab - tabs are: " + (($sheets | ForEach-Object { $_.name }) -join ', ') }
    return @{ Base = $base; Sheet = "$base/worksheets/$([uri]::EscapeDataString($ws.id))"; Tab = $ws.name; File = $it.Name }
}
function ColLetter([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [math]::Floor(($n - 1) / 26) }; return $s }
function Set-Cell([string]$addr, [string]$value, [string]$format) {
    $json = '{' + $(if ($format) { '"numberFormat":[[' + ($format | ConvertTo-Json) + ']],' } else { '' }) + '"values":[[' + ($value | ConvertTo-Json) + ']]}'
    Invoke-MgGraphRequest -Method PATCH -Uri "$($script:term.Sheet)/range(address='$addr')" -Body $json -ContentType 'application/json' | Out-Null
}
function Add-TermRow($p) {
    $userVal = if ($TermUserIs -eq 'Email') { $p.Mail } else { $p.Name }
    $ur = Invoke-MgGraphRequest -Method GET -Uri "$($script:term.Sheet)/usedRange(valuesOnly=true)?`$select=address,values"
    # address looks like  Sheet1!A1:H245  -> first row / first column of the used range
    $first = ($ur.address -split '!')[-1] -split ':' | Select-Object -First 1
    $startRow = [int]($first -replace '[^0-9]', '')
    $startCol = 0; foreach ($ch in ($first -replace '[0-9]', '').ToUpper().ToCharArray()) { $startCol = $startCol * 26 + ([int]$ch - 64) }
    $ci = $TermColUser - $startCol
    $lastRow = $startRow - 1
    $vals = @($ur.values)
    for ($i = 0; $i -lt $vals.Count; $i++) {
        $v = if ($ci -ge 0 -and $ci -lt @($vals[$i]).Count) { "" + @($vals[$i])[$ci] } else { '' }
        if ($v.Trim()) {
            $lastRow = $startRow + $i
            if ($v.Trim() -ieq $userVal) { return "already listed on row $lastRow - left as is" }
        }
    }
    $row = $lastRow + 1
    Set-Cell ("{0}{1}" -f (ColLetter $TermColUser), $row) $userVal ''
    Set-Cell ("{0}{1}" -f (ColLetter $TermColDate), $row) $p.TermDate.ToString('M/d/yyyy') 'm/d/yyyy'
    Set-Cell ("{0}{1}" -f (ColLetter $TermColManager), $row) $(if ($p.Manager) { $p.Manager.displayName } else { '' }) ''
    # read it back to make sure it landed
    $chk = Invoke-MgGraphRequest -Method GET -Uri "$($script:term.Sheet)/range(address='$((ColLetter $TermColUser))$row')?`$select=values"
    if (("" + @(@($chk.values)[0])[0]).Trim() -ne $userVal) { throw "wrote row $row but it doesn't read back as $userVal - check the $($script:term.Tab) tab" }
    Track 'Termination Spreadsheet' "$($script:term.File) / $($script:term.Tab) row $row" 'new row' '' ("$userVal | $($p.TermDate.ToString('MM/dd/yyyy')) | " + $(if ($p.Manager) { $p.Manager.displayName } else { '' }))
    return "added on row $row of $($script:term.File) ($($script:term.Tab))"
}

function Find-PriorPosts([string]$chatId, [string]$name) {
    # looks back through the chat (newest first, up to ~120 days / 300 messages) for this person's
    # first request ("Offboarding <name>") and the follow-up ("confirm that <name> has returned")
    $res = @{ First = $null; FollowUp = $null }
    $uri = "$G/chats/$chatId/messages?`$top=50&`$orderby=createdDateTime desc"
    $cut = (Get-Date).AddDays(-120); $pages = 0
    $reFirst  = 'Offboarding ' + [regex]::Escape($name) + '\b'
    $reFollow = 'confirm that ' + [regex]::Escape($name) + ' has returned'
    while ($uri -and $pages -lt 6) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $uri; $pages++
        $next = $r.'@odata.nextLink'
        foreach ($m in @($r.value)) {
            if (-not $m.createdDateTime) { continue }
            $when = [datetime]$m.createdDateTime
            if ($when -lt $cut) { $next = $null; break }
            $txt = [System.Net.WebUtility]::HtmlDecode((("" + $m.body.content) -replace '<[^>]+>', ' ')) -replace '\s+', ' '
            if (-not $res.FollowUp -and $txt -match $reFollow) { $res.FollowUp = $when }
            if (-not $res.First -and $txt -match $reFirst) { $res.First = $when }
        }
        $uri = $next
    }
    return $res
}
function Post-EquipmentRequest($p) {
    $chatId = $p.Chat.Chat.id
    $isGroup = ($p.Chat.Chat.chatType -eq 'group')
    $prior = $null
    try { $prior = Find-PriorPosts $chatId $p.Name } catch { Write-Host "     (couldn't check the chat history: $(FirstLine $_) - posting the first message)" -ForegroundColor DarkGray }

    if (-not $prior -or -not $prior.First) {
        # first time - the original request
        $html = "Offboarding $(Html $p.Name)<br>Did they return their equipment?"
        $msg = @{ body = @{ contentType = 'html'; content = $html } } | ConvertTo-Json -Depth 4
        Invoke-MgGraphRequest -Method POST -Uri "$G/chats/$chatId/messages" -Body $msg -ContentType 'application/json' | Out-Null
        Track 'Teams' $p.Chat.Label 'message' '' "Offboarding $($p.Name) / Did they return their equipment?"
        return "posted to $($p.Chat.Label)"
    }

    # already asked - only follow up if the last ask is $FollowUpDays+ days old
    $last = @($prior.First, $prior.FollowUp) | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
    $age = [math]::Floor(((Get-Date) - $last).TotalDays)
    if ($age -lt $FollowUpDays) {
        return "already asked in $($p.Chat.Label) on $($last.ToString('MM/dd/yyyy')) ($age day(s) ago) - not posted again"
    }
    $text = "Can we confirm that $($p.Name) has returned their devices? If so we can provide a label to ship it back to IT"
    $sent = $false
    if ($isGroup) {
        # @Everyone in a group chat = a mention of the chat itself
        $msg = @{
            body     = @{ contentType = 'html'; content = "Hello <at id=`"0`">Everyone</at>, $(Html $text)" }
            mentions = @(@{ id = 0; mentionText = 'Everyone'; mentioned = @{ conversation = @{ id = $chatId; displayName = 'Everyone'; conversationIdentityType = 'chat' } } })
        } | ConvertTo-Json -Depth 8
        try { Invoke-MgGraphRequest -Method POST -Uri "$G/chats/$chatId/messages" -Body $msg -ContentType 'application/json' | Out-Null; $sent = $true } catch {}
    }
    if (-not $sent) {
        # 1:1 chats (or if the @Everyone mention isn't accepted): same text, no mention
        $plain = ("Hello $(if ($isGroup) { '@Everyone' } else { '' }), $(Html $text)") -replace 'Hello , ', 'Hello, '
        $msg = @{ body = @{ contentType = 'html'; content = $plain } } | ConvertTo-Json -Depth 4
        Invoke-MgGraphRequest -Method POST -Uri "$G/chats/$chatId/messages" -Body $msg -ContentType 'application/json' | Out-Null
    }
    Track 'Teams' $p.Chat.Label 'follow-up message' "first asked $($prior.First.ToString('MM/dd/yyyy'))" "Hello @Everyone, $text"
    return "follow-up posted to $($p.Chat.Label) (first asked $($prior.First.ToString('MM/dd/yyyy')), $age day(s) ago)"
}

function DeviceText($d) { "$($d.Type) $($d.Imei)" }      # how devices are written in logs: type + serial / IMEI, no device names
function Phone-Of($u) {
    if (-not $u) { return '' }
    $n = @(@($u.mobilePhone) + @($u.businessPhones) | Where-Object { $_ })
    if ($n) { return $n[0] } else { return '' }
}

function Show-ToDo($p) {
    # what's left by hand - printed after every run, then the call-forwarding question
    $mobile = @($p.Devices | Where-Object { $_.Type -match '(?i)phone|tablet' -and $_.Status -notmatch '(?i)garbage|retired|lost' })
    $laptops = @($p.Devices | Where-Object { $_.Type -notmatch '(?i)phone|tablet' -and $_.Status -notmatch '(?i)garbage|retired|lost' })
    $m = @()
    $m += '1. LOCK THEIR DEVICES'
    $m += '   [ ] Deactivate in Okta - locks them out of their laptop' + $(if ($laptops) { ' (' + (($laptops | ForEach-Object { DeviceText $_ }) -join ', ') + ')' } else { '' })
    if ($mobile) { foreach ($d in $mobile) { $m += "   [ ] Lock in Knox: $(DeviceText $d)" } }
    else { $m += '   [ ] Knox - no phone / tablet on the tracker under their name; search Knox for them' }
    $m += '2. REMOVE THEIR SOFTWARE' + $(if ($p.Software) { " ($($p.Software.Role))" } else { '' })
    if ($p.Software -and $p.Software.Items) { foreach ($s in $p.Software.Items) { $m += "   [ ] $s" } }
    else { $m += "   [ ] role '$($p.Title)' isn't in the roles sheet - check which software they had" }
    Write-Host ''
    Write-Host "==== Still to do for $($p.Name) ====" -ForegroundColor Yellow
    $m | ForEach-Object { Write-Host "  $_" -ForegroundColor Yellow }

    # 3. call forwarding
    $own = $(if ($p.Mobile) { $p.Mobile } elseif ($p.Phones) { $p.Phones[0] } else { '' })
    Write-Host '  3. CALL FORWARDING' -ForegroundColor Yellow
    $f = Ask "     Forward $($p.First)'s calls$(if ($own) { " ($own)" }) to their manager? (Y/N)" 'N'
    if ($f -match '^(?i)y') {
        $mp = Phone-Of $p.Manager
        $line = if ($p.Manager) { "[ ] Forward $(if ($own) { $own } else { 'their number' }) to $($p.Manager.displayName): $(if ($mp) { $mp } else { 'NO NUMBER IN 365 - get it from the manager' })" } else { '[ ] Forward their calls - no manager in 365, find out who should get them' }
        Write-Host "     $line" -ForegroundColor Yellow
        $p.CallForward = $line.Substring(4)
    } else { $p.CallForward = 'No'; $line = '[ ] No call forwarding' }
    $m += '3. CALL FORWARDING'
    $m += "   $line"
    $p.ToDo = $m
}

function Save-Checklist($p) {
    $t = @()
    $t += "Offboarding checklist - $($p.Name) ($($p.Upn)) - termed $($p.TermDate.ToString('MM/dd/yyyy'))"
    $t += "Manager: $(if ($p.Manager) { $p.Manager.displayName } else { 'none' })    Run by: $($script:runBy)"
    $t += ''
    $t += $p.ToDo
    $t += ''
    $t += 'Done by the script:'
    foreach ($r in @($script:rows | Where-Object { $_.User -eq $p.Upn })) { $t += "  $($r.Step): $($r.Result) - $($r.Detail)" }
    $path = Join-Path $ResultsFolder ('Offboarding Checklist - {0}.txt' -f (SafeName $p.Name))
    $t | Set-Content -LiteralPath $path -Encoding UTF8
    Write-Host "  Checklist saved: $path" -ForegroundColor DarkGray
}

function Write-OffboardLog($p) {
    $mine = @($script:rows | Where-Object { $_.User -eq $p.Upn })
    $row = [pscustomobject]@{
        Date        = Get-Date -Format 'MM/dd/yyyy h:mm tt'
        RunBy       = $script:runBy
        Computer    = $env:COMPUTERNAME
        Version     = $ScriptVersion
        Mode        = $(if ($TestOnly) { 'TEST - nothing changed' } else { 'Live' })
        Name        = $p.Name
        Email       = $p.Upn
        Title       = $p.Title
        TermDate    = $p.TermDate.ToString('MM/dd/yyyy')
        Manager     = $(if ($p.Manager) { $p.Manager.displayName } else { '' })
        ManagerEmail = $(if ($p.Manager) { $p.Manager.mail } else { '' })
        DevicesProvided = (($p.Devices | ForEach-Object { DeviceText $_ }) -join ', ')
        CallForward = $p.CallForward
        Mailbox     = $(if ($p.ForwardOnly) { 'Forwarding only' } else { 'Forwarding + Full Access' })
        LitHold     = $(if ($p.IsLitHold) { 'Yes' } else { 'No' })
        LicenseKept = $(if ($p.IsLitHold -or $p.KeepLicense) { $script:keepWhy } else { 'No' })
        Done        = (($mine | Where-Object { $_.Result -eq 'Done' }    | ForEach-Object { $_.Step }) -join ', ')
        Failed      = (($mine | Where-Object { $_.Result -eq 'FAILED' }  | ForEach-Object { "$($_.Step): $($_.Detail)" }) -join ' | ')
        Skipped     = (($mine | Where-Object { $_.Result -eq 'Skipped' } | ForEach-Object { "$($_.Step): $($_.Detail)" }) -join ' | ')
        ChangesMade = @($script:changes | Where-Object { $_.Email -eq $p.Upn }).Count
        ToDo        = ($p.ToDo -join "`n")
    }
    $chg = @($script:changes | Where-Object { $_.Email -eq $p.Upn })
    Save-Csv @($row) 'Offboarding Log.csv'
    Save-Csv $chg 'Offboarding Changes.csv'
    try {
        Write-LogGraph $row $chg
        Write-Host "  Logged to Offboarding Log.xlsx online (Log + Changes tabs)" -ForegroundColor DarkGray
    } catch {
        Write-Host "  Couldn't write the Offboarding Log ($(FirstLine $_)) - it's in Results\Offboarding Log.csv / Offboarding Changes.csv" -ForegroundColor Yellow
        $row.Failed = (($row.Failed, "Offboarding Log: $(FirstLine $_)") | Where-Object { $_ }) -join ' | '
    }
    return $row
}
function Send-Notice($p, $logRow) {
    # everyone on the list except whoever ran it (they just watched it happen)
    $to = @($NotifyEmail | Where-Object { $_ -and $_.Trim() -ine $script:runBy } | ForEach-Object { $_.Trim() })
    if (-not $to) { return }
    if ($TestOnly -and -not $NotifyOnTestRuns) { return }
    $mine = @($script:rows | Where-Object { $_.User -eq $p.Upn })
    $tbl = '<table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Segoe UI,Arial;font-size:13px">' +
           '<tr><th align="left">Step</th><th align="left">Result</th><th align="left">Detail</th></tr>' +
           (($mine | ForEach-Object { "<tr><td>$(Html $_.Step)</td><td>$(Html $_.Result)</td><td>$(Html $_.Detail)</td></tr>" }) -join '') + '</table>'
    $todo = '<p><b>Still to do:</b><br>' + (($p.ToDo | ForEach-Object { Html $_ }) -join '<br>') + '</p>'
    $html = "<p><b>$(Html $script:runBy)</b> ran the offboarding script$(if ($TestOnly) { ' (TEST - nothing changed)' }) on $(Html $env:COMPUTERNAME) at $($logRow.Date) (script version $ScriptVersion).</p>" +
            "<p><b>User:</b> $(Html $p.Name) ($(Html $p.Upn))<br><b>Term date:</b> $($logRow.TermDate)<br><b>Manager:</b> $(Html $logRow.Manager)<br>" +
            "<b>Devices provided:</b> $(Html $logRow.DevicesProvided)<br><b>Call forwarding:</b> $(Html $logRow.CallForward)<br><b>License kept:</b> $(Html $logRow.LicenseKept)</p>" + $todo + $tbl
    $msg = @{
        message = @{
            subject      = "Offboarding: $($p.Name) - run by $($script:runBy)$(if ($TestOnly) { ' (TEST)' })"
            body         = @{ contentType = 'HTML'; content = $html }
            toRecipients = @($to | ForEach-Object { @{ emailAddress = @{ address = $_ } } })
        }
        saveToSentItems = $true
    } | ConvertTo-Json -Depth 6
    try {
        Invoke-MgGraphRequest -Method POST -Uri "$G/me/sendMail" -Body $msg -ContentType 'application/json' | Out-Null
        Write-Host "  Notice emailed to $($to -join ', ')" -ForegroundColor DarkGray
    } catch { Write-Host "  Couldn't email $($to -join ', ') ($(FirstLine $_))" -ForegroundColor Yellow }
}

function Do-Offboard($p) {
    $upn = $p.Upn
    $script:devStatus = if ($p.IsLitHold) { $LitHoldTrackerStatus } else { $NewTrackerStatus }
    Write-Host ''
    if ($p.Mailbox -and -not $TestOnly -and -not $p.IsLitHold) {
        # start this first - it can take a while before their calendar opens up
        try { Grant-CalendarAccess $upn } catch { Write-Host "  (couldn't give you calendar access yet: $(FirstLine $_))" -ForegroundColor DarkGray }
    }
    Run-Step 'Block sign-in' 'block sign-in, reset password, sign out of everything' {
        $b = @{ accountEnabled = $false; passwordProfile = @{ forceChangePasswordNextSignIn = $true; password = (New-Password) } } | ConvertTo-Json
        Invoke-MgGraphRequest -Method PATCH -Uri "$G/users/$($p.Id)" -Body $b -ContentType 'application/json' | Out-Null
        Track 'Entra ID' $upn 'accountEnabled' $p.Enabled 'False'
        Track 'Entra ID' $upn 'password' '' 'reset to a random password (not saved)'
        Invoke-MgGraphRequest -Method POST -Uri "$G/users/$($p.Id)/revokeSignInSessions" | Out-Null
        Track 'Entra ID' $upn 'sign-in sessions' 'active' 'revoked'
        'sign-in blocked, password reset, signed out everywhere'
    }
    if ($p.Mailbox) {
        if ($p.IsLitHold) { Log 'Cancel their meetings' 'Skipped' 'Lit Hold - calendar and email are kept as they are' }
        else { Run-Step 'Cancel their meetings' "cancel meetings they organized for the next $CalendarYears years" {
            Remove-CalendarEvents -Identity $upn -CancelOrganizedMeetings -QueryStartDate (Get-Date).Date -QueryWindowInDays ([math]::Min(1825, 365 * $CalendarYears)) -Confirm:$false
            Track 'Exchange' "$upn calendar" 'meetings they organized' 'scheduled' 'cancelled (attendees notified)'
            'meetings they organized are cancelled'
        } }
        Run-Step 'Shared mailbox' $(if ($p.Manager) { "convert to shared, forward new email to $($p.Manager.displayName)" + $(if (-not $p.ForwardOnly) { ' + Full Access to the mailbox' } else { '' }) } else { 'convert to shared (no manager to forward to)' }) {
            $o = @()
            $oldType = "" + $p.Mailbox.RecipientTypeDetails
            if ($oldType -ne 'SharedMailbox') { Set-Mailbox -Identity $upn -Type Shared -Confirm:$false; Track 'Exchange' "$upn mailbox" 'type' $oldType 'SharedMailbox'; $o += 'converted to shared' } else { $o += 'already shared' }
            if ($p.Manager) {
                # always: new email is forwarded to the manager, and a copy stays in the mailbox (records / Lit Hold)
                $oldFwd = "" + $p.Mailbox.ForwardingAddress
                Set-Mailbox -Identity $upn -ForwardingAddress $p.Manager.userPrincipalName -DeliverToMailboxAndForward $true -Confirm:$false -WarningAction SilentlyContinue
                Track 'Exchange' "$upn mailbox" 'forwarding' $oldFwd "$($p.Manager.userPrincipalName) (copy kept in the mailbox)"
                $o += "new email forwarded to $($p.Manager.displayName)"
                # only when asked: the manager can also open the whole mailbox (old email too)
                if (-not $p.ForwardOnly) {
                    Add-MailboxPermission -Identity $upn -User $p.Manager.userPrincipalName -AccessRights FullAccess -InheritanceType All -AutoMapping $true -Confirm:$false -WarningAction SilentlyContinue | Out-Null
                    Track 'Exchange' "$upn mailbox" 'Full Access' '' $p.Manager.userPrincipalName
                    $o += "Full Access for $($p.Manager.displayName)"
                }
            } else { $o += 'NO manager - set up forwarding / access by hand' }
            if ($HideFromGAL) { Set-Mailbox -Identity $upn -HiddenFromAddressListsEnabled $true -Confirm:$false; Track 'Exchange' "$upn mailbox" 'hidden from address book' 'False' 'True'; $o += 'hidden from address book' }
            $o
        }
    } else { Log 'Mailbox steps' 'Skipped' 'no mailbox found' }

    if ($ClearFields) {
        Run-Step 'Clear profile' ('clear ' + ($ClearFields -join ', ') + " (was: $($p.Mobile) $($p.Phones -join ' '))") {
            $b = @{}
            foreach ($f in $ClearFields) { if ($f -eq 'businessPhones') { $b[$f] = @() } else { $b[$f] = $null } }
            Invoke-MgGraphRequest -Method PATCH -Uri "$G/users/$($p.Id)" -Body ($b | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            foreach ($f in $ClearFields) {
                $old = switch ($f) { 'mobilePhone' { $p.Mobile } 'businessPhones' { $p.Phones -join ', ' } default { '' } }
                Track 'Entra ID' $upn $f $old ''
            }
            "cleared (was: mobile $($p.Mobile); office $($p.Phones -join ', '))"
        }
    }

    $direct = @($p.Licenses | Where-Object { $_.Direct })
    if ($p.IsLitHold) {
        # Lit Hold: give them Exchange Online (Plan 2) and take away everything else in one go, so the mailbox is never unlicensed
        $eop2 = $script:skuList | Where-Object { $_.skuPartNumber -eq $LitHoldSku } | Select-Object -First 1
        $has = $p.Licenses | Where-Object { $_.SkuId -eq "$($eop2.skuId)" }
        $others = @($direct | Where-Object { -not $eop2 -or $_.SkuId -ne "$($eop2.skuId)" })
        Run-Step 'Licenses' ("Lit Hold: assign Exchange Online (Plan 2)" + $(if ($others) { ', remove ' + (($others | ForEach-Object { $_.Name }) -join ', ') } else { '' })) {
            if (-not $eop2) { throw "no Exchange Online (Plan 2) ($LitHoldSku) licenses in the tenant - licenses left as they are" }
            if (-not $has) {
                $free = [int]$eop2.prepaidUnits.enabled - [int]$eop2.consumedUnits
                if ($free -lt 1) { throw "no free Exchange Online (Plan 2) licenses ($($eop2.consumedUnits) of $($eop2.prepaidUnits.enabled) used) - licenses left as they are; free one up and assign it by hand" }
            }
            $add = if ($has) { @() } else { @(@{ skuId = "$($eop2.skuId)"; disabledPlans = @() }) }
            $b = @{ addLicenses = $add; removeLicenses = @($others | ForEach-Object { $_.SkuId }) } | ConvertTo-Json -Depth 4
            Invoke-MgGraphRequest -Method POST -Uri "$G/users/$($p.Id)/assignLicense" -Body $b -ContentType 'application/json' | Out-Null
            if (-not $has) { Track 'Licenses' "$LitHoldSku ($($eop2.skuId))" 'assigned' '' 'added (Lit Hold)' }
            foreach ($l in $others) { Track 'Licenses' "$($l.Name) ($($l.SkuId))" 'assigned' 'yes' 'removed' }
            $(if ($has) { 'already had Exchange Online (Plan 2)' } else { 'Exchange Online (Plan 2) assigned' }) + $(if ($others) { '; removed ' + (($others | ForEach-Object { $_.Name }) -join ', ') } else { '' })
        }
    }
    elseif ($p.KeepLicense) { Log 'Licenses' 'Skipped' $script:keepWhy }
    elseif (-not $direct) { Log 'Licenses' 'Skipped' $(if ($p.Licenses) { 'only group licenses - they drop off with the groups' } else { 'no licenses' }) }
    else {
        Run-Step 'Licenses' ('remove ' + (($direct | ForEach-Object { $_.Name }) -join ', ')) {
            $b = @{ addLicenses = @(); removeLicenses = @($direct | ForEach-Object { $_.SkuId }) } | ConvertTo-Json -Depth 3
            Invoke-MgGraphRequest -Method POST -Uri "$G/users/$($p.Id)/assignLicense" -Body $b -ContentType 'application/json' | Out-Null
            foreach ($l in $direct) { Track 'Licenses' "$($l.Name) ($($l.SkuId))" 'assigned' 'yes' 'removed' }
            'removed ' + (($direct | ForEach-Object { $_.Name }) -join ', ')
        }
    }

    $removable = @($p.Groups | Where-Object { -not ($_.groupTypes -contains 'DynamicMembership') -and -not $_.onPremisesSyncEnabled })
    $stuck     = @($p.Groups | Where-Object { ($_.groupTypes -contains 'DynamicMembership') -or $_.onPremisesSyncEnabled })
    Run-Step 'Remove groups' "remove from $($removable.Count) group(s)" {
        $ok = 0; $failed = @()
        foreach ($g in $removable) {
            # try each way of removing a member until one works:
            #  Microsoft 365 groups (Exchange calls these "GroupMailbox"): Graph, then Remove-UnifiedGroupLinks
            #  distribution lists / mail-enabled security: Remove-DistributionGroupMember, then the others
            $unified = ($g.groupTypes -contains 'Unified')
            $gid = $(if ($g.mail) { $g.mail } else { $g.id })
            $ways = @(
                @{ n = 'Graph';    s = { Invoke-MgGraphRequest -Method DELETE -Uri ("https://graph.microsoft.com/v1.0/groups/" + $g.id + "/members/" + $p.Id + '/$ref') | Out-Null } },
                @{ n = 'M365 group'; s = { $r = Remove-UnifiedGroupLinks -Identity $g.id -LinkType Members -Links $upn -Confirm:$false -ErrorAction Stop
                                     if (@($r.FailedMembers | Where-Object { $_ }).Count) { throw "Exchange couldn't remove them: $(@($r.FailedMembers) -join ', ')" } } },
                @{ n = 'DL';       s = { Remove-DistributionGroupMember -Identity $gid -Member $upn -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop | Out-Null } }
            )
            if ($g.mailEnabled -and -not $unified) { $ways = @($ways[2], $ways[0], $ways[1]) }
            elseif (-not $g.mailEnabled) { $ways = @($ways[0]) }
            $done = $false; $errs = @()
            foreach ($w in $ways) {
                try { & $w.s; $done = $true; break } catch { $errs += "$($w.n): $(FirstLine $_)" }
            }
            if ($done) { Track 'Groups' "$($g.displayName) ($($g.id))" 'member' $upn 'removed'; $ok++ }
            else { $failed += "$($g.displayName) (" + ($errs -join ' / ') + ")" }
        }
        "removed from $ok of $($removable.Count)"
        if ($failed) { 'FAILED: ' + ($failed -join ', ') }
        if ($stuck) { "dynamic / synced (not removed): " + (($stuck | ForEach-Object { $_.displayName }) -join ', ') }
    }

    if ($script:term) { Run-Step 'Termination sheet' "add row: $($p.Name) / $($p.TermDate.ToString('MM/dd/yyyy')) / $(if ($p.Manager) { $p.Manager.displayName })" { Add-TermRow $p } }
    else { Log 'Termination sheet' 'FAILED' 'Termination Spreadsheet not reachable - add the row by hand' }

    if ($script:tracker) {
        $nUse = @($p.Devices | Where-Object { $_.Status -eq 'In Use' }).Count
        Run-Step 'Asset Tracker' "$nUse In Use device(s) -> $($script:devStatus)" {
            try { Update-Tracker $p }
            catch {
                $list = (@($p.Devices | Where-Object { $_.Status -eq 'In Use' }) | ForEach-Object { DeviceText $_ }) -join ', '
                throw "tracker NOT updated ($(FirstLine $_)) - set these to $($script:devStatus) by hand: $list"
            }
        }
    } else { Log 'Asset Tracker' 'FAILED' 'Asset Tracker not loaded - update their devices by hand' }

    if ($p.Chat -and $p.Chat.Chat) { Run-Step 'Equipment request' "post to $($p.Chat.Label)" { Post-EquipmentRequest $p } }
    elseif ($p.Chat) { Log 'Equipment request' 'Skipped' $p.Chat.Problem }
    else { Log 'Equipment request' 'Skipped' 'no branch given' }

    # Lit Hold: turn on Litigation Hold now that Exchange Online (Plan 2) is assigned
    if ($p.IsLitHold -and $p.Mailbox) {
        Run-Step 'Litigation Hold' 'turn on Litigation Hold on the mailbox' {
            if ($p.Mailbox.LitigationHoldEnabled) { 'already on Litigation Hold' }
            else {
                $done = $false
                for ($try = 1; $try -le 6 -and -not $done; $try++) {
                    try { Set-Mailbox -Identity $upn -LitigationHoldEnabled $true -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop; $done = $true }
                    catch {
                        if ($try -eq 6) { throw "couldn't turn it on yet ($(FirstLine $_)) - the new license may still be applying; turn on Litigation Hold in Exchange admin later" }
                        Write-Host "     waiting for the Exchange Online (Plan 2) license to apply ($try/6)..." -ForegroundColor DarkGray
                        Start-Sleep -Seconds 30
                    }
                }
                Track 'Exchange' "$upn mailbox" 'LitigationHoldEnabled' 'False' 'True'
                'Litigation Hold turned on'
            }
        }
    }

    # last, so their calendar access has had the most time to kick in (not for Lit Hold - nothing on their calendar is touched)
    if ($p.Mailbox -and -not $p.IsLitHold) {
        Run-Step 'Decline invites' "decline meetings they were invited to for the next $CalendarYears years" {
            $r = Decline-Meetings $upn
            Track 'Exchange' "$upn calendar" 'meetings they were invited to' 'accepted / tentative' $r
            $r
        }
    }
    elseif ($p.IsLitHold) { Log 'Decline invites' 'Skipped' 'Lit Hold - calendar and email are kept as they are' }
}

# ================= main =================
# ---- modules: installs them the first time, and works around Documents being redirected to OneDrive ----
$LocalModules = Join-Path $env:LOCALAPPDATA 'PSModules'          # fallback spot outside OneDrive
if ((Test-Path -LiteralPath $LocalModules) -and ($env:PSModulePath -notlike "*$LocalModules*")) { $env:PSModulePath = "$LocalModules;$env:PSModulePath" }
# Exchange is loaded BEFORE Graph on purpose: the other way round, the two modules' sign-in libraries clash
# ("Method not found ... WithBroker") on some PCs
foreach ($m in @('ExchangeOnlineManagement')) {
    if (-not (Get-Module -ListAvailable -Name $m)) {
        Write-Host "First run: installing $m (one time, takes a minute)..." -ForegroundColor Cyan
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
            Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
        }
        try {
            # make sure the normal (Documents\WindowsPowerShell\Modules) folder exists - missing when Documents is in OneDrive
            $userMods = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'
            if (-not (Test-Path -LiteralPath $userMods)) { New-Item -ItemType Directory -Force -Path $userMods | Out-Null }
            Install-Module $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            # still failing (OneDrive) - put it in a local folder instead
            if (-not (Test-Path -LiteralPath $LocalModules)) { New-Item -ItemType Directory -Force -Path $LocalModules | Out-Null }
            # (no -Force: -Force also tries to overwrite PackageManagement / PowerShellGet, which are in use)
            $old = Join-Path $LocalModules $m
            if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue }
            Save-Module $m -Path $LocalModules -Repository PSGallery -ErrorAction Stop
            if ($env:PSModulePath -notlike "*$LocalModules*") { $env:PSModulePath = "$LocalModules;$env:PSModulePath" }
        }
    }
}
# Only Exchange is loaded now. Graph is loaded AFTER Exchange has signed in - loading Graph first puts an older copy of
# Microsoft's sign-in library in memory and Exchange then fails with "Method not found ... WithBroker".
Import-Module ExchangeOnlineManagement
try {
    if (-not (Test-Path -LiteralPath $ResultsFolder)) { New-Item -ItemType Directory -Force -Path $ResultsFolder -ErrorAction Stop | Out-Null }
    $probe = Join-Path $ResultsFolder ('.write-test-' + $env:USERNAME)
    Set-Content -LiteralPath $probe -Value 'x' -ErrorAction Stop; Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
} catch {
    Write-Host "  Can't write to $ResultsFolder - saving results in $ResultsFallback instead" -ForegroundColor Yellow
    $ResultsFolder = $ResultsFallback
    if (-not (Test-Path -LiteralPath $ResultsFolder)) { New-Item -ItemType Directory -Force -Path $ResultsFolder | Out-Null }
}

Write-Host 'Signing in to Microsoft 365...' -ForegroundColor Cyan
if ($SwitchUser) {
    # forget the saved sign-in and show the browser account picker, so another account can be used
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
    Write-Host '  A browser window will open - choose "Use another account" and sign in as the other user.' -ForegroundColor Yellow
}
# Exchange first. Normally the Windows sign-in (picks up the account you're logged into Windows with);
# -SwitchUser, or if the Windows sign-in fails, a browser sign-in instead.
$canNoWam = (Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')
$exo = @{ ShowBanner = $false }
if ($SwitchUser -and $canNoWam) { $exo.DisableWAM = $true }
try { Connect-ExchangeOnline @exo -ErrorAction Stop }
catch {
    if ($exo.DisableWAM -or -not $canNoWam) { throw }
    Write-Host "  Windows sign-in didn't work here ($(FirstLine $_)) - using the browser sign-in instead" -ForegroundColor DarkGray
    $exo.DisableWAM = $true
    Connect-ExchangeOnline @exo -ErrorAction Stop
}
$exoUser = (Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$script:runBy = Connect-Graph $exoUser -Browser:($SwitchUser -or [bool]$exo.DisableWAM)
Write-Host "Signed in as $($script:runBy)   (offboarding script version $ScriptVersion)" -ForegroundColor DarkGray
if ($exoUser -and $exoUser -ine $script:runBy) {
    Write-Host "  Exchange is signed in as $exoUser but Microsoft 365 as $($script:runBy) - close this window and sign in with the same account both times." -ForegroundColor Red
    Read-Host 'Press Enter to close'; return
}

if ($CalendarOnly) {
    try { Grant-CalendarAccess $CalendarOnly; Write-Host (Decline-Meetings $CalendarOnly 12) -ForegroundColor Green } catch { Write-Host (FirstLine $_) -ForegroundColor Red }
    Read-Host "`nFinished - press Enter to close"
    return
}

Write-Host 'Loading the Asset Tracker, roles sheet and Teams chats...' -ForegroundColor Cyan
$script:skus = @{}
$script:skuList = @(GetAll "$G/subscribedSkus")
foreach ($s in $script:skuList) { $script:skus["$($s.skuId)"] = $s.skuPartNumber }
try { $script:tracker = Load-Tracker } catch { $script:tracker = $null; Write-Host "  Asset Tracker not loaded: $(FirstLine $_)" -ForegroundColor Yellow }
try { $script:locs = Load-Locations } catch { $script:locs = $null; Write-Host "  Locations file not loaded (branch won't fill in by itself): $(FirstLine $_)" -ForegroundColor Yellow }
try { $script:roles = Load-Roles } catch { $script:roles = $null; Write-Host "  Roles sheet not loaded: $(FirstLine $_)" -ForegroundColor Yellow }
try { $script:trackerItem = Get-SpItemForLocal (Get-TrackerLocal); Write-Host "  Asset Tracker online: $($script:trackerItem.Name)" -ForegroundColor DarkGray }
catch { $script:trackerItem = $null; Write-Host "  Asset Tracker online copy not found ($(FirstLine $_)) - device updates will need doing by hand" -ForegroundColor Yellow }
try { $script:logItem = Get-SpItemForLocal $LogBookPath; Write-Host "  Offboarding Log online: $($script:logItem.Name)" -ForegroundColor DarkGray }
catch { $script:logItem = $null; Write-Host "  Offboarding Log.xlsx not found online - put the starter file in the Offboarding folder (rows go to the Results CSVs until then)" -ForegroundColor Yellow }
try { $script:term = Resolve-TermSheet; Write-Host "  Termination Spreadsheet: $($script:term.File) / $($script:term.Tab)" -ForegroundColor DarkGray }
catch { $script:term = $null; Write-Host "  Termination Spreadsheet not reachable ($(FirstLine $_)) - check `$TermSheetUrl and that you can edit it" -ForegroundColor Yellow }
if (-not $TestOnly -and $script:logItem -and $script:trackerItem) {
    try { Invoke-TrackerQueue } catch { Write-Host "  Couldn't check the Tracker Queue: $(FirstLine $_)" -ForegroundColor Yellow }
}
$script:chatMap = @{}
$mapFile = Join-Path $here 'Teams Chats.csv'
if (Test-Path -LiteralPath $mapFile) { foreach ($m in (Import-Csv -LiteralPath $mapFile)) { if ($m.Branch) { $script:chatMap[$m.Branch.Trim().ToUpper()] = $m.Chat } } }
$all = @(GetAll "$G/me/chats?`$expand=members&`$top=50")
$script:chats = @($all | Where-Object { $_.chatType -eq 'group' })
$script:ones  = @($all | Where-Object { $_.chatType -eq 'oneOnOne' })
if ($TestOnly) { Write-Host 'TEST ONLY - nothing will be changed.' -ForegroundColor Yellow }

try {
    while ($true) {
        $email = Read-Host "`nTermed user's email (Enter to finish)"
        if ([string]::IsNullOrWhiteSpace($email)) { break }
        $email = $email.Trim()
        try { $p = Get-Details $email } catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Red; continue }
        $script:cur = $p.Upn; $script:curName = $p.Name
        Show-Details $p
        Write-Host ''

        # --- confirm / adjust ---
        $d = Ask '  Term date' $p.TermDate.ToString('MM/dd/yyyy')
        try { $p.TermDate = [datetime]::Parse($d, [Globalization.CultureInfo]'en-US').Date } catch { Write-Host "  '$d' isn't a date - using today" -ForegroundColor Yellow }

        $mDefault = if ($p.Manager) { $p.Manager.mail } else { '' }
        $mEmail = Ask '  Manager email (gets the mailbox)' $mDefault
        if ($mEmail -and $mEmail -ne $mDefault) {
            try { $mu = Find-User $mEmail; if ($mu) { $p.Manager = $mu } else { Write-Host "  no user $mEmail - keeping $mDefault" -ForegroundColor Yellow } }
            catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Yellow }
        }

        if (-not $p.Software -and $script:roles) {
            $rl = Ask "  Role '$($p.Title)' isn't in the roles sheet - type the role or abbreviation (Enter to skip)" ''
            if ($rl) { $p.Software = Get-Software $rl; if (-not $p.Software) { Write-Host '  still not found - the checklist will say to check by hand' -ForegroundColor Yellow } }
        }

        $guess = Get-BranchCode $p.Office
        if ($guess -eq '?MET') {
            $a = Ask "  Their 365 office is just 'Contoso Health' - are they at the MET branch? (Y = MET, N = remote / other)" 'Y'
            $guess = if ($a -match '^(?i)y') { 'MET' } else { 'RMT' }
        }
        $br = Ask "  Branch for the equipment request (365 office: $(if ($p.Office) { $p.Office } else { 'blank' }); type NONE to not post)" $guess
        if ($br -match '^(?i)none$') { $br = '' }
        if ($br) {
            $isRemote = ($RemoteBranches -contains $br.ToUpper()) -or ($br -match '(?i)remote')
            $p.Chat = if ($isRemote) { if ($p.Manager) { Find-ManagerChat $p.Manager.id $p.Manager.displayName } else { @{ Problem = 'remote, and no manager to message' } } } else { Find-Chat $br }
            if ($p.Chat.Chat) { Write-Host "  -> $($p.Chat.Label)" -ForegroundColor DarkGray } else { Write-Host "  -> $($p.Chat.Problem)" -ForegroundColor Yellow }
        }

        $big = ($p.SizeGB -and $p.SizeGB -gt 49)
        $kDefault = if ($p.LitHold) { 'Y' } else { 'N' }
        $fw = Ask '  Email forwarding only? (Y = forward new email to the manager, N = forward + give the manager access to the whole mailbox)' 'Y'
        $p.ForwardOnly = ($fw -notmatch '^(?i)n')
        $k = Ask '  Lit Hold? (Y/N)' $kDefault
        $p.IsLitHold = ($k -match '^(?i)y')
        $p.KeepLicense = $false
        if ($p.IsLitHold) {
            $script:keepWhy = 'Lit Hold - Exchange Online (Plan 2)'
            Write-Host "  Lit Hold: gets Exchange Online (Plan 2) + Litigation Hold, calendar and email are NOT touched, devices -> $LitHoldTrackerStatus" -ForegroundColor Yellow
        }
        if (-not $p.IsLitHold -and ($big -or $p.Archive)) {
            $p.KeepLicense = $true
            $script:keepWhy = $(if ($big) { "kept - mailbox is $($p.SizeGB) GB (shared mailboxes over 50 GB need a license)" } else { 'kept - mailbox has an archive (needs a license)' })
            Write-Host "  License will be $($script:keepWhy)" -ForegroundColor Yellow
        }

        $go = Read-Host $(if ($TestOnly) { "`n  Show what would happen for $($p.Name)? (Y/N)" } else { "`n  Offboard $($p.Name) now? Type Y to go ahead" })
        if ($go -notmatch '^(?i)y(es)?$') { Write-Host '  Skipped - nothing changed.' -ForegroundColor Yellow; continue }

        Do-Offboard $p
        Show-ToDo $p                       # lock devices / remove software / call forwarding
        Save-Checklist $p
        $logRow = Write-OffboardLog $p
        Send-Notice $p $logRow
    }
} finally {
    Close-Excel
    if ($script:rows) {
        $out = Join-Path $ResultsFolder ('{0}_Offboarding{1}.csv' -f (Get-Date -Format 'yyyy-MM-dd_HHmm'), $(if ($TestOnly) { '_TEST' } else { '' }))
        $script:rows | Export-Csv -LiteralPath $out -NoTypeInformation
        Write-Host "`nResults saved: $out" -ForegroundColor Cyan
    }
}
Read-Host "`nFinished - press Enter to close"
