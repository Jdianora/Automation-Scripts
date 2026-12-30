<#
  Sync-Devices.ps1 - keeps the Asset Tracker up to date when devices go out or come back.

  HOW TO RUN: double-click "Sync Devices.cmd" (or "Sync Devices - TEST.cmd" to only see what it WOULD do).

  Menu:
    [O] Onboarding ........ pick a start date; everyone on the New Hire IT SS Onboarding tab for that date who is
                            marked "Starting on time" in column B AND has a tracking number (column S, or T) is
                            offered. Their phone (P), tablet (R) and laptop (R / S / T) are assigned on the tracker.
    [R] Replacements ...... pick a date; the Replacement Devices rows with that Date are assigned the same way.
    [V] Receive devices ... scan / type IMEIs of devices that came back - they go to In Office - Unused. Blank line
                            when done (Q cancels). Then a checklist of what to unenroll in Knox / retire in Intune.
                            A Lit Hold device goes to 'Pending Lit Hold - In Office' (keeps its name, stays enrolled) and the
                            people in $LitHoldNotify are emailed right away.
    [U] Unenroll list ..... every device that is NOT In Use on the tracker but is still enrolled in Knox, as a
                            checklist (uses the newest Knox Device List export in Downloads).

  Assigning a device = Status In Use, Device Name (First.Last_Android_N for phones / tablets, CH-LOC-FLAST for
  laptops) and "Assigned to ... <date>" added to Comments.
    - In Office - Unused .............. assigned
    - In Use and already theirs ....... skipped (safe to run again)
    - In Use by someone else / other .. asks first (No is the default)
    - Garbage, Lost, Lit Hold ......... never touched
    - Not on the tracker .............. asks, then adds a row
  Nothing is written until you check the list and type Y. Only the changed cells are written, straight into the
  online tracker, so it's fine for people to have it open.

  Every run: a CSV in the Onboarding\Automations\Logs folder, a line per device on the tracker's Custody Log tab
  (if it has one), and a summary email to $NotifyEmail (same as the offboarding script).

  Needs: edit access to the Asset Tracker, the IT Team library synced. Excel is NOT needed.
  Module (installed automatically the first time): ExchangeOnlineManagement - only for its sign-in library.
#>
param(
    [switch]$TestOnly,
    [switch]$SwitchUser          # sign in as a different Microsoft 365 account
)
$ErrorActionPreference = 'Stop'
$ScriptVersion = '2026-12-30'
trap { Write-Host "`nERROR: $(($_.Exception.Message -split "`n")[0])" -ForegroundColor Red; Write-Host "  at line $($_.InvocationInfo.ScriptLineNumber)" -ForegroundColor DarkGray; Read-Host 'Press Enter to close'; break }

# ---------------- settings ----------------
$SyncRoot      = Join-Path $env:USERPROFILE 'Contoso Health'
$TrackerPath   = Join-Path $SyncRoot 'IT - Documents\02 - Assets & Devices\Asset_Tracker.xlsx'
$TrackerTab    = 'Master'
$CustodyTab    = 'Custody Log'          # a line per device is added here if the tab exists ('' = never)
$OnboardFolder = Join-Path $SyncRoot 'IT - Documents\05 - Onboarding, Offboarding and Replacement Devices\Onboarding'
$OnboardPath   = Join-Path $OnboardFolder 'New Hire IT SS.xlsm'     # read only
$OnboardTab    = 'Onboarding'
$ReplaceTab    = 'Replacement Devices'
$LogFolder     = Join-Path $OnboardFolder 'Automations\Logs'
$LogFallback   = Join-Path $env:USERPROFILE 'Device Sync Logs'
# who gets the summary email - everyone here except whoever ran it (same as the offboarding script)
$NotifyEmail   = @('Alex.Admin@contoso.com')
$EmailRunnerToo  = $false               # $true = the person who ran it gets the email too
$NotifyOnTestRuns = $false
$EmailDomain   = '@contoso.com'

# Onboarding tab columns (header row 1)
$OnbCol = @{ Start = 'A'; Ready = 'B'; First = 'C'; Last = 'D'; Area = 'E'; SendTo = 'F'; Title = 'H'; Email = 'L'
             Phone = 'P'; Tablet = 'R'; Extra1 = 'S'; Extra2 = 'T' }
$ReadyText     = 'starting on time'     # column B has to contain this
# Replacement Devices tab - found by header text in row 1
$RepHdr = @{ Date = 'date'; Name = 'name'; Device = 'requested device'; Serial = 'imei|serial'; Location = 'location'; Email = 'email' }

$UnusedStatus  = 'In Office - Unused'
$InUseStatus   = 'In Use'
$NeverTouch    = '^(Garbage/Retired|Lost)$'                 # never assigned or received
$LitHoldRx     = '(?i)lit hold'
$LitHoldInOffice = 'Pending Lit Hold - In Office'   # a Lit Hold device that comes back goes here (shows on the tracker's 'Lit Hold - In Office' tab) - keeps its name, stays enrolled, kept in the closet
$LitHoldInOfficeRx = '(?i)lit hold.*in office'   # already back (this or the older 'Pending Lit Hold - In Office')
# who is emailed straight away when a Lit Hold device is received (the person who ran it is always included)
$LitHoldNotify = @('Alex.Admin@contoso.com')
$NoAskReceive  = '^(Termed - With Manager|Termed - Not Turned In)$'   # received without asking
$LocationAliases = @{ 'NORTHSIDE' = 'NTH'; 'SUMMIT' = 'SMT'; 'REMOTE START' = 'HOME'; 'REMOTE' = 'HOME' }   # remote laptops are named CH-HOME-...
$LaptopPrefix  = 'CH-'
# Knox export for the unenroll checks: the newest Device_List_*.xlsx in these folders
$KnoxExportFolders = @((Join-Path $env:USERPROFILE 'Downloads'), (Join-Path $OnboardFolder 'Automations\Knox Exports'))
$KnoxExportPattern = 'Device_List_*.xlsx'
$KnoxMinRows = 200          # an export with fewer devices than this is treated as filtered and skipped

$G = 'https://graph.microsoft.com/v1.0'
$GraphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$GraphScopes = [string[]]@('User.ReadWrite.All', 'Directory.AccessAsUser.All', 'GroupMember.ReadWrite.All', 'Group.Read.All',
    'Organization.Read.All', 'Calendars.ReadWrite.Shared', 'Files.ReadWrite.All', 'Sites.ReadWrite.All', 'Mail.Send',
    'Chat.ReadBasic', 'Chat.Read', 'ChatMember.Read', 'ChatMessage.Send' | ForEach-Object { "https://graph.microsoft.com/$_" })
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$NsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# ================= shared helpers (same as Offboard-User.ps1) =================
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
function GetAll([string]$uri) {
    $out = @()
    while ($uri) { $r = Invoke-MgGraphRequest -Method GET -Uri $uri; $out += $r.value; $uri = $r.'@odata.nextLink' }
    return $out
}
function Letters([string]$s) { ($s -replace '[^A-Za-z]', '').ToLower() }
function Html([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }
function FirstLine($e) { ((("" + $e.Exception.Message) -split "`n")[0]).Trim() }
function CellText($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) { if ($v -eq [math]::Floor($v)) { return ('{0:0}' -f $v) } else { return "$v" } }
    return ("" + $v).Trim()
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
function TrackKey($v) { return (((CellText $v).ToUpper()) -replace '[^A-Z0-9]', '') }
function ColLetter([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [math]::Floor(($n - 1) / 26) }; return $s }

# ================= device sync =================
function Ask([string]$q, [bool]$default = $false) {
    $d = if ($default) { 'Y/n' } else { 'y/N' }
    $a = (Read-Host "$q [$d]").Trim()
    if (-not $a) { return $default }
    return ($a -match '^(?i)y')
}
function To-Date($v) {
    $s = ("" + $v).Trim()
    if (-not $s) { return $null }
    $d = 0.0
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$d) -and $d -gt 20000 -and $d -lt 80000) {
        return [DateTime]::FromOADate($d).Date
    }
    $dt = [DateTime]::MinValue
    foreach ($f in 'M/d/yyyy', 'M/d/yy', 'M-d-yyyy', 'yyyy-MM-dd', 'M/d/yyyy h:mm:ss tt') {
        if ([DateTime]::TryParseExact($s, $f, [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$dt)) { return $dt.Date }
    }
    if ([DateTime]::TryParse($s, [Globalization.CultureInfo]'en-US', 'None', [ref]$dt)) { return $dt.Date }
    return $null
}
function Read-Date([string]$prompt, $default) {
    while ($true) {
        $a = (Read-Host "$prompt [$($default.ToString('M/d/yyyy'))]").Trim()
        if (-not $a) { return $default }
        if ($a -match '^\d{1,2}/\d{1,2}$') {
            $d = To-Date "$a/$($default.Year)"
            if ($d -and $d -lt (Get-Date).Date.AddMonths(-6)) { $d = $d.AddYears(1) }
        } else { $d = To-Date $a }
        if ($d) { return $d }
        Write-Host '  Type a date like 1/4 or 1/4/2027' -ForegroundColor Yellow
    }
}
function Is-Tracking([string]$s) {
    $c = ($s -replace '[\s-]', '').ToUpper()
    if (-not $c) { return $false }
    if ($c -match '^1Z[0-9A-Z]{16}$') { return $true }                   # UPS
    if ($c -match '^\d{12,34}$' -and ($s -match '\s' -or $c.Length -ne 15)) { return $true }   # FedEx / USPS (an IMEI is 15 digits, no spaces)
    return $false
}
function Full-Imei([string]$s) {
    # an IMEI is 14 digits + a check digit worked out from them (Luhn). Some tablets report only the 14 to Knox.
    # 14 digits in -> the full 15-digit IMEI out; anything else comes back as it was
    $d = ($s -replace '\s', '')
    if ($d -notmatch '^\d{14}$') { return $s }
    $sum = 0
    for ($i = 0; $i -lt 14; $i++) { $n = [int]::Parse([string]$d[13 - $i]); if ($i % 2 -eq 0) { $n *= 2; if ($n -gt 9) { $n -= 9 } }; $sum += $n }
    return $d + ((10 - $sum % 10) % 10)
}
function Is-Imei([string]$s) { return ((($s -replace '\s', '')) -match '^\d{14,16}$') }
function Clean([string]$s) { return ($s -replace '[^A-Za-z\-'']', '') }
function Parse-DeviceCell([string]$v) {
    # "PF6HDESE - 21QA0037US - LENOVO" -> serial PF6HDESE, model 21QA0037US, brand LENOVO.  A plain IMEI / serial comes back as is.
    $parts = @(($v.Trim()) -split '\s+-\s+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $parts) { return $null }
    $key = ($parts[0] -replace '\s', '')
    return [pscustomobject]@{ Key = $key; Model = $(if ($parts.Count -gt 1) { $parts[1] } else { '' }); Brand = $(if ($parts.Count -gt 2) { $parts[2] } else { '' }); Raw = $v.Trim() }
}
function Cell-Device([string]$v, [string]$imeiType, [string]$col) {
    # an IMEI -> the column's phone / tablet type; anything else (a serial, or SERIAL - MODEL - BRAND) -> Laptop
    $d = Parse-DeviceCell $v
    if (-not $d -or -not $d.Key) { return $null }
    $type = if (Is-Imei $d.Key) { $imeiType } else { 'Laptop' }
    return [pscustomobject]@{ Key = $d.Key; Type = $type; From = $col; Model = $d.Model; Brand = $d.Brand }
}
function Map-Loc([string]$loc) {
    $l = ("" + $loc).Trim().ToUpper()
    if ($LocationAliases.ContainsKey($l)) { return $LocationAliases[$l] }
    return ($l -replace '[^A-Z0-9]', '')
}
function Name-Number([string]$nm, [string]$base) {
    # "Didier.Fernandez--Rivas_Android_2" vs base "Didier.Fernandez-Rivas" -> 2 (only the letters are compared)
    if ($nm.Trim() -notmatch '^(?i)(.+?)_(?:android_?)?(\d+)$') { return 0 }
    $num = [int]$Matches[2]
    if ((Letters $Matches[1]) -ne (Letters $base)) { return 0 }
    return $num
}
function Is-Theirs([string]$nm, $p, [bool]$laptop) {
    if (-not $nm) { return $false }
    if ($laptop) {
        # CH-<anything>-<first initial + last name>
        $f = Letters $p.First
        $tag = $(if ($f) { $f.Substring(0, 1) } else { '' }) + (Letters $p.Last)
        return ($nm -match '^(?i)ch-' -and (Letters $nm).EndsWith($tag.ToLower()))
    }
    return ((Name-Number $nm "$($p.First).$($p.Last)") -gt 0)
}
function Laptop-Name($p) {
    $f = Clean $p.First
    return ($LaptopPrefix + (Map-Loc $p.Loc) + '-' + $(if ($f) { $f.Substring(0, 1) } else { '' }) + (Clean $p.Last)).ToUpper() -replace "'", ''
}

# ---- the tracker, read live from SharePoint ----
function Get-TrackerItem {
    if (-not $script:trackerItem) { $script:trackerItem = Get-SpItemForLocal (Find-File $TrackerPath) }
    return $script:trackerItem
}
function Read-Tracker([hashtable]$hd) {
    $it = Get-TrackerItem
    $base = "$G/drives/$($it.Drive)/items/$($it.Id)/workbook"
    $su = "$base/worksheets/$([uri]::EscapeDataString($TrackerTab))"
    $ur = Invoke-MgGraphRequest -Method GET -Uri "$su/usedRange(valuesOnly=true)?`$select=address,values" -Headers $hd
    $parts = (($ur.address -split '!')[-1]) -split ':'
    $firstRow = [int]($parts[0] -replace '[^0-9]', ''); $firstCol = ColNum ($parts[0] -replace '[0-9$]', '')
    $vals = @($ur.values)
    if ($firstRow -ne 1 -or -not $vals.Count) { throw "no header row on the $TrackerTab tab" }
    $hdr = @($vals[0]); $ci = @{}
    for ($i = 0; $i -lt $hdr.Count; $i++) {
        $h = CellText $hdr[$i]
        if (-not $ci.ContainsKey('Imei') -and $h -match '(?i)serial|imei') { $ci.Imei = $i }
        elseif (-not $ci.ContainsKey('Name') -and $h -match '(?i)device name') { $ci.Name = $i }
        elseif (-not $ci.ContainsKey('Type') -and $h -match '(?i)device type') { $ci.Type = $i }
        elseif (-not $ci.ContainsKey('Status') -and $h -match '(?i)^status') { $ci.Status = $i }
        elseif (-not $ci.ContainsKey('Comm') -and $h -match '(?i)^comment') { $ci.Comm = $i }
    }
    foreach ($k in 'Imei', 'Name', 'Type', 'Status', 'Comm') { if (-not $ci.ContainsKey($k)) { throw "couldn't find the $k column on the $TrackerTab tab" } }
    $idx = @{}; $last = 1
    for ($i = 1; $i -lt $vals.Count; $i++) {
        $k = TrackKey (@($vals[$i])[$ci.Imei])
        if ($k) { $last = $firstRow + $i; if (-not $idx.ContainsKey($k)) { $idx[$k] = $i } }
    }
    $col = @{}; foreach ($k in $ci.Keys) { $col[$k] = ColLetter ($firstCol + $ci[$k]) }
    return [pscustomobject]@{ Base = $base; Su = $su; Vals = $vals; Ci = $ci; Col = $col; Idx = $idx; FirstRow = $firstRow; LastRow = $last }
}
function Get-Row($t, [string]$key) {
    # exact match. If the sheet has a 14-digit IMEI (Knox shows some tablets without the last digit), the check
    # digit is worked out and that exact 15-digit IMEI is looked up - and the other way round, for a 15-digit IMEI
    # whose tracker row still has only the 14. Never a "close enough" match.
    $k = TrackKey $key
    if ($t.Idx.ContainsKey($k)) { $i = $t.Idx[$k] }
    elseif ($k -match '^\d{14}$' -and $t.Idx.ContainsKey((Full-Imei $k))) { $i = $t.Idx[(Full-Imei $k)] }
    elseif ($k -match '^\d{15}$' -and (Full-Imei $k.Substring(0, 14)) -eq $k -and $t.Idx.ContainsKey($k.Substring(0, 14))) { $i = $t.Idx[$k.Substring(0, 14)] }
    else { return $null }
    $r = @($t.Vals[$i])
    return [pscustomobject]@{ Row = $t.FirstRow + $i; Imei = CellText $r[$t.Ci.Imei]; Name = CellText $r[$t.Ci.Name]; Type = CellText $r[$t.Ci.Type]
                              Status = CellText $r[$t.Ci.Status]; Comm = CellText $r[$t.Ci.Comm] }
}
function Next-Number($t, [string]$base, $plans) {
    $hi = 0
    for ($i = 1; $i -lt $t.Vals.Count; $i++) { $n = Name-Number (CellText (@($t.Vals[$i])[$t.Ci.Name])) $base; if ($n -gt $hi) { $hi = $n } }
    foreach ($pl in $plans) { if ($pl.NewName) { $n = Name-Number $pl.NewName $base; if ($n -gt $hi) { $hi = $n } } }
    return ($hi + 1)
}

# ---- the New Hire IT SS (read only - the newest online copy) ----
function Read-Onboard([string]$tab) {
    $local = Find-File $OnboardPath
    try {
        $tmp = Save-SpCopy (Get-SpItemForLocal $local) '.xlsm'
        try { return (Read-Xlsx $tmp $tab) } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    } catch {
        return (Read-Xlsx $local $tab)
    }
}
function Get-NewHires {
    $rows = Read-Onboard $OnboardTab
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        if ($r.Row -le 1) { continue }
        $c = $r.Cells
        $first = ("" + $c[$OnbCol.First]).Trim(); $last = ("" + $c[$OnbCol.Last]).Trim()
        if (-not ($first -or $last)) { continue }
        $start = To-Date $c[$OnbCol.Start]
        $devs = @(); $tracking = ''
        $ph = ("" + $c[$OnbCol.Phone]).Trim(); if ($ph) { $dv = Cell-Device $ph 'Phone' $OnbCol.Phone; if ($dv) { $devs += $dv } }
        $tb = ("" + $c[$OnbCol.Tablet]).Trim(); if ($tb) { $dv = Cell-Device $tb 'Tablet' $OnbCol.Tablet; if ($dv) { $devs += $dv } }
        foreach ($x in $OnbCol.Extra1, $OnbCol.Extra2) {
            $v = ("" + $c[$x]).Trim()
            if (-not $v) { continue }
            if (Is-Tracking $v) { if (-not $tracking) { $tracking = $v } }
            else { $dv = Cell-Device $v 'Tablet' $x; if ($dv -and $dv.Key -match '^[A-Za-z0-9\-]{5,20}$') { $devs += $dv } }
        }
        $send = ("" + $c[$OnbCol.SendTo]).Trim(); $area = ("" + $c[$OnbCol.Area]).Trim()
        $loc = if ($send -match '^[A-Za-z]{2,6}$') { $send } else { $area }
        $email = ("" + $c[$OnbCol.Email]).Trim()
        if ($email -notmatch '@') { $email = "$(Clean $first).$(Clean $last)$EmailDomain" }
        $list.Add([pscustomobject]@{ Row = $r.Row; First = $first; Last = $last; Name = "$first $last"; Email = $email; Loc = $loc
                                     Title = ("" + $c[$OnbCol.Title]).Trim(); Start = $start; Ready = ("" + $c[$OnbCol.Ready]).Trim()
                                     Tracking = $tracking; Devices = $devs })
    }
    return $list
}
function Get-Replacements($hires) {
    $rows = Read-Onboard $ReplaceTab
    $hdr = $null; foreach ($r in $rows) { if ($r.Row -eq 1) { $hdr = $r.Cells } }
    if (-not $hdr) { throw "no header row on the $ReplaceTab tab" }
    $col = @{}
    foreach ($k in $hdr.Keys) {
        $h = ("" + $hdr[$k]).Trim().ToLower()
        foreach ($n in $RepHdr.Keys) { if (-not $col.ContainsKey($n) -and $h -match $RepHdr[$n]) { $col[$n] = $k } }
    }
    foreach ($n in 'Date', 'Name', 'Serial') { if (-not $col.ContainsKey($n)) { throw "couldn't find the '$n' column on the $ReplaceTab tab" } }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        if ($r.Row -le 1) { continue }
        $c = $r.Cells
        $nm = ("" + $c[$col.Name]).Trim(); $key = ("" + $c[$col.Serial]).Trim()
        if (-not $nm) { continue }
        $parts = @($nm -split '\s+'); $first = $parts[0]; $last = if ($parts.Count -gt 1) { $parts[-1] } else { '' }
        $match = $hires | Where-Object { (Letters $_.First) -eq (Letters $first) -and (Letters $_.Last) -eq (Letters $last) } | Select-Object -Last 1
        $email = if ($col.Email) { ("" + $c[$col.Email]).Trim() } else { '' }
        if ($email -notmatch '@') { $email = if ($match) { $match.Email } else { "$(Clean $first).$(Clean $last)$EmailDomain" } }
        $loc = if ($col.Location) { ("" + $c[$col.Location]).Trim() } else { '' }
        if (-not $loc -and $match) { $loc = $match.Loc }
        $want = ("" + $(if ($col.Device) { $c[$col.Device] } else { '' })).Trim()
        $type = if ($want -match '(?i)laptop|computer|pc') { 'Laptop' } elseif ($want -match '(?i)tablet|tab') { 'Tablet' } elseif ($want -match '(?i)phone|cell') { 'Phone' } elseif (Is-Imei $key) { '' } else { 'Laptop' }
        $devs = @()
        foreach ($k in @($key -split '[,;/\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
            $d = Parse-DeviceCell $k
            if (-not $d) { continue }
            $t2 = if ($type) { $type } elseif (Is-Imei $d.Key) { '' } else { 'Laptop' }
            if ($d.Brand -or $d.Model) { if (-not (Is-Imei $d.Key)) { $t2 = 'Laptop' } }
            $devs += [pscustomobject]@{ Key = $d.Key; Type = $t2; From = $col.Serial; Model = $d.Model; Brand = $d.Brand }
        }
        $list.Add([pscustomobject]@{ Row = $r.Row; First = $first; Last = $last; Name = $nm; Email = $email; Loc = $loc; Want = $want
                                     Date = (To-Date $c[$col.Date]); Devices = $devs })
    }
    return $list
}

# ---- what would change ----
function New-Plan($p, $d, $context) {
    return [pscustomobject]@{ Person = $p.Name; Email = $p.Email; Type = $d.Type; Key = $d.Key; Row = $null; Action = ''
                              OldStatus = ''; NewStatus = ''; OldName = ''; NewName = ''; OldComm = ''; NewComm = ''; Note = ''; Result = ''
                              Context = $context; Custody = 'Check-out'; From = ''; To = $p.Email; Sheet = '' }
}
function Plan-Assign($t, $p, $context, $plans) {
    $out = @()
    foreach ($d in $p.Devices) {
        $pl = New-Plan $p $d $context
        $row = Get-Row $t $d.Key
        if ($row) { $pl.Row = $row.Row; $pl.OldStatus = $row.Status; $pl.OldName = $row.Name; $pl.OldComm = $row.Comm; if (-not $pl.Type) { $pl.Type = $row.Type }; $pl.From = $(if ($row.Name) { $row.Name } else { $row.Status }) }
        if (-not $pl.Type) { $pl.Type = 'Phone' }
        $laptop = ($pl.Type -match '(?i)laptop|desktop')
        if ($row) { $pl.Key = $row.Imei } else { $pl.Key = Full-Imei $d.Key }
        if ((TrackKey $pl.Key) -ne (TrackKey $d.Key)) { $pl.Sheet = $d.Key }
        if (-not $row) { $pl.Action = 'ask-add'; $pl.Note = 'not on the tracker' }
        elseif ($row.Status -match $NeverTouch -or $row.Status -match $LitHoldRx) { $pl.Action = 'leave'; $pl.Note = "status is '$($row.Status)' - not touched" }
        elseif ($row.Status -eq $InUseStatus -and (Is-Theirs $row.Name $p $laptop)) { $pl.Action = 'done'; $pl.Note = "already theirs ($($row.Name))" }
        elseif ($row.Status -eq $InUseStatus) { $pl.Action = 'ask'; $pl.Note = "In Use as $(if ($row.Name) { $row.Name } else { '(no name)' })" }
        elseif ($row.Status -eq $UnusedStatus -or -not $row.Status) { $pl.Action = 'assign' }
        else { $pl.Action = 'leave'; $pl.Note = "status is '$($row.Status)' - not changed (receive it first if it's being reissued)" }
        if ($pl.Action -in 'assign', 'ask', 'ask-add') {
            $pl.NewStatus = $InUseStatus
            if ($laptop) { $pl.NewName = Laptop-Name $p }
            elseif ($row -and (Is-Theirs $row.Name $p $false)) { $pl.NewName = $row.Name }
            else { $base = "$(Clean $p.First).$(Clean $p.Last)"; $pl.NewName = "$($base)_Android_$(Next-Number $t $base (@($plans) + @($out)))" }
            $stamp = "Assigned to $($p.Email) $(Get-Date -Format 'MM/dd/yyyy') ($context)"
            if (-not $row -and $d.PSObject.Properties['Model'] -and ($d.Model -or $d.Brand)) { $stamp = "$(@($d.Brand, $d.Model | Where-Object { $_ }) -join ' ') | $stamp" }
            $pl.NewComm = if ($pl.OldComm) { "$($pl.OldComm) | $stamp" } else { $stamp }
        }
        $out += $pl
    }
    return $out
}
function Resolve-Asks($plans) {
    foreach ($pl in $plans) {
        if ($pl.Action -eq 'ask') {
            $ok = Ask "  $($pl.Person): $($pl.Type) $($pl.Key) (row $($pl.Row)) - $($pl.Note). Assign it to $($pl.Person) anyway?"
            $pl.Action = if ($ok) { 'assign' } else { 'leave' }
            if (-not $ok) { $pl.Note = "$($pl.Note) - you said No" }
        } elseif ($pl.Action -eq 'ask-add') {
            $ok = Ask "  $($pl.Person): $($pl.Key) isn't on the tracker. Add it as a $($pl.Type), In Use?"
            $pl.Action = if ($ok) { 'add' } else { 'leave' }
            if (-not $ok) { $pl.Note = 'not on the tracker - you said No' }
        }
    }
}
function Show-Plans($plans) {
    $n = 0
    Write-Host ''
    foreach ($pl in $plans | Where-Object { $_.Action -in 'assign', 'add', 'receive' }) {
        $n++; $pl | Add-Member -NotePropertyName Num -NotePropertyValue $n -Force
        $what = if ($pl.Action -eq 'add') { 'NEW ROW' } else { "row $($pl.Row)" }
        Write-Host ("  {0,2}  {1,-24} {2,-7} {3,-17} {4}" -f $n, $pl.Person, $pl.Type, $pl.Key, $what) -ForegroundColor White
        if ($pl.PSObject.Properties['Sheet'] -and $pl.Sheet) { Write-Host ("        (the sheet has {0} - 14 digits; the full IMEI is {1})" -f $pl.Sheet, $pl.Key) -ForegroundColor DarkCyan }
        if ($pl.OldStatus -ne $pl.NewStatus) { Write-Host ("        Status       {0,-24} -> {1}" -f $(if ($pl.OldStatus) { $pl.OldStatus } else { '(blank)' }), $pl.NewStatus) -ForegroundColor Gray }
        if ($pl.OldName -ne $pl.NewName) { Write-Host ("        Device Name  {0,-24} -> {1}" -f $(if ($pl.OldName) { $pl.OldName } else { '(blank)' }), $(if ($pl.NewName) { $pl.NewName } else { '(cleared)' })) -ForegroundColor Gray }
    }
    $other = @($plans | Where-Object { $_.Action -notin 'assign', 'add', 'receive' })
    if ($other) {
        Write-Host "`n  Not changing:" -ForegroundColor DarkGray
        foreach ($pl in $other) { Write-Host ("      {0,-24} {1,-7} {2,-17} {3}" -f $pl.Person, $pl.Type, $pl.Key, $pl.Note) -ForegroundColor DarkGray }
    }
    return $n
}
function Confirm-Plans($plans) {
    while ($true) {
        $n = Show-Plans $plans
        if (-not $n) { Write-Host "`n  Nothing to change." -ForegroundColor Yellow; return $false }
        if ($TestOnly) { Write-Host "`n  TEST ONLY - nothing was changed." -ForegroundColor Yellow; return $false }
        $a = (Read-Host "`n  [Y] write these to the tracker   [E #] edit a line   [N] cancel").Trim()
        if ($a -match '^(?i)y') { return $true }
        if ($a -match '^(?i)n' -or -not $a) { Write-Host '  Cancelled - nothing changed.' -ForegroundColor Yellow; return $false }
        if ($a -match '^(?i)e\s*(\d+)$') {
            $pl = $plans | Where-Object { $_.PSObject.Properties['Num'] -and $_.Num -eq [int]$Matches[1] -and $_.Action -in 'assign', 'add', 'receive' } | Select-Object -First 1
            if (-not $pl) { Write-Host '  No line with that number.' -ForegroundColor Yellow; continue }
            $v = (Read-Host "    Device Name [$($pl.NewName)] (- to clear)").Trim(); if ($v -eq '-') { $pl.NewName = '' } elseif ($v) { $pl.NewName = $v }
            $v = (Read-Host "    Status [$($pl.NewStatus)]").Trim(); if ($v) { $pl.NewStatus = $v }
            $v = (Read-Host "    Skip this line? [y/N]").Trim(); if ($v -match '^(?i)y') { $pl.Action = 'leave'; $pl.Note = 'you skipped it' }
        }
    }
}

# ---- write ----
function Patch-Cell([string]$su, [string]$addr, [string]$val, [hashtable]$hd, [switch]$Text) {
    $nf = if ($Text) { '"numberFormat":[["@"]],' } else { '' }
    Invoke-MgGraphRequest -Method PATCH -Uri "$su/range(address='$addr')" -Headers $hd -Body ('{' + $nf + '"values":[[' + ($val | ConvertTo-Json) + ']]}') | Out-Null
}
function Write-Plans($plans) {
    $todo = @($plans | Where-Object { $_.Action -in 'assign', 'add', 'receive' })
    if (-not $todo) { return }
    $it = Get-TrackerItem
    $base = "$G/drives/$($it.Drive)/items/$($it.Id)/workbook"
    try { $sid = (Invoke-MgGraphRequest -Method POST -Uri "$base/createSession" -Body '{"persistChanges":true}').id }
    catch { foreach ($pl in $todo) { $pl.Result = "FAILED - couldn't open the tracker online ($(FirstLine $_))" }; return }
    $hd = @{ 'workbook-session-id' = $sid }
    try {
        $t = Read-Tracker $hd          # fresh copy - in case someone changed it while you were deciding
        $next = $t.LastRow + 1
        foreach ($pl in $todo) {
            try {
                if ($pl.Action -eq 'add') {
                    if (Get-Row $t $pl.Key) { $pl.Result = 'Skipped - someone added it while you were deciding'; continue }
                    $rn = $next; $next++
                    Patch-Cell $t.Su "$($t.Col.Imei)$rn" $pl.Key $hd -Text
                    Patch-Cell $t.Su "$($t.Col.Type)$rn" $pl.Type $hd
                    Patch-Cell $t.Su "$($t.Col.Status)$rn" $pl.NewStatus $hd
                    if ($pl.NewName) { Patch-Cell $t.Su "$($t.Col.Name)$rn" $pl.NewName $hd }
                    Patch-Cell $t.Su "$($t.Col.Comm)$rn" $pl.NewComm $hd
                    $pl.Row = $rn; $pl.Result = "Added (row $rn)"; continue
                }
                $row = Get-Row $t $pl.Key
                if (-not $row) { $pl.Result = 'Skipped - not on the tracker any more'; continue }
                if ($row.Status -ne $pl.OldStatus -or $row.Name -ne $pl.OldName) { $pl.Result = "Skipped - changed while you were deciding (now $($row.Status) / $($row.Name))"; continue }
                $rn = $row.Row
                if ($pl.NewStatus -ne $row.Status) { Patch-Cell $t.Su "$($t.Col.Status)$rn" $pl.NewStatus $hd }
                if ($pl.NewName -ne $row.Name) { Patch-Cell $t.Su "$($t.Col.Name)$rn" $pl.NewName $hd }
                if ($pl.NewComm -and $pl.NewComm -ne $row.Comm) { Patch-Cell $t.Su "$($t.Col.Comm)$rn" $pl.NewComm $hd }
                $pl.Row = $rn; $pl.Result = "Done (row $rn)"
            } catch { $pl.Result = "FAILED - $(FirstLine $_)" }
        }
        if ($CustodyTab) { try { Write-Custody $t $todo $hd } catch { Write-Host "  Custody Log not updated: $(FirstLine $_)" -ForegroundColor Yellow } }
    } catch {
        foreach ($pl in $todo | Where-Object { -not $_.Result }) { $pl.Result = "FAILED - $(FirstLine $_)" }
    } finally {
        try { Invoke-MgGraphRequest -Method POST -Uri "$base/closeSession" -Headers $hd | Out-Null } catch {}
    }
}
function Write-Custody($t, $todo, [hashtable]$hd) {
    $ws = @(GetAll "$($t.Base)/worksheets") | Where-Object { (Letters $_.name) -eq (Letters $CustodyTab) } | Select-Object -First 1
    if (-not $ws) { return }
    $su = "$($t.Base)/worksheets/$([uri]::EscapeDataString($ws.id))"
    $ur = Invoke-MgGraphRequest -Method GET -Uri "$su/range(address='A1:A5000')?`$select=values" -Headers $hd
    $vals = @($ur.values); $last = 1
    for ($i = 0; $i -lt $vals.Count; $i++) { if ((CellText @($vals[$i])[0])) { $last = $i + 1 } }
    $n = $last + 1
    foreach ($pl in $todo | Where-Object { $_.Result -match '^(Done|Added)' }) {
        $line = @((Get-Date -Format 'yyyy-MM-dd HH:mm'), $pl.Key, $pl.Custody, $pl.From, $pl.To, $script:runBy, "$($pl.Context) - $(if ($pl.NewName) { $pl.NewName } else { $pl.OldName })")
        $j = ($line | ForEach-Object { ("" + $_) | ConvertTo-Json }) -join ','
        Invoke-MgGraphRequest -Method PATCH -Uri "$su/range(address='A$($n):G$($n)')" -Headers $hd -Body ('{"numberFormat":[["@","@","@","@","@","@","@"]],"values":[[' + $j + ']]}') | Out-Null
        $n++
    }
}

# ---- results: screen, CSV, email ----
function Finish-Run([string]$mode, [string]$title, $plans) {
    Write-Host ''
    foreach ($pl in $plans | Where-Object { $_.Result }) {
        $c = if ($pl.Result -match '^(Done|Added)') { 'Green' } elseif ($pl.Result -match '^FAILED') { 'Red' } else { 'Yellow' }
        Write-Host ("  {0,-24} {1,-7} {2,-17} {3}" -f $pl.Person, $pl.Type, $pl.Key, $pl.Result) -ForegroundColor $c
    }
    $ok = @($plans | Where-Object { $_.Result -match '^(Done|Added)' }).Count
    Write-Host "`n  $ok device(s) updated on the tracker." -ForegroundColor Cyan
    # CSV log
    $rows = @($plans | ForEach-Object { [pscustomobject]@{ Date = (Get-Date -Format 'MM/dd/yyyy h:mm tt'); RunBy = $script:runBy; Mode = $mode; Context = $_.Context
        Person = $_.Person; Email = $_.Email; Type = $_.Type; ImeiSerial = $_.Key; Row = $_.Row; OldStatus = $_.OldStatus; NewStatus = $(if ($_.Result -match '^(Done|Added)') { $_.NewStatus } else { '' })
        OldName = $_.OldName; NewName = $(if ($_.Result -match '^(Done|Added)') { $_.NewName } else { '' }); Result = $(if ($_.Result) { $_.Result } else { $_.Note }); SheetImei = $(if ($_.PSObject.Properties['Sheet']) { $_.Sheet } else { '' }) } })
    $who = (($script:runBy -split '@')[0] -split '\.' | ForEach-Object { if ($_) { $_.Substring(0, 1).ToUpper() } }) -join ''
    $file = "Device Sync $(Get-Date -Format 'yyyy-MM-dd HHmm') $mode $who.csv"
    foreach ($dir in $LogFolder, $LogFallback) {
        try {
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir -ErrorAction Stop | Out-Null }
            $rows | Export-Csv -LiteralPath (Join-Path $dir $file) -NoTypeInformation -ErrorAction Stop
            Write-Host "  Log: $(Join-Path $dir $file)" -ForegroundColor DarkGray; break
        } catch { Write-Host "  Couldn't save the log in $dir ($(FirstLine $_))" -ForegroundColor Yellow }
    }
    Send-Summary $mode $title $plans
}
function Send-Summary([string]$mode, [string]$title, $plans) {
    $to = @($NotifyEmail | Where-Object { $_ -and ($EmailRunnerToo -or $_.Trim() -ine $script:runBy) } | ForEach-Object { $_.Trim() })
    if (-not $to) { return }
    if ($TestOnly -and -not $NotifyOnTestRuns) { return }
    $tr = {
        param($pl)
        $chg = @()
        if ($pl.Result -match '^(Done|Added)') {
            if ($pl.OldStatus -ne $pl.NewStatus) { $chg += "Status: $(if ($pl.OldStatus) { $pl.OldStatus } else { '(blank)' }) &rarr; $(Html $pl.NewStatus)" }
            if ($pl.OldName -ne $pl.NewName) { $chg += "Name: $(if ($pl.OldName) { Html $pl.OldName } else { '(blank)' }) &rarr; $(if ($pl.NewName) { Html $pl.NewName } else { '(cleared)' })" }
        }
        $res = if ($pl.Result) { $pl.Result } else { $pl.Note }
        if ($pl.PSObject.Properties['Sheet'] -and $pl.Sheet) { $res = "$res (sheet had 14 digits: $($pl.Sheet))" }
        "<tr><td>$(Html $pl.Person)</td><td>$(Html $pl.Type)</td><td>$(Html $pl.Key)</td><td>$($chg -join '<br>')</td><td>$(Html $res)</td></tr>"
    }
    $tbl = '<table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Segoe UI,Arial;font-size:13px">' +
           '<tr><th align="left">Person</th><th align="left">Device</th><th align="left">IMEI / Serial</th><th align="left">Change</th><th align="left">Result</th></tr>' +
           (($plans | ForEach-Object { & $tr $_ }) -join '') + '</table>'
    $ok = @($plans | Where-Object { $_.Result -match '^(Done|Added)' }).Count
    $people = @($plans | Select-Object -ExpandProperty Person -Unique) -join ', '
    $html = "<p><b>$(Html $script:runBy)</b> ran the device sync script$(if ($TestOnly) { ' (TEST - nothing changed)' }) on $(Html $env:COMPUTERNAME) at $(Get-Date -Format 'MM/dd/yyyy h:mm tt') (script version $ScriptVersion).</p>" +
            "<p><b>$(Html $title)</b><br>$ok device(s) updated on the Asset Tracker.<br><b>People:</b> $(Html $people)</p>" + $tbl + (Checklist-Html $script:checklist)
    $msg = @{ message = @{ subject = "$title - run by $($script:runBy)$(if ($TestOnly) { ' (TEST)' })"; body = @{ contentType = 'HTML'; content = $html }
                           toRecipients = @($to | ForEach-Object { @{ emailAddress = @{ address = $_ } } }) }; saveToSentItems = $true } | ConvertTo-Json -Depth 6
    try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/sendMail" -Body $msg | Out-Null; Write-Host "  Summary emailed to $($to -join ', ')" -ForegroundColor DarkGray }
    catch { Write-Host "  Couldn't email the summary ($(FirstLine $_))" -ForegroundColor Yellow }
}

# ---- pick people ----
function Pick($ready) {
    if (-not $ready) { return @() }
    $a = (Read-Host "`n  [all] everyone   [1,3] pick numbers   [name] search   [Enter] back").Trim()
    if (-not $a) { return @() }
    if ($a -match '^(?i)all$') { return $ready }
    if ($a -match '^[\d,\s\-]+$') {
        $nums = @()
        foreach ($part in ($a -split ',')) {
            $part = $part.Trim()
            if ($part -match '^(\d+)\s*-\s*(\d+)$') { $nums += [int]$Matches[1]..[int]$Matches[2] } elseif ($part -match '^\d+$') { $nums += [int]$part }
        }
        return @($nums | Where-Object { $_ -ge 1 -and $_ -le $ready.Count } | ForEach-Object { $ready[$_ - 1] })
    }
    return @($ready | Where-Object { $_.Name -like "*$a*" })
}

# ================= the three jobs =================
function Do-Onboarding {
    Write-Host '  Reading the New Hire IT SS and the tracker...' -ForegroundColor DarkGray
    $hires = Get-NewHires
    $t = Read-Tracker @{}
    $today = (Get-Date).Date
    $dates = @($hires | Where-Object { $_.Start -and $_.Start -ge $today.AddDays(-14) } | Group-Object { $_.Start } | Sort-Object { [DateTime]$_.Name })
    if ($dates) {
        Write-Host "`n  Start dates:" -ForegroundColor Cyan
        foreach ($grp in $dates) {
            $d = [DateTime]$grp.Name
            $rdy = @($grp.Group | Where-Object { $_.Ready -match [regex]::Escape($ReadyText) -and $_.Tracking }).Count
            Write-Host ("    {0,-12} {1,3} people, {2,3} ready" -f $d.ToString('ddd M/d'), $grp.Count, $rdy)
        }
    }
    $def = @($dates | ForEach-Object { [DateTime]$_.Name } | Where-Object { $_ -ge $today }) | Select-Object -First 1
    if (-not $def) { $def = $today }
    $day = Read-Date '  Start date' $def
    $group = @($hires | Where-Object { $_.Start -eq $day })
    if (-not $group) { Write-Host "  No one starts on $($day.ToString('M/d/yyyy'))." -ForegroundColor Yellow; return }
    $context = "Onboarding $($day.ToString('M/d/yyyy'))"
    $ready = @(); $plansBy = @{}
    Write-Host "`n  $($day.ToString('dddd M/d/yyyy')):" -ForegroundColor Cyan
    foreach ($p in $group) {
        $why = @()
        if ($p.Ready -notmatch [regex]::Escape($ReadyText)) { $why += $(if ($p.Ready) { "column B is '$($p.Ready)'" } else { 'not marked Starting on time' }) }
        if (-not $p.Tracking) { $why += 'no tracking number yet' }
        if (-not $p.Devices) { $why += 'no IMEI / serial' }
        $pls = @()
        if (-not $why) {
            $pls = @(Plan-Assign $t $p $context @())
            if (-not @($pls | Where-Object { $_.Action -in 'assign', 'ask', 'ask-add' })) { $why += 'nothing to change - ' + (($pls | ForEach-Object { "$($_.Type) $($_.Note)" }) -join '; ') }
        }
        if ($why) { Write-Host ("        {0,-26} {1,-18} {2}" -f $p.Name, $p.Title, ($why -join ', ')) -ForegroundColor DarkGray; continue }
        $ready += $p; $plansBy[$p.Row] = $pls
        $devTxt = ($p.Devices | ForEach-Object { "$($_.Type) $($_.Key)" }) -join '  '
        Write-Host ("    {0,2}  {1,-26} {2,-5} {3,-18} {4}" -f $ready.Count, $p.Name, $p.Loc, $p.Title, $devTxt)
    }
    if (-not $ready) { Write-Host "`n  Nobody on that date is ready (Starting on time + tracking number) and not done yet." -ForegroundColor Yellow; return }
    $picked = @(Pick $ready)
    if (-not $picked) { return }
    $plans = @()
    foreach ($p in $picked) { $plans += @(Plan-Assign $t $p $context $plans) }
    Resolve-Asks $plans
    if (Confirm-Plans $plans) { Write-Plans $plans; Finish-Run 'Onboarding' "Onboarding: $($day.ToString('M/d/yyyy')) starts" $plans }
}
function Do-Replacements {
    Write-Host '  Reading the New Hire IT SS and the tracker...' -ForegroundColor DarkGray
    $hires = Get-NewHires
    $reps = Get-Replacements $hires
    $t = Read-Tracker @{}
    $day = Read-Date '  Replacement date' (Get-Date).Date
    $group = @($reps | Where-Object { $_.Date -eq $day })
    if (-not $group) { Write-Host "  No replacement rows dated $($day.ToString('M/d/yyyy'))." -ForegroundColor Yellow; return }
    $context = "Replacement $($day.ToString('M/d/yyyy'))"
    $ready = @()
    Write-Host "`n  Replacements $($day.ToString('M/d/yyyy')):" -ForegroundColor Cyan
    foreach ($p in $group) {
        if (-not $p.Devices) { Write-Host ("        {0,-26} {1,-14} no IMEI / serial yet" -f $p.Name, $p.Want) -ForegroundColor DarkGray; continue }
        $pls = @(Plan-Assign $t $p $context @())
        if (-not @($pls | Where-Object { $_.Action -in 'assign', 'ask', 'ask-add' })) { Write-Host ("        {0,-26} {1,-14} nothing to change - {2}" -f $p.Name, $p.Want, (($pls | ForEach-Object { $_.Note }) -join '; ')) -ForegroundColor DarkGray; continue }
        $ready += $p
        Write-Host ("    {0,2}  {1,-26} {2,-14} {3}" -f $ready.Count, $p.Name, $p.Want, (($p.Devices | ForEach-Object { $_.Key }) -join '  '))
    }
    if (-not $ready) { Write-Host "`n  Nothing left to do for that date." -ForegroundColor Yellow; return }
    $picked = @(Pick $ready)
    if (-not $picked) { return }
    $plans = @()
    foreach ($p in $picked) {
        if (-not $p.Loc -and @($p.Devices | Where-Object { $_.Type -eq 'Laptop' })) { $p.Loc = (Read-Host "  Branch code for $($p.Name)'s laptop name (e.g. MET)").Trim() }
        $plans += @(Plan-Assign $t $p $context $plans)
    }
    Resolve-Asks $plans
    if (Confirm-Plans $plans) { Write-Plans $plans; Finish-Run 'Replacement' "Replacement devices: $($day.ToString('M/d/yyyy'))" $plans }
}
function Do-Receive {
    Write-Host '  Reading the tracker...' -ForegroundColor DarkGray
    $t = Read-Tracker @{}
    $context = "Received $(Get-Date -Format 'M/d/yyyy')"
    $plans = @()
    Write-Host "`n  Scan or type each IMEI / serial.  [Enter] on a blank line = done (review + save)   [Q] = cancel, nothing saved" -ForegroundColor Cyan
    while ($true) {
        $k = (Read-Host '  Scan').Trim()
        if (-not $k -or $k -match '^(?i)(done|d|finish)$') { break }
        if ($k -match '^(?i)(q|quit|exit|cancel)$') { Write-Host '  Cancelled - nothing changed.' -ForegroundColor Yellow; return }
        if ($plans | Where-Object { (TrackKey $_.Key) -eq (TrackKey $k) }) { Write-Host '    already scanned' -ForegroundColor DarkGray; continue }
        $row = Get-Row $t $k
        if (-not $row) { Write-Host '    not found on the tracker' -ForegroundColor Red; continue }
        Write-Host ("    {0} row {1}   {2}   {3}" -f $row.Type, $row.Row, $row.Status, $(if ($row.Name) { $row.Name } else { '(no name)' })) -ForegroundColor Gray
        $pl = [pscustomobject]@{ Person = $(if ($row.Name) { $row.Name } else { '(no name)' }); Email = ''; Type = $row.Type; Key = $row.Imei; Row = $row.Row; Action = 'receive'
                                 OldStatus = $row.Status; NewStatus = $UnusedStatus; OldName = $row.Name; NewName = ''; OldComm = $row.Comm; NewComm = ''; Note = ''; Result = ''
                                 Context = $context; Custody = 'Check-in'; From = $(if ($row.Name) { $row.Name } else { $row.Status }); To = 'IT' }
        if ($row.Status -eq $UnusedStatus) { Write-Host '    already In Office - Unused - nothing to do' -ForegroundColor DarkGray; continue }
        if ($row.Status -match $NeverTouch) { Write-Host "    status is '$($row.Status)' - left alone" -ForegroundColor Yellow; continue }
        if ($row.Status -match $LitHoldInOfficeRx) { Write-Host "    already '$($row.Status)' - nothing to do (keep it in the closet, enrolled)" -ForegroundColor DarkGray; continue }
        if ($row.Status -match $LitHoldRx) {
            Write-Host ''
            Write-Host '    *********************************************************************' -ForegroundColor Red
            Write-Host "    *  LIT HOLD DEVICE - $($row.Name)" -ForegroundColor Red
            Write-Host '    *  Do NOT unenroll, wipe or reissue. Keep it in the closet, enrolled.' -ForegroundColor Red
            Write-Host "    *  It goes to '$LitHoldInOffice' and keeps its name. The team is emailed." -ForegroundColor Red
            Write-Host '    *********************************************************************' -ForegroundColor Red
            [void](Read-Host '    Press Enter to confirm you have seen this')
            $pl.NewStatus = $LitHoldInOffice; $pl.NewName = $row.Name; $pl.Custody = 'Check-in (Lit Hold)'
        }
        elseif ($row.Status -notmatch $NoAskReceive) {
            $q = if ($row.Status -eq $InUseStatus) { '    Still In Use by an active user. Receive it anyway?' } else { "    Status is '$($row.Status)'. Receive it anyway?" }
            if (-not (Ask $q)) { continue }
        }
        $stamp = "Received $(Get-Date -Format 'MM/dd/yyyy') from $(if ($row.Name) { $row.Name } else { $row.Status })$(if ($pl.NewStatus -eq $LitHoldInOffice) { ' - LIT HOLD, kept enrolled' })"
        $pl.NewComm = if ($row.Comm) { "$($row.Comm) | $stamp" } else { $stamp }
        $plans += $pl
        Write-Host "    -> $($pl.NewStatus)" -ForegroundColor Green
    }
    if (-not $plans) { return }
    if (Confirm-Plans $plans) {
        Write-Plans $plans
        Send-LitHoldAlert @($plans | Where-Object { $_.NewStatus -eq $LitHoldInOffice -and $_.Result -match '^(Done|Added)' })
        $script:checklist = Get-UnenrollChecklist @($plans | Where-Object { $_.Result -match '^(Done|Added)' })
        Show-Checklist $script:checklist 'TO DO FOR THE DEVICES YOU RECEIVED'
        Finish-Run 'Received' "Devices received: $(Get-Date -Format 'M/d/yyyy')" $plans
        $script:checklist = $null
    }
}

function Send-LitHoldAlert($lit) {
    if (-not $lit) { return }
    if ($TestOnly -and -not $NotifyOnTestRuns) { return }
    $to = @(@($LitHoldNotify) + $script:runBy | Where-Object { $_ } | ForEach-Object { $_.Trim() } | Select-Object -Unique)
    $rows = ($lit | ForEach-Object { "<tr><td>$(Html $_.OldName)</td><td>$(Html $_.Type)</td><td>$(Html $_.Key)</td><td>$(Html $_.OldStatus) &rarr; $(Html $_.NewStatus)</td><td>row $($_.Row)</td></tr>" }) -join ''
    $html = "<p style='color:#b00000'><b>LIT HOLD device(s) received</b></p>" +
            "<p>$(Html $script:runBy) received $($lit.Count) Lit Hold device(s) on $(Get-Date -Format 'MM/dd/yyyy h:mm tt'). They were set to <b>$(Html $LitHoldInOffice)</b>, kept their names, and are being kept in the closet <b>enrolled</b>.</p>" +
            "<p><b>Do not unenroll, wipe or reissue these devices.</b></p>" +
            '<table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Segoe UI,Arial;font-size:13px"><tr><th align="left">Device</th><th align="left">Type</th><th align="left">IMEI / Serial</th><th align="left">Status</th><th align="left">Tracker</th></tr>' + $rows + '</table>'
    $msg = @{ message = @{ subject = "LIT HOLD device received: $(($lit | ForEach-Object { $_.OldName }) -join ', ')"; importance = 'high'; body = @{ contentType = 'HTML'; content = $html }
                           toRecipients = @($to | ForEach-Object { @{ emailAddress = @{ address = $_ } } }) }; saveToSentItems = $true } | ConvertTo-Json -Depth 6
    try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/sendMail" -Body $msg | Out-Null; Write-Host "  LIT HOLD alert emailed to $($to -join ', ')" -ForegroundColor Red }
    catch { Write-Host "  Couldn't send the Lit Hold alert ($(FirstLine $_)) - tell the team yourself" -ForegroundColor Red }
}

# ---- Knox export (the Device List you download from Knox Manage) ----
function Read-KnoxExport {
    $files = @()
    foreach ($dir in $KnoxExportFolders) { if ($dir -and (Test-Path -LiteralPath $dir)) { $files += @(Get-ChildItem -LiteralPath $dir -Filter $KnoxExportPattern -File -ErrorAction SilentlyContinue) } }
    # newest full export - a search / filtered export (only a few rows) is skipped, or every other device would look "Not in Knox"
    $f = $null; $rows = $null
    foreach ($cand in ($files | Sort-Object LastWriteTime -Descending)) {
        $r0 = Read-Xlsx $cand.FullName ''
        if ($r0.Count -ge $KnoxMinRows) { $f = $cand; $rows = $r0; break }
        Write-Host "  Skipping $($cand.Name) - only $([math]::Max(0, $r0.Count - 1)) device(s), looks like a filtered / search export" -ForegroundColor Yellow
    }
    if (-not $f) { return $null }
    $hdr = $null; foreach ($r in $rows) { if ($r.Row -eq 1) { $hdr = $r.Cells } }
    $c = @{}
    foreach ($k in $hdr.Keys) {
        $h = ("" + $hdr[$k]).Trim()
        switch -Regex ($h) {
            '^(?i)status$' { $c.Status = $k }  '^(?i)last seen$' { $c.Seen = $k }  '^(?i)device name$' { $c.Name = $k }
            '^(?i)imei' { $c.Imei = $k }  '^(?i)serial number$' { $c.Serial = $k }  '^(?i)email$' { $c.Email = $k }
            '^(?i)last updated$' { $c.Updated = $k }  '^(?i)assigned group$' { $c.Group = $k }
        }
    }
    $rank = @{ 'Enrolled' = 0; 'Disconnected' = 1; 'Provisioning' = 2 }
    $idx = @{}
    foreach ($r in $rows) {
        if ($r.Row -le 1) { continue }
        $x = $r.Cells
        $rec = [pscustomobject]@{ Status = ("" + $x[$c.Status]).Trim(); Seen = ("" + $x[$c.Seen]).Trim(); Name = ("" + $x[$c.Name]).Trim()
                                  Email = ("" + $x[$c.Email]).Trim(); Updated = ("" + $x[$c.Updated]).Trim(); Group = ("" + $x[$c.Group]).Trim() }
        $keys = @(("" + $x[$c.Imei]) -split '[,;\s]+' | Where-Object { $_ } | ForEach-Object { TrackKey (Full-Imei $_) })
        if ($c.Serial -and $x[$c.Serial]) { $keys += TrackKey $x[$c.Serial] }
        foreach ($k in $keys) {
            $cur = $idx[$k]
            $rn = if ($rank.ContainsKey($rec.Status)) { $rank[$rec.Status] } else { 9 }
            $cn = if ($cur -and $rank.ContainsKey($cur.Status)) { $rank[$cur.Status] } else { 9 }
            if (-not $cur -or $rn -lt $cn) { $idx[$k] = $rec }
        }
    }
    return [pscustomobject]@{ File = $f.Name; Date = $f.LastWriteTime; Idx = $idx }
}
function Short-Name([string]$n) { if (-not $n) { return '(no name)' }; return ($n -replace '(?i)_(android_?)?\d+$', '') }
function Is-Enrolled($rec) { return ($rec -and $rec.Status -in 'Enrolled', 'Disconnected', 'Provisioning') }
function Get-UnenrollChecklist($plans) {
    # what still has to be done by hand in Knox / Intune for devices that came back
    $kx = $null
    try { $kx = Read-KnoxExport } catch { Write-Host "  Couldn't read the Knox export ($(FirstLine $_))" -ForegroundColor Yellow }
    $items = @()
    foreach ($pl in $plans) {
        $laptop = ($pl.Type -match '(?i)laptop|desktop')
        $lit = ($pl.NewStatus -eq $LitHoldInOffice)
        if ($lit) { $items += [pscustomobject]@{ Section = 'LIT HOLD'; Done = $false; Text = "Keep in the closet, ENROLLED: $(Short-Name $pl.OldName) - $($pl.Key)"; Detail = "Do not unenroll, wipe or reissue$(if ($laptop) { ' (Intune)' } else { ' (Knox)' })" }; continue }
        if ($laptop) {
            $items += [pscustomobject]@{ Section = 'INTUNE'; Done = $false; Text = "Retire / wipe in Intune: $(if ($pl.OldName) { $pl.OldName } else { '(no name)' }) - $($pl.Key)"; Detail = '' }
            continue
        }
        $rec = if ($kx) { $kx.Idx[(TrackKey (Full-Imei $pl.Key))] } else { $null }
        if ($lit) { $items += [pscustomobject]@{ Section = 'LIT HOLD'; Done = $false; Text = "Keep in the closet, ENROLLED - do not unenroll / wipe / reissue: $($pl.OldName) ($($pl.Key))" }; continue }
        if (-not $kx) { $items += [pscustomobject]@{ Section = 'KNOX'; Done = $false; Text = "Check Knox and unenroll: $(Short-Name $pl.OldName) - $($pl.Key)"; Detail = '' }; continue }
        if (Is-Enrolled $rec) { $items += [pscustomobject]@{ Section = 'KNOX'; Done = $false; Text = "Unenroll in Knox: $(Short-Name $rec.Name) - $($pl.Key)"; Detail = "Last seen $(if ($rec.Seen) { $rec.Seen } else { '?' })$(if ($rec.Status -ne 'Enrolled') { "  ($($rec.Status))" })" } }
        elseif ($rec) { $items += [pscustomobject]@{ Section = 'KNOX'; Done = $true; Text = "Already unenrolled in Knox: $(Short-Name $rec.Name) - $($pl.Key)"; Detail = '' } }
        else { $items += [pscustomobject]@{ Section = 'KNOX'; Done = $true; Text = "Not in Knox: $(Short-Name $pl.OldName) - $($pl.Key)"; Detail = '' } }
    }
    return [pscustomobject]@{ Source = $(if ($kx) { "Knox export $($kx.File) ($($kx.Date.ToString('M/d h:mm tt')))" } else { "no Knox export found in $($KnoxExportFolders -join ' or ')" }); Items = $items }
}
function Show-Checklist($cl, [string]$title) {
    if (-not $cl -or -not $cl.Items) { return }
    Write-Host "`n  ===== $title =====" -ForegroundColor Cyan
    Write-Host "  (Knox status from: $($cl.Source))" -ForegroundColor DarkGray
    $n = 0
    foreach ($sec in @($cl.Items | Select-Object -ExpandProperty Section -Unique)) {
        $n++
        $label = if ($sec -match '^[A-Z]\. ') { $sec } else { "$n. $sec" }
        Write-Host "`n  $label" -ForegroundColor White
        foreach ($it in $cl.Items | Where-Object { $_.Section -eq $sec }) {
            if ($it.Done) { Write-Host "     [x] $($it.Text)" -ForegroundColor DarkGray }
            else {
                Write-Host "     [ ] $($it.Text)" -ForegroundColor Yellow
                if ($it.PSObject.Properties['Detail'] -and $it.Detail) { Write-Host "         $($it.Detail)" -ForegroundColor Gray }
                Write-Host ''
            }
        }
    }
}
function Checklist-Html($cl) {
    if (-not $cl -or -not $cl.Items) { return '' }
    $h = "<p><b>CHECKLIST</b> <span style='color:#666'>(Knox status from: $(Html $cl.Source))</span></p>"
    $n = 0
    foreach ($sec in @($cl.Items | Select-Object -ExpandProperty Section -Unique)) {
        $n++
        $label = if ($sec -match '^[A-Z]\. ') { $sec } else { "$n. $sec" }
        $h += "<p><b>$(Html $label)</b><br>" + (($cl.Items | Where-Object { $_.Section -eq $sec } | ForEach-Object { "$(if ($_.Done) { '[x]' } else { '[ ]' }) $(Html $_.Text)" + $(if ($_.PSObject.Properties['Detail'] -and $_.Detail) { "<br>&nbsp;&nbsp;&nbsp;&nbsp;<span style='color:#666'>$(Html $_.Detail)</span>" } else { '' }) }) -join '<br>') + '</p>'
    }
    return $h
}
function Do-UnenrollList {
    # every device the tracker says is NOT out with someone, but Knox still has enrolled
    Write-Host '  Reading the tracker and the newest Knox export...' -ForegroundColor DarkGray
    $t = Read-Tracker @{}
    $kx = Read-KnoxExport
    if (-not $kx) { Write-Host "  No Knox export found. Export the Device List from Knox Manage (Devices > Export) into $($KnoxExportFolders[0]) and try again." -ForegroundColor Yellow; return }
    $age = ((Get-Date) - $kx.Date).TotalDays
    Write-Host "  Using $($kx.File) ($($kx.Date.ToString('M/d/yyyy h:mm tt')))$(if ($age -gt 2) { ' - over 2 days old, download a fresh one for the best list' })" -ForegroundColor $(if ($age -gt 2) { 'Yellow' } else { 'DarkGray' })
    $items = @(); $rows = @()
    for ($i = 1; $i -lt $t.Vals.Count; $i++) {
        $r = @($t.Vals[$i])
        $st = CellText $r[$t.Ci.Status]; $ty = CellText $r[$t.Ci.Type]; $key = CellText $r[$t.Ci.Imei]
        if (-not $key -or $st -eq $InUseStatus -or $st -match $LitHoldRx -or $ty -match '(?i)laptop|desktop') { continue }
        $rec = $kx.Idx[(TrackKey (Full-Imei $key))]
        if (-not (Is-Enrolled $rec)) { continue }
        $sec = switch -Regex ($st) {
            '^$|^In Office - Unused$'     { 'A. IN OFFICE - UNUSED - on the shelf: unenroll  (if it was sent out, run Onboarding / Replacement instead)'; break }
            '^Termed - With Manager$'     { 'B. TERMED - WITH MANAGER - unenroll once it is back / ready to reissue'; break }
            '^(Garbage/Retired|Lost)$'    { 'C. GARBAGE / RETIRED / LOST - unenroll'; break }
            '^Termed - Not Turned In$'    { 'D. TERMED - NOT TURNED IN - not back yet: keep enrolled so it can be locked / found, unenroll when it comes back'; break }
            default                       { "E. OTHER ($st) - check"; break }
        }
        $items += [pscustomobject]@{ Section = $sec; Done = $false; Text = "Unenroll in Knox: $(Short-Name $rec.Name) - $key"; Detail = "Last seen $(if ($rec.Seen) { $rec.Seen } else { '?' })$(if ($rec.Status -ne 'Enrolled') { "  ($($rec.Status))" })   |   $ty, tracker row $($t.FirstRow + $i)" }
        $rows += [pscustomobject]@{ Row = $t.FirstRow + $i; ImeiSerial = $key; Type = $ty; TrackerStatus = $st; TrackerName = CellText $r[$t.Ci.Name]
                                    KnoxStatus = $rec.Status; KnoxName = $rec.Name; KnoxEmail = $rec.Email; LastSeen = $rec.Seen; Group = $rec.Group }
    }
    if (-not $items) { Write-Host "`n  Nothing to unenroll - every enrolled device in Knox is In Use (or Lit Hold) on the tracker." -ForegroundColor Green; return }
    $cl = [pscustomobject]@{ Source = "Knox export $($kx.File)"; Items = ($items | Sort-Object Section, Text) }
    Show-Checklist $cl "STILL ENROLLED IN KNOX BUT NOT IN USE ON THE TRACKER ($($items.Count))"
    Write-Host ''
    foreach ($grp in $items | Group-Object Section | Sort-Object Name) { Write-Host ("  {0,4}  {1}" -f $grp.Count, ($grp.Name -creplace ' - [a-z].*$', '')) -ForegroundColor Cyan }
    Write-Host "`n  Lit Hold devices and anything In Use are left off this list. Laptops / Intune aren't checked here." -ForegroundColor DarkGray
    $file = Join-Path $(if (Test-Path -LiteralPath $LogFolder) { $LogFolder } else { $env:TEMP }) "Unenroll List $(Get-Date -Format 'yyyy-MM-dd HHmm').csv"
    try { $rows | Export-Csv -LiteralPath $file -NoTypeInformation; Write-Host "  Saved: $file" -ForegroundColor DarkGray } catch {}
    if (Ask "`n  Email this list?") {
        $to = @($NotifyEmail + $script:runBy | Where-Object { $_ } | Select-Object -Unique)
        $html = "<p><b>Devices to unenroll in Knox</b> - $($items.Count) device(s), from $(Html $kx.File). Run by $(Html $script:runBy).</p>" + (Checklist-Html $cl)
        $msg = @{ message = @{ subject = "Devices to unenroll in Knox ($($items.Count)) - $(Get-Date -Format 'M/d/yyyy')"; body = @{ contentType = 'HTML'; content = $html }
                               toRecipients = @($to | ForEach-Object { @{ emailAddress = @{ address = $_ } } }) }; saveToSentItems = $true } | ConvertTo-Json -Depth 6
        try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/sendMail" -Body $msg | Out-Null; Write-Host "  Emailed to $($to -join ', ')" -ForegroundColor DarkGray }
        catch { Write-Host "  Couldn't email it ($(FirstLine $_))" -ForegroundColor Yellow }
    }
}

# ================= main =================
$LocalModules = Join-Path $env:LOCALAPPDATA 'PSModules'
if ((Test-Path -LiteralPath $LocalModules) -and ($env:PSModulePath -notlike "*$LocalModules*")) { $env:PSModulePath = "$LocalModules;$env:PSModulePath" }
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Host 'First run: installing ExchangeOnlineManagement (one time, takes a minute)...' -ForegroundColor Cyan
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
    }
    try {
        $userMods = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'
        if (-not (Test-Path -LiteralPath $userMods)) { New-Item -ItemType Directory -Force -Path $userMods | Out-Null }
        Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    } catch {
        if (-not (Test-Path -LiteralPath $LocalModules)) { New-Item -ItemType Directory -Force -Path $LocalModules | Out-Null }
        Save-Module ExchangeOnlineManagement -Path $LocalModules -Repository PSGallery -ErrorAction Stop
        if ($env:PSModulePath -notlike "*$LocalModules*") { $env:PSModulePath = "$LocalModules;$env:PSModulePath" }
    }
}
Import-Module ExchangeOnlineManagement
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

Write-Host 'Signing in to Microsoft 365...' -ForegroundColor Cyan
$hint = $null; $exoUsed = $false
if (-not ('Microsoft.Identity.Client.PublicClientApplicationBuilder' -as [type]) -or -not ('Microsoft.Identity.Client.Broker.BrokerExtension' -as [type])) {
    # the sign-in library loads when Exchange connects - same order as the offboarding script
    $canNoWam = (Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')
    $exo = @{ ShowBanner = $false }
    if ($SwitchUser -and $canNoWam) { $exo.DisableWAM = $true }
    try { Connect-ExchangeOnline @exo -ErrorAction Stop }
    catch {
        if ($exo.DisableWAM -or -not $canNoWam) { throw }
        $exo.DisableWAM = $true
        Connect-ExchangeOnline @exo -ErrorAction Stop
    }
    $hint = (Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName; $exoUsed = $true
}
$script:runBy = Connect-Graph $hint -Browser:([bool]$SwitchUser)
Write-Host "Signed in as $($script:runBy)   (device sync script version $ScriptVersion)" -ForegroundColor DarkGray
try { $null = Get-TrackerItem; Write-Host "  Asset Tracker online: $($script:trackerItem.Name)" -ForegroundColor DarkGray }
catch { Write-Host "  Can't find the Asset Tracker online ($(FirstLine $_))" -ForegroundColor Red; Read-Host 'Press Enter to close'; return }
if ($script:trackerItem.Name -notmatch '(?i)\.xlsx$') { Write-Host "  The tracker has to be the .xlsx - found $($script:trackerItem.Name)" -ForegroundColor Red; Read-Host 'Press Enter to close'; return }
if ($TestOnly) { Write-Host 'TEST ONLY - nothing will be changed.' -ForegroundColor Yellow }

try {
    while ($true) {
        $m = (Read-Host "`n[O] Onboarding   [R] Replacement devices   [V] Receive devices   [U] Unenroll list   [Q] Quit").Trim()
        try {
            switch -Regex ($m) {
                '^(?i)o' { Do-Onboarding }
                '^(?i)r' { Do-Replacements }
                '^(?i)v' { Do-Receive }
                '^(?i)u' { Do-UnenrollList }
                '^(?i)q|^$' { return }
            }
        } catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Red }
    }
} finally {
    if ($exoUsed) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {} }
}
