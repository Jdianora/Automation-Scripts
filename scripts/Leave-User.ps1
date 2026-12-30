<#
  Leave-User.ps1 - puts a user on leave, or brings them back from leave.

  HOW TO RUN: double-click "Leave User.cmd" (or "Leave User - TEST.cmd" to only see what it WOULD do).

  [1] Put on leave
        - blocks sign-in and signs them out everywhere (password is NOT changed, so it still works when they're back)
        - asks whether to forward their email (default Y) - if so, new email goes to their manager (a copy stays in their mailbox)
        - asks whether their phone should be forwarded to the manager (default Y) - if not, says to suspend the line
        - shows what's left by hand: suspend in Okta, mark their software "On Leave", lock their devices in Knox,
          forward / suspend the phone line
        - saves a leave record so [2] can put everything back exactly as it was
  [2] Take off leave
        - unblocks sign-in
        - removes the forwarding (puts back whatever forwarding they had before, if any)
        - shows what's left by hand: unsuspend in Okta, mark their software Active, unlock their devices in Knox,
          unforward / unsuspend the phone line
  Every run: results on screen, a line in Leave Log.csv, and a summary email (same as the offboarding script).
  Nothing goes on the Termination Spreadsheet and the Asset Tracker isn't changed (devices stay In Use).

  Needs the same as the offboarding script: a Microsoft 365 admin account, the IT Team library synced, no Excel.
#>
param(
    [switch]$TestOnly,
    [switch]$SwitchUser          # sign in as a different Microsoft 365 account (browser account picker)
)
$ErrorActionPreference = 'Stop'
$ScriptVersion = '2026-12-30'
trap { Write-Host "`nERROR: $(($_.Exception.Message -split "`n")[0])" -ForegroundColor Red; Write-Host "  at line $($_.InvocationInfo.ScriptLineNumber)" -ForegroundColor DarkGray; Read-Host 'Press Enter to close'; break }

# ---------------- settings ----------------
$SyncRoot       = Join-Path $env:USERPROFILE 'Contoso Health'      # where the SharePoint libraries sync
$OffboardFolder = Join-Path $SyncRoot 'IT - Documents\05 - Onboarding, Offboarding and Replacement Devices'
$TrackerPath    = Join-Path $SyncRoot 'IT - Documents\02 - Assets & Devices\Asset_Tracker.xlsx'   # read only - to list their devices
$TrackerTab     = 'Master'
$RolesPath      = Join-Path $OffboardFolder 'Onboarding\New Hire IT What is needed.xlsm'           # read only - to list their software
$RolesTab       = 'New Hire'
# leave records (what was changed, so taking them off leave puts it all back) + Leave Log.csv
$LeaveFolder    = Join-Path $OffboardFolder 'Offboarding\Automations\Leave'
$LeaveFallback  = Join-Path $env:USERPROFILE 'Leave Records'
# who gets the summary email - add more addresses separated by commas
$NotifyEmail    = @('Alex.Admin@contoso.com')
$EmailRunnerToo = $true                 # $true = the person who ran it gets the summary too
$NotifyOnTestRuns = $false
$PhoneCarriers  = 'Verizon / T-Mobile'

$G = 'https://graph.microsoft.com/v1.0'
$GraphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$GraphScopes = [string[]]@('User.ReadWrite.All', 'Directory.AccessAsUser.All', 'GroupMember.ReadWrite.All', 'Group.Read.All',
    'Organization.Read.All', 'Calendars.ReadWrite.Shared', 'Files.ReadWrite.All', 'Sites.ReadWrite.All', 'Mail.Send',
    'Chat.ReadBasic', 'Chat.Read', 'ChatMember.Read', 'ChatMessage.Send' | ForEach-Object { "https://graph.microsoft.com/$_" })
$UserSelect = 'id,displayName,givenName,surname,userPrincipalName,mail,jobTitle,department,officeLocation,mobilePhone,businessPhones,accountEnabled'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$NsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:rows = @(); $script:changes = @()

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

function SafeName([string]$s) { ($s -replace '[^\w\s\.-]', '').Trim() }

function Html([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }

function FirstLine($e) { ((("" + $e.Exception.Message) -split "`n")[0]).Trim() }

function CellText($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) { if ($v -eq [math]::Floor($v)) { return ('{0:0}' -f $v) } else { return "$v" } }
    return ("" + $v).Trim()
}

function Ask([string]$q, [string]$default) {
    $a = Read-Host ($(if ($default) { "$q [$default]" } else { $q }))
    if ([string]::IsNullOrWhiteSpace($a)) { return $default } else { return $a.Trim() }
}

function Log([string]$step, [string]$result, [string]$detail) {
    $color = switch ($result) { 'Done' { 'Green' } 'Preview' { 'Cyan' } 'Skipped' { 'Yellow' } 'To do' { 'Yellow' } default { 'Red' } }
    Write-Host ("  {0,-22} {1,-8} {2}" -f $step, $result, $detail) -ForegroundColor $color
    $script:rows += [pscustomobject]@{ RunBy = $script:runBy; User = $script:cur; Step = $step; Result = $result; Detail = $detail; Time = (Get-Date -Format 'MM/dd/yyyy h:mm tt') }
}

function Run-Step([string]$stepName, [string]$previewText, [scriptblock]$action) {
    if ($TestOnly) { Log $stepName 'Preview' $previewText; return }
    try { $d = & $action; Log $stepName 'Done' (($d | Where-Object { $_ }) -join '; ') }
    catch { Log $stepName 'FAILED' (FirstLine $_) }
}

function Track([string]$system, [string]$item, [string]$field, $old, $new) {
    $script:changes += [pscustomobject]@{
        Date = (Get-Date -Format 'MM/dd/yyyy h:mm:ss tt'); RunBy = $script:runBy; User = $script:curName; Email = $script:cur
        System = $system; Item = $item; Field = $field; OldValue = ("" + $old); NewValue = ("" + $new)
    }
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

function Get-RowCell($rowEl, [string]$col, $ss) {
    foreach ($c in $rowEl.ChildNodes) { if ($c.LocalName -eq 'c' -and ($c.GetAttribute('r') -replace '\d', '') -eq $col) { return (Get-CellValue $c $ss) } }
    return ''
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

function Get-ReadablePath([string]$local) {
    # the synced file if it can be read; if it's locked (open in Excel on this PC, etc.) the online copy instead
    try { $fs = [IO.File]::Open($local, 'Open', 'Read', 'ReadWrite'); $fs.Dispose(); return @{ Path = $local; Temp = $false } }
    catch { return @{ Path = (Save-SpCopy (Get-SpItemForLocal $local) ([IO.Path]::GetExtension($local))); Temp = $true } }
}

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

function DeviceText($d) { "$($d.Type) $($d.Imei)" }

function Phone-Of($u) {
    if (-not $u) { return '' }
    $n = @(@($u.mobilePhone) + @($u.businessPhones) | Where-Object { $_ })
    if ($n) { return $n[0] } else { return '' }
}


# ================= leave =================
function Get-LeaveUser([string]$email) {
    $u = Find-User $email
    if (-not $u) { throw "no 365 user found for $email" }
    $first = $u.givenName; $last = $u.surname
    if (-not $first -or -not $last) { $bits = ("" + $u.displayName) -split '\s+'; $first = $bits[0]; $last = $bits[-1] }
    $mb = $null
    try { $mb = Get-EXOMailbox -Identity $u.userPrincipalName -Properties ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward, RecipientTypeDetails -ErrorAction Stop } catch {}
    $devs = @(Find-Devices $first $last | Where-Object { $_.Status -notmatch '(?i)garbage|retired|lost' })
    return [pscustomobject]@{
        Id = $u.id; Upn = $u.userPrincipalName; Mail = $(if ($u.mail) { $u.mail } else { $u.userPrincipalName })
        Name = $u.displayName; First = $first; Last = $last; Title = $u.jobTitle; Office = $u.officeLocation
        Enabled = [bool]$u.accountEnabled; Phone = (Phone-Of $u); Manager = (Get-Manager $u.id); Mailbox = $mb
        Devices = $devs; Software = (Get-Software $u.jobTitle); ToDo = @(); PhoneChoice = ''
    }
}
function Fwd-Text($mb) {
    if (-not $mb) { return 'no mailbox' }
    $f = @(@("" + $mb.ForwardingAddress), @("" + $mb.ForwardingSmtpAddress) | Where-Object { $_ })
    if (-not $f) { return 'none' }
    return (($f -join ', ') + $(if ($mb.DeliverToMailboxAndForward) { ' (copy kept)' } else { '' }))
}
function Show-User($p, $rec) {
    $mp = Phone-Of $p.Manager
    Write-Host ''
    Write-Host ("==== {0} ====" -f $p.Name) -ForegroundColor White
    Write-Host ("  Email:      {0}" -f $p.Upn)
    Write-Host ("  Sign-in:    {0}" -f $(if ($p.Enabled) { 'allowed' } else { 'BLOCKED' })) -ForegroundColor $(if ($p.Enabled) { 'Gray' } else { 'Yellow' })
    Write-Host ("  Title:      {0}   Office: {1}" -f $p.Title, $p.Office)
    Write-Host ("  Phone:      {0}" -f $(if ($p.Phone) { $p.Phone } else { 'none in 365' }))
    Write-Host ("  Manager:    {0}" -f $(if ($p.Manager) { "$($p.Manager.displayName) ($($p.Manager.mail))  phone: $(if ($mp) { $mp } else { 'none in 365' })" } else { 'none in 365' }))
    Write-Host ("  Forwarding: {0}" -f (Fwd-Text $p.Mailbox))
    Write-Host '  Devices on the Asset Tracker:'
    if ($p.Devices) { foreach ($d in $p.Devices) { Write-Host ("     {0,-7} {1,-17} {2,-34} {3}" -f $d.Type, $d.Imei, $d.Name, $d.Status) } }
    else { Write-Host '     none found under their name' -ForegroundColor Yellow }
    Write-Host ("  Software:   {0}" -f $(if ($p.Software) { "($($p.Software.Role)) " + ($p.Software.Items -join ', ') } else { "role '$($p.Title)' not found in the roles sheet" }))
    if ($rec) { Write-Host ("  ON LEAVE since {0} (by {1}){2}" -f $rec.StartedOn, $rec.StartedBy, $(if ($rec.ForwardedTo) { ", email forwarded to $($rec.ForwardedTo)" } else { '' })) -ForegroundColor Cyan }
}

# ---- leave records ----
function Rec-Path($p) { Join-Path $LeaveFolder ("{0}.json" -f (($p.Upn -replace '[^\w\.\-@]', '_').ToLower())) }
function Get-LeaveRecord($p) {
    $f = Rec-Path $p
    if (Test-Path -LiteralPath $f) { try { return (Get-Content -LiteralPath $f -Raw | ConvertFrom-Json) } catch {} }
    return $null
}
function Save-LeaveRecord($p, $rec) {
    if ($TestOnly) { return }
    $rec | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Rec-Path $p) -Encoding UTF8
}
function Close-LeaveRecord($p, $rec) {
    if ($TestOnly -or -not $rec) { return }
    $rec | Add-Member -NotePropertyName ReturnedOn -NotePropertyValue (Get-Date -Format 'MM/dd/yyyy h:mm tt') -Force
    $rec | Add-Member -NotePropertyName ReturnedBy -NotePropertyValue $script:runBy -Force
    $hist = Join-Path $LeaveFolder 'History'
    if (-not (Test-Path -LiteralPath $hist)) { New-Item -ItemType Directory -Force -Path $hist | Out-Null }
    $rec | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $hist ("{0} - returned {1}.json" -f (SafeName $p.Name), (Get-Date -Format 'yyyy-MM-dd'))) -Encoding UTF8
    Remove-Item -LiteralPath (Rec-Path $p) -Force -ErrorAction SilentlyContinue
}

# ---- what's left by hand ----
function Build-ToDo($p, [string]$mode, $rec) {
    $on = ($mode -eq 'Leave')
    $mobile  = @($p.Devices | Where-Object { $_.Type -match '(?i)phone|tablet' })
    $laptops = @($p.Devices | Where-Object { $_.Type -notmatch '(?i)phone|tablet' })
    $m = @()
    $m += '1. OKTA'
    $m += $(if ($on) { '   [ ] Suspend in Okta' } else { '   [ ] Unsuspend in Okta' }) + $(if ($laptops) { ' - ' + $(if ($on) { 'locks' } else { 'unlocks' }) + ' their laptop (' + (($laptops | ForEach-Object { DeviceText $_ }) -join ', ') + ')' } else { '' })
    $m += '2. SOFTWARE PROVIDED' + $(if ($p.Software) { " ($($p.Software.Role))" } else { '' }) + $(if ($on) { ' - mark "On Leave"' } else { ' - mark Active' })
    if ($p.Software -and $p.Software.Items) { foreach ($s in $p.Software.Items) { $m += "   [ ] $s" } }
    else { $m += "   [ ] role '$($p.Title)' isn't in the roles sheet - check which software they have" }
    $m += '3. KNOX' + $(if ($on) { ' - lock their devices' } else { ' - unlock their devices' })
    if ($mobile) { foreach ($d in $mobile) { $m += "   [ ] $(if ($on) { 'Lock' } else { 'Unlock' }): $($d.Name) - $($d.Imei) ($($d.Type))" } }
    else { $m += '   [ ] no phone / tablet on the tracker under their name - search Knox for them' }
    $m += '4. PHONE LINE'
    $m += "   [ ] $($p.PhoneChoice)"
    $p.ToDo = $m
    Write-Host ''
    Write-Host "==== Still to do for $($p.Name) ====" -ForegroundColor Yellow
    $m | ForEach-Object { Write-Host "  $_" -ForegroundColor Yellow }
}

# ---- put on leave ----
function Do-Leave($p) {
    $rec = Get-LeaveRecord $p
    if ($rec) { Write-Host "  $($p.Name) is already on leave (since $($rec.StartedOn)). Use [2] to take them off leave." -ForegroundColor Yellow; return }

    # email forwarding - optional
    $mailFwd = $false
    if ($p.Mailbox) {
        $mailFwd = ((Ask "  Forward $($p.First)'s email while they're on leave? (Y/N)" 'Y') -match '^(?i)y')
        if ($mailFwd) {
            $mDefault = if ($p.Manager) { $p.Manager.mail } else { '' }
            $mEmail = Ask '  Forward their email to (manager)' $mDefault
            if ($mEmail -and $mEmail -ne $mDefault) {
                try { $mu = Find-User $mEmail; if ($mu) { $p.Manager = $mu } else { Write-Host "  no user $mEmail - keeping $mDefault" -ForegroundColor Yellow } }
                catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Yellow }
            }
        }
    }
    if (-not $p.Software -and $script:roles) {
        $rl = Ask "  Role '$($p.Title)' isn't in the roles sheet - type the role or abbreviation (Enter to skip)" ''
        if ($rl) { $p.Software = Get-Software $rl }
    }

    # phone
    $mp = Phone-Of $p.Manager
    $own = if ($p.Phone) { $p.Phone } else { 'their number' }
    Write-Host ("  Phone: {0}   ->   Manager: {1}  {2}" -f $own, $(if ($p.Manager) { $p.Manager.displayName } else { '(none)' }), $(if ($mp) { $mp } else { '(no number in 365)' })) -ForegroundColor Gray
    $f = Ask "  Forward $($p.First)'s phone to the manager? (Y/N)" 'Y'
    $phoneFwd = ($f -match '^(?i)y')
    if ($phoneFwd) {
        $p.PhoneChoice = if ($p.Manager) { "Forward $own to $($p.Manager.displayName): $(if ($mp) { $mp } else { 'NO NUMBER IN 365 - get it from the manager' }) ($PhoneCarriers)" } else { "Forward $own - no manager in 365, find out who should get the calls ($PhoneCarriers)" }
    } else {
        $p.PhoneChoice = "Suspend the line $own in $PhoneCarriers"
        Write-Host "  -> suspend the line in $PhoneCarriers (it's on the to-do list)" -ForegroundColor Yellow
    }

    $go = Read-Host $(if ($TestOnly) { "`n  Show what would happen for $($p.Name)? (Y/N)" } else { "`n  Put $($p.Name) on leave now? Type Y to go ahead" })
    if ($go -notmatch '^(?i)y(es)?$') { Write-Host '  Skipped - nothing changed.' -ForegroundColor Yellow; return }

    $upn = $p.Upn
    $script:lastFwd = ''
    $rec = [ordered]@{
        Name = $p.Name; Upn = $upn; Title = $p.Title; StartedOn = (Get-Date -Format 'MM/dd/yyyy h:mm tt'); StartedBy = $script:runBy
        WasEnabled = $p.Enabled; ForwardedTo = ''
        PrevForwardingAddress = $(if ($p.Mailbox) { "" + $p.Mailbox.ForwardingAddress } else { '' })
        PrevForwardingSmtp = $(if ($p.Mailbox) { "" + $p.Mailbox.ForwardingSmtpAddress } else { '' })
        PrevDeliverAndForward = $(if ($p.Mailbox) { [bool]$p.Mailbox.DeliverToMailboxAndForward } else { $false })
        Phone = $p.Phone; PhoneForwarded = $phoneFwd; PhoneChoice = $p.PhoneChoice
        Manager = $(if ($p.Manager) { $p.Manager.displayName } else { '' }); ManagerPhone = $mp
        Devices = @($p.Devices | ForEach-Object { "$($_.Type) $($_.Imei) $($_.Name)" })
    }
    Write-Host ''
    Run-Step 'Block sign-in' 'block sign-in and sign out of everything (password unchanged)' {
        if ($p.Enabled) {
            Invoke-MgGraphRequest -Method PATCH -Uri "$G/users/$($p.Id)" -Body (@{ accountEnabled = $false } | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            Track 'Entra ID' $upn 'accountEnabled' 'True' 'False'
        }
        Invoke-MgGraphRequest -Method POST -Uri "$G/users/$($p.Id)/revokeSignInSessions" | Out-Null
        Track 'Entra ID' $upn 'sign-in sessions' 'active' 'revoked'
        $(if ($p.Enabled) { 'sign-in blocked, signed out everywhere' } else { 'was already blocked; signed out everywhere' })
    }
    if (-not $p.Mailbox) { Log 'Email forwarding' 'Skipped' 'no mailbox found' }
    elseif (-not $mailFwd) { Log 'Email forwarding' 'Skipped' 'not forwarded (you said No)' }
    elseif (-not $p.Manager) { Log 'Email forwarding' 'Skipped' 'no manager - set up forwarding by hand if needed' }
    else {
        Run-Step 'Email forwarding' "forward new email to $($p.Manager.displayName) (copy kept in their mailbox)" {
            Set-Mailbox -Identity $upn -ForwardingAddress $p.Manager.userPrincipalName -DeliverToMailboxAndForward $true -Confirm:$false -WarningAction SilentlyContinue
            Track 'Exchange' "$upn mailbox" 'forwarding' (Fwd-Text $p.Mailbox) "$($p.Manager.userPrincipalName) (copy kept)"
            $rec.ForwardedTo = $p.Manager.userPrincipalName
            $script:lastFwd = "to $($p.Manager.displayName)"
            "new email forwarded to $($p.Manager.displayName)"
        }
    }
    Log 'Phone' 'To do' $p.PhoneChoice
    $rec.Status = $(if (@($script:rows | Where-Object { $_.User -eq $upn -and $_.Result -eq 'FAILED' })) { 'On leave - some steps FAILED' } else { 'On leave' })
    try { Save-LeaveRecord $p ([pscustomobject]$rec) } catch { Log 'Leave record' 'FAILED' "couldn't save it ($(FirstLine $_)) - taking them off leave will ask instead" }
    Build-ToDo $p 'Leave' $null
    Finish-User $p 'Leave'
}

# ---- take off leave ----
function Do-Return($p) {
    $rec = Get-LeaveRecord $p
    if (-not $rec) {
        Write-Host "  No leave record for $($p.Name) - they weren't put on leave with this script (or the record was removed)." -ForegroundColor Yellow
        if ((Ask '  Take them off leave anyway? (Y/N)' 'N') -notmatch '^(?i)y') { return }
    }
    # phone - from the record, or ask
    $own = if ($p.Phone) { $p.Phone } else { 'their number' }
    $wasFwd = if ($rec) { [bool]$rec.PhoneForwarded } else { ((Ask "  Was $($p.First)'s phone forwarded (Y) or the line suspended (N)?" 'Y') -match '^(?i)y') }
    $p.PhoneChoice = if ($wasFwd) { "Remove call forwarding from $own$(if ($rec -and $rec.Manager) { " (was going to $($rec.Manager)$(if ($rec.ManagerPhone) { ": $($rec.ManagerPhone)" }))" }) ($PhoneCarriers)" } else { "Unsuspend the line $own in $PhoneCarriers" }

    # forwarding to remove
    $cur = Fwd-Text $p.Mailbox
    $removeFwd = $false
    if ($p.Mailbox -and $cur -ne 'none') {
        if ($rec -and $rec.ForwardedTo) { $removeFwd = $true }
        elseif ($rec) { $removeFwd = $false }      # their email wasn't forwarded for the leave - leave their own forwarding alone
        else { $removeFwd = ((Ask "  Their email is forwarded to $cur. Remove that forwarding? (Y/N)" 'Y') -match '^(?i)y') }
    }
    $prev = if ($rec) { @($rec.PrevForwardingAddress, $rec.PrevForwardingSmtp | Where-Object { $_ }) } else { @() }

    $go = Read-Host $(if ($TestOnly) { "`n  Show what would happen for $($p.Name)? (Y/N)" } else { "`n  Take $($p.Name) off leave now? Type Y to go ahead" })
    if ($go -notmatch '^(?i)y(es)?$') { Write-Host '  Skipped - nothing changed.' -ForegroundColor Yellow; return }
    $upn = $p.Upn
    Write-Host ''
    Run-Step 'Unblock sign-in' 'allow sign-in again' {
        if ($p.Enabled) { 'sign-in was already allowed' }
        else {
            Invoke-MgGraphRequest -Method PATCH -Uri "$G/users/$($p.Id)" -Body (@{ accountEnabled = $true } | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            Track 'Entra ID' $upn 'accountEnabled' 'False' 'True'
            'sign-in allowed'
        }
    }
    if (-not $p.Mailbox) { Log 'Email forwarding' 'Skipped' 'no mailbox found' }
    elseif (-not $removeFwd) { Log 'Email forwarding' 'Skipped' $(if ($rec -and -not $rec.ForwardedTo) { "email wasn't forwarded for the leave - nothing to undo" } elseif ($cur -eq 'none') { 'no forwarding set' } else { "left as is ($cur)" }) }
    else {
        Run-Step 'Email forwarding' $(if ($prev) { "put back their old forwarding ($($prev -join ', '))" } else { "remove forwarding ($cur)" }) {
            if ($rec -and $rec.PrevForwardingAddress) {
                Set-Mailbox -Identity $upn -ForwardingAddress $rec.PrevForwardingAddress -DeliverToMailboxAndForward ([bool]$rec.PrevDeliverAndForward) -Confirm:$false -WarningAction SilentlyContinue
            } else {
                Set-Mailbox -Identity $upn -ForwardingAddress $null -DeliverToMailboxAndForward $false -Confirm:$false -WarningAction SilentlyContinue
            }
            if ($rec -and $rec.PrevForwardingSmtp) { Set-Mailbox -Identity $upn -ForwardingSmtpAddress $rec.PrevForwardingSmtp -Confirm:$false -WarningAction SilentlyContinue }
            Track 'Exchange' "$upn mailbox" 'forwarding' $cur $(if ($prev) { $prev -join ', ' } else { 'none' })
            $(if ($prev) { "forwarding put back to what it was before ($($prev -join ', '))" } else { 'forwarding removed' })
        }
    }
    Log 'Phone' 'To do' $p.PhoneChoice
    Build-ToDo $p 'Return' $rec
    try { Close-LeaveRecord $p $rec } catch { Write-Host "  Couldn't close the leave record ($(FirstLine $_))" -ForegroundColor Yellow }
    Finish-User $p 'Return' $rec
}

# ---- log + email ----
function Finish-User($p, [string]$mode, $rec) {
    $mine = @($script:rows | Where-Object { $_.User -eq $p.Upn })
    $what = if ($mode -eq 'Leave') { 'Put on leave' } else { 'Taken off leave' }
    $row = [pscustomobject]@{
        Date = Get-Date -Format 'MM/dd/yyyy h:mm tt'; RunBy = $script:runBy; Version = $ScriptVersion
        Mode = $(if ($TestOnly) { 'TEST - nothing changed' } else { 'Live' }); Action = $what
        Name = $p.Name; Email = $p.Upn; Title = $p.Title; Manager = $(if ($p.Manager) { $p.Manager.displayName } else { '' })
        Phone = $p.PhoneChoice
        Done = (($mine | Where-Object { $_.Result -eq 'Done' } | ForEach-Object { "$($_.Step): $($_.Detail)" }) -join ' | ')
        Failed = (($mine | Where-Object { $_.Result -eq 'FAILED' } | ForEach-Object { "$($_.Step): $($_.Detail)" }) -join ' | ')
        ToDo = ($p.ToDo -join "`n")
    }
    if (-not $TestOnly) { try { $row | Export-Csv -LiteralPath (Join-Path $LeaveFolder 'Leave Log.csv') -NoTypeInformation -Append } catch {} }
    # email
    $to = @($NotifyEmail | Where-Object { $_ -and ($EmailRunnerToo -or $_.Trim() -ine $script:runBy) } | ForEach-Object { $_.Trim() })
    if ($EmailRunnerToo -and $script:runBy -and -not ($to | Where-Object { $_ -ieq $script:runBy })) { $to += $script:runBy }
    if (-not $to -or ($TestOnly -and -not $NotifyOnTestRuns)) { return }
    $tbl = '<table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Segoe UI,Arial;font-size:13px">' +
           '<tr><th align="left">Step</th><th align="left">Result</th><th align="left">Detail</th></tr>' +
           (($mine | ForEach-Object { "<tr><td>$(Html $_.Step)</td><td>$(Html $_.Result)</td><td>$(Html $_.Detail)</td></tr>" }) -join '') + '</table>'
    $todo = '<p><b>Still to do:</b><br>' + (($p.ToDo | ForEach-Object { ((Html $_) -replace '^   ', '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;') }) -join '<br>') + '</p>'
    $extra = if ($mode -eq 'Return' -and $rec) { "<br><b>On leave since:</b> $(Html $rec.StartedOn) (by $(Html $rec.StartedBy))" } else { '' }
    $html = "<p><b>$(Html $script:runBy)</b> ran the leave script$(if ($TestOnly) { ' (TEST - nothing changed)' }) on $(Html $env:COMPUTERNAME) at $($row.Date) (script version $ScriptVersion).</p>" +
            "<p><b>$(Html $what):</b> $(Html $p.Name) ($(Html $p.Upn))<br><b>Title:</b> $(Html $p.Title)<br><b>Manager:</b> $(Html $row.Manager)<br><b>Email forwarding:</b> $(Html $(if ($mode -eq 'Leave') { if ($script:lastFwd) { $script:lastFwd } else { 'not forwarded' } } else { ($mine | Where-Object { $_.Step -eq 'Email forwarding' } | Select-Object -First 1).Detail }))<br><b>Phone:</b> $(Html $p.PhoneChoice)$extra</p>" + $tbl + $todo
    $msg = @{ message = @{ subject = "$($what): $($p.Name) - run by $($script:runBy)$(if ($TestOnly) { ' (TEST)' })"; body = @{ contentType = 'HTML'; content = $html }
                           toRecipients = @($to | ForEach-Object { @{ emailAddress = @{ address = $_ } } }) }; saveToSentItems = $true } | ConvertTo-Json -Depth 6
    try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/sendMail" -Body $msg -ContentType 'application/json' | Out-Null; Write-Host "  Summary emailed to $($to -join ', ')" -ForegroundColor DarkGray }
    catch { Write-Host "  Couldn't email the summary ($(FirstLine $_))" -ForegroundColor Yellow }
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
try {
    if (-not (Test-Path -LiteralPath $LeaveFolder)) { New-Item -ItemType Directory -Force -Path $LeaveFolder -ErrorAction Stop | Out-Null }
    $probe = Join-Path $LeaveFolder ('.write-test-' + $env:USERNAME)
    Set-Content -LiteralPath $probe -Value 'x' -ErrorAction Stop; Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
} catch {
    Write-Host "  Can't write to $LeaveFolder - saving leave records in $LeaveFallback instead (only this PC will see them)" -ForegroundColor Yellow
    $LeaveFolder = $LeaveFallback
    if (-not (Test-Path -LiteralPath $LeaveFolder)) { New-Item -ItemType Directory -Force -Path $LeaveFolder | Out-Null }
}

Write-Host 'Signing in to Microsoft 365...' -ForegroundColor Cyan
if ($SwitchUser) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {} }
$canNoWam = (Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')
$exo = @{ ShowBanner = $false }
if ($SwitchUser -and $canNoWam) { $exo.DisableWAM = $true }
try { Connect-ExchangeOnline @exo -ErrorAction Stop }
catch {
    if ($exo.DisableWAM -or -not $canNoWam) { throw }
    $exo.DisableWAM = $true
    Connect-ExchangeOnline @exo -ErrorAction Stop
}
$exoUser = (Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$script:runBy = Connect-Graph $exoUser -Browser:($SwitchUser -or [bool]$exo.DisableWAM)
Write-Host "Signed in as $($script:runBy)   (leave script version $ScriptVersion)" -ForegroundColor DarkGray
if ($exoUser -and $exoUser -ine $script:runBy) {
    Write-Host "  Exchange is signed in as $exoUser but Microsoft 365 as $($script:runBy) - close this window and sign in with the same account both times." -ForegroundColor Red
    Read-Host 'Press Enter to close'; return
}
Write-Host 'Loading the Asset Tracker and roles sheet (read only)...' -ForegroundColor Cyan
try { $script:tracker = Load-Tracker } catch { $script:tracker = $null; Write-Host "  Asset Tracker not loaded (devices won't be listed): $(FirstLine $_)" -ForegroundColor Yellow }
try { $script:roles = Load-Roles } catch { $script:roles = $null; Write-Host "  Roles sheet not loaded (software won't be listed): $(FirstLine $_)" -ForegroundColor Yellow }
$onLeave = @(Get-ChildItem -LiteralPath $LeaveFolder -Filter '*.json' -File -ErrorAction SilentlyContinue)
if ($onLeave) { Write-Host "  On leave right now: $(($onLeave | ForEach-Object { try { (Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json).Name } catch { $_.BaseName } }) -join ', ')" -ForegroundColor DarkGray }
if ($TestOnly) { Write-Host 'TEST ONLY - nothing will be changed.' -ForegroundColor Yellow }

try {
    while ($true) {
        $m = (Read-Host "`n[1] Put someone on leave   [2] Take someone off leave   [Q] Quit").Trim()
        if (-not $m -or $m -match '^(?i)q') { break }
        if ($m -notmatch '^[12]$') { continue }
        $email = (Read-Host '  Their email').Trim()
        if (-not $email) { continue }
        try { $p = Get-LeaveUser $email } catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Red; continue }
        $script:cur = $p.Upn; $script:curName = $p.Name
        Show-User $p (Get-LeaveRecord $p)
        Write-Host ''
        try { if ($m -eq '1') { Do-Leave $p } else { Do-Return $p } } catch { Write-Host "  $(FirstLine $_)" -ForegroundColor Red }
    }
} finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
}
Read-Host "`nFinished - press Enter to close"
