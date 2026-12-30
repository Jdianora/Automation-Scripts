<#
  Send-NewHirePackets.ps1
  Posts new hire packets to each branch's New Hire chat in Teams, as you:

        New Hire Info 12-07
        Henry - 1111 1111 1111
        Lopez - 2222 2222 2222
        [Henry_Packet.pdf] [Lopez_Packet.pdf]

  How to use:
    1. In Excel, select the new hires on Onboarding and run QueuePacketsForTeams.
    2. Run this script and choose T (test - sends nothing) or L (live).

  One message per branch with EVERYONE queued for that branch (queue the whole week,
  then send once). Remote starts (RMT / Remote in column F) go to their manager
  (column H) in your existing one-on-one chat with them, one message per manager. If you
  haven't chatted with a manager yet, it tells you - message them in Teams, press R, and it
  retries just those. Each packet is uploaded to your OneDrive
  (Microsoft Teams Chat Files, the same place Teams puts files you drag in) and shared
  read-only with everyone in that chat, so they can open it without asking for access.
  Anyone already sent is skipped, so running it twice won't post twice.
#>
param([switch]$TestOnly, [switch]$Live)
$ErrorActionPreference = 'Stop'

# ---------------- settings ----------------
# A branch's chat is the group chat whose name contains the branch code (as its own word) and "New Hire",
# e.g. "NTH New Hires", "EST/WST New Hires" (both EST and WST), "CTR New Hires / SUM New Hires".
# For chats named some other way, list them in "Teams Chats.csv" next to this script with two
# columns: Branch,Chat   (e.g.  XYZ,Some Other Chat Name)
$ChatMustContain = 'New Hire|New User'    # the chat name must include one of these (e.g. "NRD New User Packets and Tracking")
$TestChatName    = ''          # e.g. 'Packet Test' - while set, EVERYTHING goes to this one chat instead
$UploadFolder    = 'Microsoft Teams Chat Files'
# Column F values that aren't the chat's code
$BranchAliases   = @{ 'NORTHSIDE' = 'NTH'; 'SUMMIT' = 'SMT'; 'LAKEVIEW' = 'LKV'; 'BAYSIDE' = 'BAY'; 'RIVERTON' = 'RVT'; 'HBX' = 'HBR'; 'HARBOR' = 'HBR' }
$RemoteBranches  = @('RMT', 'REMOTE')     # column F values that mean a remote start (anything containing "remote" counts too)
$Domain          = '@contoso.com'
# Managers whose email isn't First.Last@contoso.com (name as typed in column H = email)
$ManagerEmails = @{
    'Pat Lee'             = 'Pat.Morgan-Lee@contoso.com'
    'Pat Morgan-Lee'  = 'Pat.Morgan-Lee@contoso.com'
    'Sam Rivera'         = 'Sam.RiveraCruz@contoso.com'
    'Sam Rivera Cruz' = 'Sam.RiveraCruz@contoso.com'
}

$here    = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$queue   = Join-Path $here 'Teams Queue'
$sentLog = Join-Path $here 'Teams Sent Log.csv'
$files   = @()
$isTest  = $true
$G       = 'https://graph.microsoft.com/v1.0'

function GetAll([string]$uri) {
    $out = @()
    while ($uri) { $r = Invoke-MgGraphRequest -Method GET -Uri $uri; $out += $r.value; $uri = $r.'@odata.nextLink' }
    return $out
}
function Find-Chat([string]$branch, $chats, $map, [switch]$Real) {
    $name = if ($TestChatName -and -not $Real) { $TestChatName } elseif ($map.ContainsKey($branch)) { $map[$branch] } else { $null }
    if ($name) { $hits = @($chats | Where-Object { $_.topic -and $_.topic.Trim() -ieq $name.Trim() }) }
    else {
        $code = if ($BranchAliases.ContainsKey($branch)) { $BranchAliases[$branch] } else { $branch }
        $hits = @($chats | Where-Object { $_.topic -and $_.topic -match ('(?<![A-Za-z])' + [regex]::Escape($code) + '(?![A-Za-z])') -and $_.topic -match $ChatMustContain })
    }
    if ($hits.Count -eq 1) { return @{ Chat = $hits[0] } }
    if ($hits.Count -eq 0) { return @{ Problem = "no chat found for '$branch'" + $(if ($name) { " (looked for '$name')" } else { " (looked for a chat with '$branch' and 'New Hire' or 'New User' in its name)" }) } }
    return @{ Problem = "more than one chat matches '$branch': " + (($hits | ForEach-Object { $_.topic }) -join ' / ') + " - add it to Teams Chats.csv" }
}
function Is-Remote([string]$b) { $b = ("" + $b).Trim(); ($RemoteBranches -contains $b.ToUpper()) -or ($b -match '(?i)remote') }
function Find-ManagerChat([string]$name, $ones) {
    # the manager's existing 1:1 chat with you, found by their email or name - no extra permissions needed
    $name = ((($name -split '\s*(?:/|&|,|\band\b)\s*') | Where-Object { $_.Trim() } | Select-Object -First 1))
    if (-not $name) { return @{ Problem = 'remote start with no manager in column H' } }
    $name = (($name -replace '\s*-\s*', '-') -replace '\s+', ' ').Trim()
    $key  = ($name -replace '[^A-Za-z]', '').ToLower()
    $upn = $null
    foreach ($listed in $ManagerEmails.Keys) { if ((($listed -replace '[^A-Za-z]', '').ToLower()) -eq $key) { $upn = $ManagerEmails[$listed]; break } }
    if (-not $upn) { $upn = ($name -replace ' ', '.') + $Domain }
    foreach ($c in $ones) {
        foreach ($m in @($c.members)) {
            $em = "" + $m.email; $dn = (("" + $m.displayName) -replace '[^A-Za-z]', '').ToLower()
            if (($em -and $em -ieq $upn) -or ($dn -and $dn -eq $key)) { return @{ Chat = @{ id = $c.id; topic = "1:1 chat with $($m.displayName)" } } }
        }
    }
    return @{ Problem = "no Teams chat with $name yet"; NoChat = $true }
}
function Save-Results($rows, [string]$tag) {
    $name = "{0}_Teams_{1}.csv" -f (Get-Date -Format 'yyyy-MM-dd_HHmm'), $tag
    foreach ($folder in @((Join-Path $here 'Results'), (Join-Path $env:TEMP '365 Results'))) {
        try { [IO.Directory]::CreateDirectory($folder) | Out-Null; $p = Join-Path $folder $name; $rows | Export-Csv -LiteralPath $p -NoTypeInformation -ErrorAction Stop; return $p } catch { }
    }
}

try {
    # ---- 1. What's queued ----
    $files = @(Get-ChildItem -LiteralPath $queue -Filter '*.csv' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
    if ($files.Count -eq 0) { throw "Nothing queued in $queue. Run QueuePacketsForTeams in Excel first." }
    $people = [ordered]@{}
    foreach ($f in $files) { foreach ($row in (Import-Csv -LiteralPath $f.FullName)) { $people[("" + $row.Name + '|' + $row.StartDate).ToLower()] = $row } }
    $sent = @{}
    if (Test-Path -LiteralPath $sentLog) { foreach ($s in (Import-Csv -LiteralPath $sentLog)) { $sent[("" + $s.Name + '|' + $s.StartDate).ToLower()] = $s.Sent } }

    $todo = @(); $skipped = @()
    foreach ($k in $people.Keys) { if ($sent.ContainsKey($k)) { $skipped += $people[$k] } else { $todo += $people[$k] } }
    Write-Host ("Queued: {0} new hire(s)" -f $people.Count) -ForegroundColor Cyan
    foreach ($s in $skipped) { Write-Host ("  {0} ({1}) - already sent {2}, skipped" -f $s.Name, $s.StartDate, $sent[("" + $s.Name + '|' + $s.StartDate).ToLower()]) -ForegroundColor DarkGray }
    if ($todo.Count -eq 0) { throw 'Everyone queued has already been sent.' }

    # ---- 2. Test or live ----
    if ($Live) { $isTest = $false } elseif (-not $TestOnly) {
        $mode = Read-Host 'T = test run (sends nothing), L = live run, anything else = stop'
        if ($mode -match '^[Ll]') { $isTest = $false } elseif ($mode -notmatch '^[Tt]') { throw 'Nothing was sent.' }
    }
    Write-Host ''
    if ($isTest) { Write-Host '=== TEST RUN - nothing will be sent ===' -ForegroundColor Yellow } else { Write-Host '=== LIVE RUN - messages will be posted ===' -ForegroundColor Red }
    if ($TestChatName) { Write-Host "    (everything goes to the test chat '$TestChatName')" -ForegroundColor Yellow }
    Write-Host ''

    # ---- 3. Sign in (only permissions you've already approved) ----
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) { Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force -AllowClobber }
    Import-Module Microsoft.Graph.Authentication
    Write-Host 'Signing in to Microsoft 365...' -ForegroundColor Cyan
    Connect-MgGraph -Scopes 'Chat.ReadBasic', 'ChatMember.Read', 'ChatMessage.Send', 'Files.ReadWrite' -NoWelcome
    $map = @{}
    $mapFile = Join-Path $here 'Teams Chats.csv'
    if (Test-Path -LiteralPath $mapFile) { foreach ($m in (Import-Csv -LiteralPath $mapFile)) { if ($m.Branch) { $map[$m.Branch.Trim().ToUpper()] = $m.Chat } } }
    $script:chats = @(); $script:ones = @()
    function Load-Chats {
        $all = @(GetAll "$G/me/chats?`$expand=members&`$top=50")
        $script:chats = @($all | Where-Object { $_.chatType -eq 'group' })
        $script:ones  = @($all | Where-Object { $_.chatType -eq 'oneOnOne' })
    }
    Load-Chats

    # ---- 4. One message per branch chat (everyone queued for it), or per manager for remote starts ----
    $results   = [ordered]@{}
    $newlySent = New-Object System.Collections.Generic.List[object]
    # branches that share a chat (e.g. EST/WST, BAY/NTH, CTR/SUM) go out together in one message
    $keyOf = { param($h)
        if (Is-Remote $h.Branch) { return 'MGR|' + ("" + $h.Manager).Trim().ToLower() }
        $b = ("" + $h.Branch).Trim().ToUpper()
        $c = if ($b) { Find-Chat $b $script:chats $map -Real } else { $null }    # group by the real chat, even while testing
        if ($c -and $c.Chat) { 'CH|' + $c.Chat.id } else { 'BR|' + $b } }

    function Send-Group($grp) {
        # returns $true if it couldn't go out only because there's no 1:1 chat with the manager yet
        $remote = $grp.Name.StartsWith('MGR|')
        $branch = ("" + $grp.Group[0].Branch).Trim().ToUpper()
        $branchLabel = (@($grp.Group | ForEach-Object { ("" + $_.Branch).Trim().ToUpper() } | Sort-Object -Unique)) -join ' + '
        $hires  = @($grp.Group | Sort-Object LastName)
        $date   = (@($hires | ForEach-Object { $_.StartDate } | Where-Object { $_ } | Sort-Object -Unique)) -join ', '
        $problems = @(); $needsChat = $false
        if ($remote) {
            $mgrName = ("" + $grp.Group[0].Manager).Trim()
            Write-Host ("Remote start(s) - manager {0}  -  New Hire Info {1}" -f $(if ($mgrName) { $mgrName } else { '(none in column H)' }), $date) -ForegroundColor White
            $fc = if ($mgrName) { Find-ManagerChat $mgrName $script:ones } else { @{ Problem = 'remote start with no manager in column H' } }
            if ($TestChatName) {
                # testing: show where it WOULD go, but send to the test chat
                $real = if ($fc.Chat) { $fc.Chat.topic } else { $fc.Problem }
                Write-Host "    (live run would go to: $real)" -ForegroundColor DarkGray
                $fc = Find-Chat $branch $script:chats $map
            } elseif ($fc.NoChat) { $needsChat = $true }
        } else {
            Write-Host ("{0}  -  New Hire Info {1}" -f $(if ($remote) { "$branchLabel (remote)" } else { $branchLabel }), $date) -ForegroundColor White
            $fc = if ($branch) { Find-Chat $branch $script:chats $map } else { @{ Problem = 'no branch in column F' } }
        }
        if ($fc.Problem) { $problems += $fc.Problem }
        $lines = foreach ($h in $hires) { "{0} - {1}" -f $h.LastName, $(if ($h.Tracking) { $h.Tracking } else { 'tracking to follow' }) }
        foreach ($l in $lines) { Write-Host "    $l" }
        foreach ($h in $hires) {
            if (-not $h.PacketPath -or -not (Test-Path -LiteralPath $h.PacketPath)) { $problems += "$($h.Name): packet not found" }
            else { Write-Host ("    [attach] " + (Split-Path $h.PacketPath -Leaf)) -ForegroundColor DarkGray }
        }
        $chatName = if ($fc.Chat) { $fc.Chat.topic } else { '' }
        if ($chatName) { Write-Host "    -> chat: $chatName" -ForegroundColor DarkGray }

        $status = ''
        if ($problems.Count) {
            $status = 'NOT SENT - ' + ($problems -join '; ')
            Write-Host "    $status" -ForegroundColor Red
        } elseif ($isTest) {
            $status = 'Would send'
            Write-Host '    Would send' -ForegroundColor Yellow
        } else {
            try {
                $chatId  = $fc.Chat.id
                $script:step = 'reading the chat members'
                $members = @(GetAll "$G/chats/$chatId/members" | Where-Object { $_.email } | ForEach-Object { @{ email = $_.email } })
                $atts = @(); $tags = ''
                foreach ($h in $hires) {
                    # upload to your OneDrive, the way Teams does with a dragged-in file
                    $leaf  = Split-Path $h.PacketPath -Leaf
                    $path  = ($UploadFolder + '/' + $leaf) -split '/' | ForEach-Object { [uri]::EscapeDataString($_) }
                    $script:step = "uploading $leaf to your OneDrive"
                    $item  = Invoke-MgGraphRequest -Method PUT -Uri ("$G/me/drive/root:/" + ($path -join '/') + ':/content') `
                                -InputFilePath $h.PacketPath -ContentType 'application/pdf'
                    $script:step = "sharing $leaf with the chat"
                    # read-only access for everyone in the chat, so nobody has to request access
                    if ($members.Count) {
                        # share with the whole chat in one go; if anyone in the chat can't be shared with (a termed / blocked
                        # account, a guest, a shared mailbox), fall back to one at a time and skip just those people
                        $inv = @{ recipients = $members; roles = @('read'); requireSignIn = $true; sendInvitation = $false } | ConvertTo-Json -Depth 5
                        try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/drive/items/$($item.id)/invite" -Body $inv -ContentType 'application/json' | Out-Null }
                        catch {
                            $skipped = @()
                            foreach ($m in $members) {
                                $one = @{ recipients = @($m); roles = @('read'); requireSignIn = $true; sendInvitation = $false } | ConvertTo-Json -Depth 5
                                try { Invoke-MgGraphRequest -Method POST -Uri "$G/me/drive/items/$($item.id)/invite" -Body $one -ContentType 'application/json' | Out-Null }
                                catch { $skipped += $m.email }
                            }
                            if ($skipped) { Write-Host ("    couldn't share the packet with: " + ($skipped -join ', ') + " (termed / guest / no license?) - everyone else has access") -ForegroundColor Yellow }
                        }
                    }
                    $guid = ([regex]::Match($item.eTag, '[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}')).Value
                    $atts += @{ id = $guid; contentType = 'reference'; contentUrl = $item.webUrl; name = $item.name }
                    $tags += "<attachment id=`"$guid`"></attachment>"
                }
                $html = "<p><strong>New Hire Info $date</strong></p>" + (($lines | ForEach-Object { "<p>" + [System.Net.WebUtility]::HtmlEncode($_) + "</p>" }) -join '') + $tags
                $msg = @{ body = @{ contentType = 'html'; content = $html }; attachments = $atts } | ConvertTo-Json -Depth 6
                $script:step = 'posting the message in the chat'
                Invoke-MgGraphRequest -Method POST -Uri "$G/chats/$chatId/messages" -Body $msg -ContentType 'application/json' | Out-Null
                $status = 'Sent'
                Write-Host '    Sent' -ForegroundColor Green
                # sends to the test chat aren't logged, so the same people still go to the real chats later
                if (-not $TestChatName) { foreach ($h in $hires) { $newlySent.Add([pscustomobject]@{ Name = $h.Name; StartDate = $h.StartDate; Branch = $branch; Chat = $chatName; Sent = (Get-Date -Format 'MM/dd/yyyy h:mm tt') }) } }
            } catch {
                $detail = ''
                if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                    try { $e = $_.ErrorDetails.Message | ConvertFrom-Json; $detail = "$($e.error.code): $($e.error.message)" } catch { $detail = ($_.ErrorDetails.Message -split "`n")[0] }
                }
                if (-not $detail) { $detail = (($_.Exception.Message -split "`n")[0]) }
                $status = "ERROR while $($script:step) - $detail"
                Write-Host "    $status" -ForegroundColor Red
            }
        }
        foreach ($h in $hires) {
            $results["$($h.Name)|$($h.StartDate)"] = [pscustomobject]@{ Date = (Get-Date -Format 'MM/dd/yyyy h:mm tt'); Mode = $(if ($isTest) { 'TEST' } else { 'LIVE' })
                Branch = $branch; Chat = $chatName; StartDate = $date; Name = $h.Name; Tracking = $h.Tracking; Result = $status }
        }
        Write-Host ''
        return ($needsChat -and $problems.Count -eq 1)
    }

    $groups = @($todo | Group-Object { & $keyOf $_ })
    $waiting = @(foreach ($grp in $groups) { if (Send-Group $grp) { $grp } })

    # Remote starts whose manager you haven't chatted with yet: message them in Teams, then retry here
    while ($waiting.Count -gt 0) {
        Write-Host 'No Teams chat with these managers yet:' -ForegroundColor Yellow
        foreach ($w in $waiting) { Write-Host ("    {0}  (for {1})" -f $w.Group[0].Manager, (($w.Group | ForEach-Object { $_.Name }) -join ', ')) -ForegroundColor Yellow }
        $ans = Read-Host 'Send each of them a quick message in Teams, then press R to retry them (or Enter to finish)'
        if ($ans -notmatch '^[Rr]') { break }
        Write-Host ''
        Load-Chats
        $waiting = @(foreach ($grp in $waiting) { if (Send-Group $grp) { $grp } })
    }
    $results = @($results.Values)

    # ---- 5. Record what was sent; clear the queue after a live run ----
    if ($newlySent.Count) { $newlySent | Export-Csv -LiteralPath $sentLog -NoTypeInformation -Append }
    $saved = Save-Results $results $(if ($isTest) { 'TEST' } else { 'LIVE' })
    if ($saved) { Write-Host "Results saved to: $saved" -ForegroundColor Cyan }
    if (-not $isTest) {
        $notSent = @($results | Where-Object { $_.Result -ne 'Sent' })
        if ($notSent.Count -eq 0) { foreach ($f in $files) { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue }; Write-Host 'Queue cleared.' -ForegroundColor Cyan }
        else { Write-Host "$($notSent.Count) not sent - queue kept so you can fix and run again (already-sent people are skipped)." -ForegroundColor Yellow }
    } else { Write-Host 'Queue kept - run again and choose L to send.' -ForegroundColor Yellow }
}
catch { Write-Host ''; Write-Host ('Stopped: ' + $_.Exception.Message) -ForegroundColor Red }
finally { Write-Host ''; Read-Host 'Press Enter to close' }
