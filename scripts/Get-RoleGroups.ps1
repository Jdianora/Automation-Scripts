<#
  Get-RoleGroups.ps1
  Works out a role's groups from the people who currently have that job title, in the same
  layout as the Role Groups Template (Role Groups + Yes/No for each kind of location group).

  Examples (run from the 365 Automation folder):
    .\Get-RoleGroups.ps1 -Title "Recruiter"
    .\Get-RoleGroups.ps1 -Title "Team Director","Executive Director"
    .\Get-RoleGroups.ps1 -Title "Sales Recruiter","Contract Recruiter","Recruiter" -Combine

  -Combine   treats all the titles as one role (e.g. Recruiter + Sales Recruiter).
  -Threshold share of people who must have a group for it to count (default 0.7 = 70%).

  Left out automatically: Contoso (added by phone), groups that fill themselves, branch groups
  (shown as Yes/No instead), security / admin / exception groups, and anything only one person has.
  The last row is copied to the clipboard, ready to paste into the template from column E.
#>
param(
    [Parameter(Mandatory = $true)] [string[]]$Title,
    [switch]$Combine,
    [double]$Threshold = 0.7
)
$ErrorActionPreference = 'Stop'

# ---- sign in (reuses an existing sign-in) ----
$ctx = Get-MgContext
$need = 'User.Read.All', 'GroupMember.Read.All', 'Group.Read.All'
if (-not $ctx -or ($need | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $need -NoWelcome
}

function Norm([string]$s) { (($s -replace '_SG$', '') -replace '[^A-Za-z]', '').ToLower() }

# ---- groups that fill themselves, and the branch groups ----
Write-Host 'Reading groups...' -ForegroundColor Cyan
$groups  = Get-MgGroup -All -Property Id, DisplayName, GroupTypes
$dynamic = @{}; foreach ($g in $groups) { if ($g.GroupTypes -contains 'DynamicMembership') { $dynamic[$g.DisplayName] = $true } }
$allBy = @{}; $nursesBy = @{}; $cnaBy = @{}
foreach ($g in $groups) {
    $n = $g.DisplayName
    if ($n -match '^All - (.+?) \(([A-Z]{3})\)$' -and -not ($Matches[2] -eq 'PNC' -and $Matches[1] -ne 'Pine City')) { $allBy[(Norm $Matches[1])] = $n }
    elseif ($n -match '^Nurses - (.+)$') { $nursesBy[(Norm $Matches[1])] = $n }
    elseif ($n -match '^CNA - (.+)$')    { $cnaBy[(Norm $Matches[1])] = $n }
}
$stateGroup = @{ 'MN' = 'HCC - Minnesota'; 'WI' = 'HCC - Wisconsin'; 'FL' = 'HCC - Florida' }

function Skip([string]$n) {
    $dynamic.ContainsKey($n) -or $n -eq 'Contoso' -or $n -match '^(All|Nurses|CNA) - ' -or $n -match '^HCC - (Minnesota|Wisconsin|Florida)$' -or
    $n -match '^(avanan|Shopify_|PowerApps|OKTA|GetScreen|A-LIVE|ExternalSharing|CA_)' -or $n -match 'LicenseGroup|Exception|Administrator|Admin Rights|High Risk' -or
    $n -in @('All Active_SG', 'All Users_SG', 'PH', 'Corp Users_SG', 'Termed', 'Resignations')
}
function BranchOf([string]$office) {
    if (-not $office) { return $null }
    $c = $office.Trim() -replace '^(?i)contoso health of\s+', '' -replace '(?i),?\s*LLC\.?$', '' -replace ',\s*[A-Z]{2}$', ''
    $k = Norm $c
    if ($allBy.ContainsKey($k)) { return $k } else { return $null }
}

$sets = @()
if ($Combine) { $sets += , $Title } else { foreach ($t in $Title) { $sets += , @($t) } }
$results = foreach ($set in $sets) {
    $label = $set -join ' / '
    Write-Host "Checking $label..." -ForegroundColor Cyan
    $users = foreach ($t in $set) {
        $safe = $t.Replace("'", "''")
        Get-MgUser -Filter "jobTitle eq '$safe' and accountEnabled eq true" -All -Property Id, OfficeLocation, State
    }
    $users = @($users)
    if ($users.Count -eq 0) { Write-Host "  Nobody active has the title '$label' - check the exact spelling." -ForegroundColor Yellow; continue }

    $count = @{}; $loc = @{ All = @(0, 0); Nurses = @(0, 0); CNA = @(0, 0); HCC = @(0, 0) }; $manyBranches = 0
    foreach ($u in $users) {
        $names = @(Get-MgUserMemberOf -UserId $u.Id -All | ForEach-Object { $_.AdditionalProperties['displayName'] } | Where-Object { $_ })
        foreach ($gn in ($names | Select-Object -Unique)) { $count[$gn]++ }
        if (@($names | Where-Object { $_ -like 'All - *' }).Count -ge 4) { $manyBranches++ }
        $b = BranchOf $u.OfficeLocation
        if ($b) {
            $loc.All[1]++; if ($names -contains $allBy[$b]) { $loc.All[0]++ }
            if ($nursesBy[$b]) { $loc.Nurses[1]++; if ($names -contains $nursesBy[$b]) { $loc.Nurses[0]++ } }
            if ($cnaBy[$b])    { $loc.CNA[1]++;    if ($names -contains $cnaBy[$b])    { $loc.CNA[0]++ } }
        }
        if ($stateGroup[$u.State]) { $loc.HCC[1]++; if ($names -contains $stateGroup[$u.State]) { $loc.HCC[0]++ } }
    }
    $n = $users.Count
    $role    = $count.GetEnumerator() | Where-Object { -not (Skip $_.Key) -and $_.Value -ge 2 -and $_.Value / $n -ge $Threshold } | Sort-Object Value -Descending
    $partial = $count.GetEnumerator() | Where-Object { -not (Skip $_.Key) -and $_.Value -ge 2 -and $_.Value / $n -ge 0.3 -and $_.Value / $n -lt $Threshold } | Sort-Object Value -Descending
    $yn = { param($p) if ($p[1] -ge 2 -and $p[0] / $p[1] -ge 0.6) { 'Yes' } else { 'No' } }
    $area = if ($manyBranches -ge [math]::Max(1, [math]::Floor($n / 2))) { 'Yes' } else { 'No' }

    [pscustomobject]@{
        Role          = $label
        People        = $n
        RoleGroups    = ($role | ForEach-Object { $_.Key }) -join ', '
        AllBranch     = if ($area -eq 'Yes') { 'No' } else { & $yn $loc.All }
        NursesBranch  = if ($area -eq 'Yes') { 'No' } else { & $yn $loc.Nurses }
        CNABranch     = if ($area -eq 'Yes') { 'No' } else { & $yn $loc.CNA }
        HCCState      = & $yn $loc.HCC
        AreaLeader    = $area
        CheckThese    = ($partial | ForEach-Object { "$($_.Key) ($($_.Value)/$n)" }) -join ', '
        Evidence      = "All-branch $($loc.All[0])/$($loc.All[1]), Nurses-branch $($loc.Nurses[0])/$($loc.Nurses[1]), CNA-branch $($loc.CNA[0])/$($loc.CNA[1]), HCC-state $($loc.HCC[0])/$($loc.HCC[1])"
    }
}

foreach ($r in $results) {
    Write-Host ''
    Write-Host "$($r.Role)  ($($r.People) people)" -ForegroundColor Green
    Write-Host "  Role Groups : $($r.RoleGroups)"
    Write-Host "  All - (branch): $($r.AllBranch)   Nurses - (branch): $($r.NursesBranch)   CNA - (branch): $($r.CNABranch)   HCC - (state): $($r.HCCState)   Area leader: $($r.AreaLeader)"
    if ($r.CheckThese) { Write-Host "  Some have (decide): $($r.CheckThese)" -ForegroundColor Yellow }
    Write-Host "  Evidence    : $($r.Evidence)" -ForegroundColor DarkGray
}
if ($results) {
    $last = @($results)[-1]
    ($last.RoleGroups, $last.AllBranch, $last.NursesBranch, $last.CNABranch, $last.HCCState, $last.AreaLeader) -join "`t" | Set-Clipboard
    Write-Host ''
    Write-Host "Copied '$($last.Role)' to the clipboard - click its Role Groups cell (column E) in the template and paste." -ForegroundColor Cyan
}
