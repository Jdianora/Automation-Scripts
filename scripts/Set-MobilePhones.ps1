<#
  Set-MobilePhones.ps1
  Updates Microsoft 365 (Entra ID) profiles from the New Hire IT sheet:
    Mobile phone, Manager, and the branch's Office location, address, Office phone and Fax
    (MET's details for remote starts, and MET's numbers when the branch has none).
    Groups: the role's groups, the branch / state groups the role allows, and Contoso
    when they were given a phone (worked out in Excel from Role Groups - Final.xlsx).
    Groups are only ever ADDED, never removed.

  How to use:
    1. In Excel, select rows on Onboarding and run the PushMobilePhones macro.
       It saves them to the Queue folder next to this script.
    2. Right-click this file > Run with PowerShell.
    3. Choose T (test - changes nothing) or L (live).

  Everything waiting in the queue is processed together (if someone is queued
  twice, the newest entry wins). After a LIVE run the queued files are removed.
  Every run saves a results CSV in the Results folder next to this script.

  Keep this script in a folder OUTSIDE Documents/Desktop (e.g. C:\Users\<you>\365 Automation),
  so Windows' ransomware protection doesn't block it.
#>
param(
    [switch]$TestOnly,
    [switch]$Live
)

$ErrorActionPreference = 'Stop'
$here    = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$queue   = Join-Path $here 'Queue'           # the macro saves rows here
$results = @()
$files   = @()
$isTest  = $true
$Domain  = '@contoso.com'

# ---- Sign-in without prompts (optional) ----
# Fill in all three after the one-time app setup, and the script signs in on its own with the
# certificate on this computer. Leave them blank to sign in as yourself (the normal pop-up).
$AppId          = ''      # Application (client) ID of the "365 New Hire Automation" app registration
$TenantId       = ''      # Directory (tenant) ID
$CertThumbprint = ''      # thumbprint of the certificate created on this computer
$Organization   = 'contoso.onmicrosoft.com'
$UseApp = [bool]($AppId -and $TenantId -and $CertThumbprint)

# Where results CSVs are saved (next to this script)
$ResultsFolder = Join-Path $here 'Results'

# How phone numbers are written in 365 (no +1). {0} = area code, {1} = next 3 digits, {2} = last 4.
#   '{0} {1} {2}' -> 555 010 0123      '{0}-{1}-{2}' -> 555-010-0123      '({0}) {1}-{2}' -> (555) 010-0123
$PhoneFormat = '({0}) {1}-{2}'

function Format-Phone([string]$raw) {
    # "(555) 010-0123" or "+1 555 010 0123" -> "555 010 0123". Returns $null if it isn't a 10-digit US number.
    $d = ($raw -replace '\D', '')
    if ($d.Length -eq 11 -and $d.StartsWith('1')) { $d = $d.Substring(1) }
    if ($d.Length -ne 10) { return $null }
    return $PhoneFormat -f $d.Substring(0, 3), $d.Substring(3, 3), $d.Substring(6)
}

# Job title to set when Okta hasn't filled it in: role (from Role Groups) -> the title 365 uses for it.
# Only used when the 365 Job title is EMPTY - a title Okta already set is never changed.
$JobTitles = @{
    'Admission Nurse'                               = 'Admissions RN'
    'Area Vice President of Operations'             = 'Area Vice President of Operations'
    'Area VP of Clinical Operations'                = 'VP of Clinical Operations'
    'Bereavement Coordinator'                       = 'Bereavement Coordinator'
    'Billing Specialist'                            = 'Billing Coordinator'
    'Call Center'                                   = 'Call Center Representative'
    'Certified Nursing Assistant'                   = 'Certified Nursing Assistant'
    'Chaplain'                                      = 'Chaplain'
    'Clinical Educator'                             = 'Clinical Educator'
    'Clinical Nurse Liaison'                        = 'Clinical Nurse Liaison'
    'Executive Director'                            = 'Executive Director'
    'Fleet Coordinator'                             = 'Fleet Coordinator'
    'Health Care Consultant'                       = 'Health Care Consultant'
    'Intake Coordinator'                            = 'Intake Coordinator'
    'Licensed Practical Nurse'                      = 'Licensed Practical Nurse'
    'Massage Therapist'                             = 'Massage Therapist'
    'Medical Director'                              = 'Medical Director'
    'Medical Records Coordinator'                   = 'Medical Records Coordinator'
    'Music Therapist'                               = 'Music Therapist'
    'Nurse Practitioner  Full time'                 = 'Nurse Practitioner'
    'Nurse Practitioner (PRN-per visit)'            = 'Nurse Practitioner'
    'Office Manager'                                = 'Office Manager'
    'On-Boarding Specialist'                        = 'Health Onboarding and Training Coordinator'
    'On-Call Nurse'                                 = 'On-Call Registered Nurse'
    'Overnight Triage Nurse'                        = 'Triage Nurse'
    'Payroll Specialist'                            = 'Payroll Specialist'
    'Pharmacy Coordinator'                          = 'Pharmacy Coordinator'
    'QA Registered Nurse'                           = 'QA Registered Nurse'
    'Recruiter'                                     = 'Recruiter'
    'Regional Director of Business Development'     = 'Regional Director of Business Development'
    'Regional Director of Clinical Operations'      = 'Regional Director of Clinical Operations'
    'RN Triage'                                     = 'RN Triage'
    'RNCM'                                          = 'RN Case Manager'
    'Social Worker'                                 = 'Social Worker'
    'SR. Graphic Designer'                          = 'SR. Graphic Designer'
    'Team Coordinator  / Schedular'                 = 'Team Coordinator'
    'Team Director'                                 = 'Team Director'
    'Travel RN'                                     = 'RN Case Manager- Travel Team'
    'Travel Social Worker'                          = 'Social Worker- Travel'
    'Utilization Specialist'                        = 'Utilization Specialist'
    'Volunteer'                                     = 'Volunteer'
    'Volunteer Coordinator'                         = 'Volunteer Coordinator'
    'VP of Business Development'                    = 'Vice President of Business Development'
    'Patient Care Coordinator'                      = 'Patient Care Coordinator'
    'Area Director of Business Development'         = 'Area Director of Business Development'
    'External Developer'                            = 'External Developer'
    'Accountant'                                    = 'Accountant'
    'Accounts Payable'                              = 'Accounts Payable'
    'Area Vice President of Business Development'   = 'Area Vice President of Business Development'
    'IT Support Specialist'                         = 'IT Support Specialist'
    'IT Support Technician'                         = 'IT Support Technician'
    'CNA Coordinator'                               = 'CNA Coordinator'
    'Accounting / Invoice Coding Specialist'        = 'Accounting / Invoice Coding Specialist'
}
# Department to set when Okta hasn't filled it in - the department current staff in that role already have.
# Only used when the 365 Department is EMPTY. Roles not listed are left blank (set by hand).
$Departments = @{
    '7 on 7 off RN'                                 = 'Nursing'
    'Admission Nurse'                               = 'Registered Nurse'
    'Area VP of Clinical Operations'                = 'Nursing'
    'Bereavement Coordinator'                       = 'Bereavement'
    'Billing Specialist'                            = 'Finance'
    'Call Center'                                   = 'Admin'
    'Certified Nursing Assistant'                   = 'Health Aide'
    'Chaplain'                                      = 'Spiritual Counseling'
    'Clinical Educator'                             = 'Education'
    'Clinical Nurse Liaison'                        = 'Nursing'
    'Executive Director'                            = 'Executive Director'
    'Fleet Coordinator'                             = 'Admin'
    'EHR Workflow and Triage Supervisor'           = 'Nursing'
    'Health Care Consultant'                       = 'Marketing'
    'Health Intern'                                = 'Psychosocial'
    'HR'                                            = 'HR'
    'Intake Coordinator'                            = 'Intake'
    'Intake Supervisior'                            = 'Intake'
    'Licensed Practical Nurse'                      = 'Nursing'
    'Massage Therapist'                             = 'Holistic Therapy'
    'Medical Director'                              = 'Central Operations'
    'Medical Records Coordinator'                   = 'Medical Records'
    'Music Therapist'                               = 'Holistic Therapy'
    'Nurse Practitioner  Full time'                 = 'Nurse Practitioner'
    'Nurse Practitioner (PRN-per visit)'            = 'Nurse Practitioner'
    'Office Manager'                                = 'Admin'
    'On-Boarding Specialist'                        = 'Central Support'
    'On-Call Nurse'                                 = 'Nursing'
    'Overnight Triage Nurse'                        = 'Registered Nurse'
    'Payroll Specialist'                            = 'Payroll'
    'Pharmacy Coordinator'                          = 'Central Support'
    'QA Registered Nurse'                           = 'QA'
    'Recruiter'                                     = 'Admin'
    'Regional Director of Business Development'     = 'Marketing'
    'Regional Director of Clinical Operations'      = 'Clinical Operations Leadership'
    'RN Triage'                                     = 'Nursing'
    'RNCM'                                          = 'Nursing'
    'Social Worker'                                 = 'Medical Social Work'
    'SR. Graphic Designer'                          = 'Central Support'
    'SR. Vice President of Operations'              = 'Leadership'
    'Team Coordinator  / Schedular'                 = 'Team Coordinator'
    'Team Coordinator Supervisor'                   = 'Team Coordinator'
    'Team Director'                                 = 'Team Director'
    'Travel RN'                                     = 'Registered Nurse'
    'Travel Social Worker'                          = 'Medical Social Work'
    'Utilization Specialist'                        = 'Central Support'
    'Volunteer'                                     = 'Volunteer'
    'Volunteer Coordinator'                         = 'Volunteer'
    'VP of Business Development'                    = 'Business Development'
    'Warehouse Manager'                             = 'Central Support'
    'Patient Care Coordinator'                      = 'Admin'
    'Area Director of Business Development'         = 'Business Development'
    'Area Vice President of Business Development'   = 'Business Development'
    'Accountant'                                    = 'Finance'
    'Accounts Payable'                              = 'Finance'
    'IT Support Specialist'                         = 'Admin'
    'IT Support Technician'                         = 'Admin'
    'CNA Coordinator'                               = 'Health Aide'
    'Accounting / Invoice Coding Specialist'        = 'Finance'
}
function Get-Department([string]$role) {
    $k = ($role -replace '[^A-Za-z]', '').ToLower()
    if (-not $k) { return $null }
    foreach ($r in $Departments.Keys) { if ((($r -replace '[^A-Za-z]', '').ToLower()) -eq $k) { return $Departments[$r] } }
    return $null
}
$PrnJobTitles = @{ 'RNCM' = 'PRN RN Case Manager' }   # PRN in column G -> this title instead
function Get-JobTitle([string]$role, [string]$job) {
    $k = ($role -replace '[^A-Za-z]', '').ToLower()
    if (-not $k) { return $null }
    if ($job -match '(?i)\bPRN\b') { foreach ($p in $PrnJobTitles.Keys) { if ((($p -replace '[^A-Za-z]', '').ToLower()) -eq $k) { return $PrnJobTitles[$p] } } }
    foreach ($r in $JobTitles.Keys) { if ((($r -replace '[^A-Za-z]', '').ToLower()) -eq $k) { return $JobTitles[$r] } }
    return $null
}

function Find-User([string]$email) {
    # Try the sign-in name first, then the email address
    try {
        return Get-MgUser -UserId $email -Property Id, DisplayName, UserPrincipalName, MobilePhone, OfficeLocation, BusinessPhones, FaxNumber, StreetAddress, City, State, PostalCode, JobTitle, Department -ErrorAction Stop
    } catch {
        $safe = $email.Replace("'", "''")
        return Get-MgUser -Filter "mail eq '$safe'" -Property Id, DisplayName, UserPrincipalName, MobilePhone, OfficeLocation, BusinessPhones, FaxNumber, StreetAddress, City, State, PostalCode, JobTitle, Department |
               Select-Object -First 1
    }
}

# Managers whose email isn't simply First.Last@contoso.com.
# Left side = the name as it's typed in column H, right side = their email.
# To add someone, copy a line and change both parts.
$ManagerEmails = @{
    'Pat Lee'             = 'Pat.Morgan-Lee@contoso.com'
    'Pat Morgan-Lee'  = 'Pat.Morgan-Lee@contoso.com'
    'Sam Rivera'         = 'Sam.RiveraCruz@contoso.com'
    'Sam Rivera Cruz' = 'Sam.RiveraCruz@contoso.com'
    'Sam RiveraCruz'  = 'Sam.RiveraCruz@contoso.com'
}

$managerCache = @{}
function Find-Manager([string]$name) {
    # Listed in ManagerEmails -> that email; else First.Last@contoso.com; else an exact display-name match.
    # Spaces, hyphens and dots don't matter: "Pat Morgan - Lee" = "Pat Morgan-Lee" = "pat morganlee"
    $name = (($name -replace '\s*-\s*', '-') -replace '\s+', ' ').Trim()
    $key  = ($name -replace '[^A-Za-z]', '').ToLower()
    if ($managerCache.ContainsKey($key)) { return $managerCache[$key] }
    $found = $null

    foreach ($listed in $ManagerEmails.Keys) {
        if ((($listed -replace '[^A-Za-z]', '').ToLower()) -eq $key) {
            try { $found = Get-MgUser -UserId $ManagerEmails[$listed] -Property Id, DisplayName -ErrorAction Stop } catch { }
            $managerCache[$key] = $found
            return $found
        }
    }

    $guess = (($name -replace ' ', '.') + $Domain)
    try { $found = Get-MgUser -UserId $guess -Property Id, DisplayName -ErrorAction Stop } catch { }
    if (-not $found) {
        $safe = $name.Replace("'", "''")
        $hits = @(Get-MgUser -Filter "displayName eq '$safe'" -Property Id, DisplayName)
        if ($hits.Count -eq 1) { $found = $hits[0] }
    }
    $managerCache[$key] = $found
    return $found
}

# ---------------- groups ----------------
$script:AllGroups = $null
$script:ExoConnected = $false
function Get-AllGroups {
    if (-not $script:AllGroups) {
        $script:AllGroups = @(Get-MgGroup -All -Property Id, DisplayName, Mail, GroupTypes, MailEnabled, SecurityEnabled)
    }
    return $script:AllGroups
}
function NormName([string]$s) { (($s -replace '_SG$', '') -replace '[^A-Za-z]', '').ToLower() }
function Resolve-Group([string]$item) {
    # "Recruiting (Recruiting@contoso.com)" -> matched by email; otherwise by exact name
    $name = $item; $mail = $null
    if ($item -match '^(.*?)\s*\(([^()\s]+@[^()\s]+)\)$') { $name = $Matches[1].Trim(); $mail = $Matches[2] }
    $hits = @(Get-AllGroups | Where-Object { $_.DisplayName -eq $name })
    if ($mail) { $hits = @($hits | Where-Object { $_.Mail -eq $mail }) }
    if ($hits.Count -eq 1) { return @{ Group = $hits[0]; Label = $hits[0].DisplayName } }
    if ($hits.Count -eq 0) { return @{ Label = $item; Missing = 'no group with this name in 365 - check the spelling in Role Groups' } }
    return @{ Label = $item; Missing = 'more than one group has this name - add its email in Role Groups, e.g. Name (email)' }
}
# Branch codes whose 365 groups use a different code: sheet code = code in the group names,
# e.g. the sheet says RVT but the group is "All - Riverton (RVM)". Add more as  'SHEET' = 'GROUP'
$GroupCodeAliases = @{ 'RVT' = 'RVM'; 'SMT' = 'SUM'; 'SUMMIT' = 'SUM' }   # Summit: sheet SMT / Summit, group "All - Summit (SUM)"

function Find-BranchAll([string]$code) {
    if ($GroupCodeAliases.ContainsKey($code)) { $code = $GroupCodeAliases[$code] }
    $hits = @(Get-AllGroups | Where-Object { $_.DisplayName -match ('^All - .+ \(' + [regex]::Escape($code) + '\)$') -and $_.DisplayName -notmatch ' (Red|Blue) \(' })
    return ($hits | Sort-Object { $_.DisplayName.Length } | Select-Object -First 1)
}
function Find-CityGroup([string]$prefix, $allGroup, [string[]]$codes = @()) {
    # "<prefix> - <city>" (e.g. Nurses - Duluth), or "<prefix> - <code>" (e.g. Nurses - SMT / CNA - SMT for Summit)
    if ($allGroup.DisplayName -notmatch '^All - (.+?) \(([A-Z]{3})\)$') { return $null }
    $want = @((NormName $Matches[1]), (NormName $Matches[2])) + @($codes | Where-Object { $_ } | ForEach-Object { NormName $_ })
    foreach ($g in (Get-AllGroups)) {
        if ($g.DisplayName -match ('^' + $prefix + ' - (.+)$') -and $want -contains (NormName $Matches[1])) { return $g }
    }
    return $null
}
function StateName([string]$s) {
    switch -Regex (("" + $s).Trim()) { '^(MN|Minnesota)$' { 'Minnesota' } '^(WI|Wisconsin)$' { 'Wisconsin' } '^(FL|Florida)$' { 'Florida' } default { $null } }
}
function Get-TargetGroups($r) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($item in (("" + $r.RoleGroups) -split ',')) {
        if ($item.Trim()) { $list.Add((Resolve-Group $item.Trim())) }
    }
    $code = ("" + $r.BranchCode).Trim().ToUpper()
    # every name this branch goes by (e.g. SMT / SUMMIT / SUM), so "Nurses - SMT" is found whichever the sheet used
    $gc = if ($GroupCodeAliases.ContainsKey($code)) { $GroupCodeAliases[$code] } else { $code }
    $codes = @($code, $gc) + @($GroupCodeAliases.Keys | Where-Object { $GroupCodeAliases[$_] -eq $gc })
    $allG = $null
    if ($code -and ($r.AllBranch -eq 'Y' -or $r.NursesBranch -eq 'Y' -or $r.CNABranch -eq 'Y')) { $allG = Find-BranchAll $code }
    if ($r.AllBranch -eq 'Y') {
        if ($allG) { $list.Add(@{ Group = $allG; Label = $allG.DisplayName }) }
        elseif ($code) { $list.Add(@{ Label = "All - ($code)"; Missing = 'no All group for this branch code' }) }
    }
    # no Nurses / CNA group for the branch = they just get the main Nurses / CNA group from their role groups
    if ($r.NursesBranch -eq 'Y' -and $allG) { $g = Find-CityGroup 'Nurses' $allG $codes; if ($g) { $list.Add(@{ Group = $g; Label = $g.DisplayName }) } }
    if ($r.CNABranch -eq 'Y' -and $allG)    { $g = Find-CityGroup 'CNA' $allG $codes;    if ($g) { $list.Add(@{ Group = $g; Label = $g.DisplayName }) } }
    # HCC - Minnesota / Wisconsin / Florida; elsewhere an "HCC - <city>" group if there is one (e.g. HCC - Summit), otherwise just HCC
    if ($r.HCCState -eq 'Y') {
        $st = StateName $r.BranchState
        if ($st) { $list.Add((Resolve-Group "HCC - $st")) }
        else {
            if (-not $allG -and $code) { $allG = Find-BranchAll $code }
            if ($allG) { $g = Find-CityGroup 'HCC' $allG $codes; if ($g) { $list.Add(@{ Group = $g; Label = $g.DisplayName }) } }
        }
    }
    if ($r.HasPhone -eq 'Y') { $list.Add((Resolve-Group 'Contoso')) }
    $seen = @{}; $out = @()
    foreach ($t in $list) {
        $k = if ($t.Group) { $t.Group.Id } else { $t.Label }
        if (-not $seen.ContainsKey($k)) { $seen[$k] = $true; $out += $t }
    }
    return $out
}
function Is-ExchangeGroup($g) { $g.MailEnabled -and -not ($g.GroupTypes -contains 'Unified') }   # distribution list / mail-enabled security
function Connect-Exchange {
    if ($script:ExoConnected) { return }
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Host 'Installing the Exchange Online module (first time only)...' -ForegroundColor Cyan
        Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module ExchangeOnlineManagement
    Write-Host 'Signing in to Exchange Online (for distribution lists)...' -ForegroundColor Cyan
    if ($UseApp) { Connect-ExchangeOnline -AppId $AppId -CertificateThumbprint $CertThumbprint -Organization $Organization -ShowBanner:$false }
    else         { Connect-ExchangeOnline -ShowBanner:$false }
    $script:ExoConnected = $true
}

function Save-Results($rows, [string]$tag) {
    # In the Results folder; if that fails for any reason, the Windows temp folder
    $name = "{0}_{1}.csv" -f (Get-Date -Format 'yyyy-MM-dd_HHmm'), $tag
    foreach ($folder in @($ResultsFolder, (Join-Path $env:TEMP '365 Results'))) {
        try {
            [System.IO.Directory]::CreateDirectory($folder) | Out-Null
            $path = Join-Path $folder $name
            $rows | Export-Csv -LiteralPath $path -NoTypeInformation -ErrorAction Stop
            return $path
        } catch {
            Write-Host ("  Couldn't save results in {0}: {1}" -f $folder, $_.Exception.Message) -ForegroundColor DarkYellow
        }
    }
    return $null
}

try {
    # ---- 1. What's queued ----
    $files = @(Get-ChildItem -LiteralPath $queue -Filter '*.csv' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
    if ($files.Count -eq 0) { throw "Nothing queued in $queue. Run the PushMobilePhones macro in Excel first." }

    $people = [ordered]@{}                     # email -> row (newest wins)
    $noEmail = @()
    foreach ($f in $files) {
        foreach ($row in (Import-Csv -LiteralPath $f.FullName)) {
            $email = ("" + $row.Email).Trim()
            if ($email) { $people[$email.ToLower()] = $row } else { $noEmail += $row }
        }
    }
    $rows = @($people.Values) + $noEmail
    Write-Host ("Queued: {0} file(s), {1} person(s)" -f $files.Count, $rows.Count) -ForegroundColor Cyan
    foreach ($r in $rows) {
        Write-Host ("  {0} <{1}>  mobile {2}  manager {3}" -f $r.Name, $r.Email, $r.Phone, $r.Manager) -ForegroundColor Gray
        Write-Host ("      office '{0}'  phone {1}  fax {2}  address {3}, {4} {5} {6}" -f $r.Office, $r.OfficePhone, $r.Fax, $r.Street, $r.City, $r.State, $r.Zip) -ForegroundColor DarkGray
    }
    Write-Host ''

    # ---- 2. Test or live ----
    if ($Live) { $isTest = $false }
    elseif ($TestOnly) { $isTest = $true }
    else {
        $mode = Read-Host 'T = test run (changes nothing), L = live run, anything else = stop'
        if ($mode -match '^[Tt]') { $isTest = $true }
        elseif ($mode -match '^[Ll]') { $isTest = $false }
        else { throw 'Nothing was changed.' }
    }
    Write-Host ''
    if ($isTest) { Write-Host '=== TEST RUN - nothing will be changed ===' -ForegroundColor Yellow }
    else         { Write-Host '=== LIVE RUN - profiles will be updated ===' -ForegroundColor Red }
    Write-Host ''

    # ---- 3. Microsoft Graph (module installed once per Windows user) ----
    foreach ($mod in 'Microsoft.Graph.Users', 'Microsoft.Graph.Groups') {
        if (-not (Get-Module -ListAvailable -Name $mod)) {
            Write-Host "Installing $mod (first run only)..." -ForegroundColor Cyan
            Install-Module $mod -Scope CurrentUser -Force -AllowClobber
        }
        Import-Module $mod
    }
    if ($UseApp) {
        Write-Host 'Signing in to Microsoft 365 with the automation certificate...' -ForegroundColor Cyan
        Connect-MgGraph -ClientId $AppId -TenantId $TenantId -CertificateThumbprint $CertThumbprint -NoWelcome
    } else {
        Write-Host 'Signing in to Microsoft 365...' -ForegroundColor Cyan
        Connect-MgGraph -Scopes 'User.ReadWrite.All', 'GroupMember.ReadWrite.All', 'Group.Read.All' -NoWelcome
    }
    Write-Host ''

    # ---- 4. Each person ----
    $results = foreach ($r in $rows) {
        $email   = ("" + $r.Email).Trim()
        $mgrName = ("" + $r.Manager).Trim()
        $notes   = [ordered]@{}           # field -> what happened
        $old     = @{}
        $overall = ''

        if (-not $email) {
            $overall = 'Skipped - no email in column L'
        } else {
            try {
                $u = Find-User $email
                if (-not $u) {
                    $overall = 'Skipped - no Microsoft 365 account with this email'
                } else {
                    $changes = @{}

                    # -- Phone-type fields: Mobile (column Q), Office phone and Fax (branch, or MET) --
                    foreach ($f in @(
                        @{ Label = 'Mobile';       Raw = $r.Phone;       Current = $u.MobilePhone;                                    Prop = 'mobilePhone' },
                        @{ Label = 'Office phone'; Raw = $r.OfficePhone; Current = (@($u.BusinessPhones) | Select-Object -First 1); Prop = 'businessPhones' },
                        @{ Label = 'Fax';          Raw = $r.Fax;         Current = $u.FaxNumber;                                      Prop = 'faxNumber' })) {
                        $raw = ("" + $f.Raw).Trim()
                        $old[$f.Label] = $f.Current
                        if (-not $raw) { $notes[$f.Label] = '-'; continue }
                        $want = Format-Phone $raw
                        if (-not $want)                                { $notes[$f.Label] = "not a 10-digit number ('$raw')" }
                        elseif (("" + $f.Current).Trim() -eq $want)   { $notes[$f.Label] = 'already set' }
                        else {
                            if ($f.Prop -eq 'businessPhones') { $changes[$f.Prop] = @($want) } else { $changes[$f.Prop] = $want }
                            $notes[$f.Label] = $want
                        }
                    }

                    # -- Location text fields from the locations sheet --
                    foreach ($f in @(
                        @{ Label = 'Office'; Raw = $r.Office; Current = $u.OfficeLocation; Prop = 'officeLocation' },
                        @{ Label = 'Street'; Raw = $r.Street; Current = $u.StreetAddress;  Prop = 'streetAddress' },
                        @{ Label = 'City';   Raw = $r.City;   Current = $u.City;           Prop = 'city' },
                        @{ Label = 'State';  Raw = $r.State;  Current = $u.State;          Prop = 'state' },
                        @{ Label = 'Zip';    Raw = $r.Zip;    Current = $u.PostalCode;     Prop = 'postalCode' })) {
                        $want = ("" + $f.Raw).Trim()
                        $old[$f.Label] = $f.Current
                        if (-not $want) { $notes[$f.Label] = '-'; continue }
                        if (("" + $f.Current).Trim() -eq $want) { $notes[$f.Label] = 'already set' }
                        else { $changes[$f.Prop] = $want; $notes[$f.Label] = $want }
                    }

                    # -- Job title: only when Okta left it empty --
                    $old['Job title'] = $u.JobTitle
                    if (("" + $u.JobTitle).Trim()) { $notes['Job title'] = 'already set' }
                    else {
                        $t = Get-JobTitle ("" + $r.Role) ("" + $r.Job)
                        if ($t) { $changes['jobTitle'] = $t; $notes['Job title'] = $t }
                        else    { $notes['Job title'] = $(if ($r.Job) { "empty - no 365 title for '$($r.Job)', set by hand" } else { '-' }) }
                    }

                    # -- Department (the one current staff in the role have): only when Okta left it empty --
                    $old['Department'] = $u.Department
                    if (("" + $u.Department).Trim()) { $notes['Department'] = 'already set' }
                    else {
                        $dp = Get-Department ("" + $r.Role)
                        if ($dp) { $changes['department'] = $dp; $notes['Department'] = $dp }
                        else     { $notes['Department'] = $(if ($r.Role) { "empty - no department listed for '$($r.Role)', set by hand" } else { '-' }) }
                    }

                    # -- Apply all profile changes in one update --
                    if ($changes.Count -gt 0) {
                        if (-not $isTest) { Update-MgUser -UserId $u.Id -BodyParameter $changes }
                        foreach ($k in @($notes.Keys)) {
                            if ($notes[$k] -notin @('-', 'already set') -and $notes[$k] -notlike 'not a 10-digit*' -and $notes[$k] -notlike 'empty - *') {
                                $notes[$k] = $(if ($isTest) { "would set $($notes[$k])" } else { "set $($notes[$k])" })
                            }
                        }
                    }

                    # -- Manager (if the cell lists several, e.g. "Pat Lee / Chris Park", the first is used) --
                    $notes['Manager'] = '-'
                    if ($mgrName) {
                        $first = (($mgrName -split '\s*(?:/|&|,|\band\b)\s*') | Where-Object { $_.Trim() } | Select-Object -First 1)
                        $first = ("" + $first).Trim()
                        $m = Find-Manager $first
                        if (-not $m) {
                            $notes['Manager'] = "no account found for '$first' - add them to ManagerEmails at the top of the script"
                        } else {
                            $cur = $null
                            try { $cur = Get-MgUserManager -UserId $u.Id -ErrorAction Stop } catch { }
                            if ($cur) { $old['Manager'] = '' + $cur.AdditionalProperties['displayName'] }
                            if ($cur -and $cur.Id -eq $m.Id) { $notes['Manager'] = 'already set' }
                            elseif ($isTest)                 { $notes['Manager'] = "would set $($m.DisplayName)" }
                            else {
                                Set-MgUserManagerByRef -UserId $u.Id -BodyParameter @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($m.Id)" }
                                $notes['Manager'] = "set $($m.DisplayName)"
                            }
                        }
                    }

                    # -- Groups: role groups + branch / state groups the role allows + Contoso with a phone (only ever added) --
                    $glines = @()
                    if ($r.RoleNote) { $glines += ("" + $r.RoleNote) }
                    $targets = @(Get-TargetGroups $r)
                    if ($targets.Count -gt 0) {
                        $mine = @{}
                        Get-MgUserMemberOf -UserId $u.Id -All | ForEach-Object { $mine[$_.Id] = $true }
                        foreach ($t in $targets) {
                            if ($t.Missing) { $glines += "$($t.Label): $($t.Missing)"; continue }
                            $g = $t.Group
                            if ($mine.ContainsKey($g.Id))                   { $glines += "$($g.DisplayName): already in"; continue }
                            if ($g.GroupTypes -contains 'DynamicMembership') { $glines += "$($g.DisplayName): fills itself (automatic)"; continue }
                            if ($isTest)                                     { $glines += "$($g.DisplayName): would add"; continue }
                            try {
                                if (Is-ExchangeGroup $g) {
                                    Connect-Exchange
                                    Add-DistributionGroupMember -Identity $g.Mail -Member $u.UserPrincipalName -BypassSecurityGroupManagerCheck -ErrorAction Stop
                                } else {
                                    New-MgGroupMember -GroupId $g.Id -DirectoryObjectId $u.Id -ErrorAction Stop
                                }
                                $glines += "$($g.DisplayName): added"
                            } catch {
                                $em = ($_.Exception.Message -split "`n")[0]
                                if ($em -match 'already a member|already exist') { $glines += "$($g.DisplayName): already in"; continue }
                                if ($em -match "couldn't be found|could not be found") { $em += ' (a brand-new mailbox can take a while - run again later)' }
                                $glines += "$($g.DisplayName): ERROR - $em"
                            }
                        }
                    }
                    $notes['Groups'] = if ($glines.Count) { $glines -join '; ' } else { '-' }
                }
            } catch {
                $msg = ($_.Exception.Message -split "`n")[0]
                if ($msg -match 'Insufficient privileges|Authorization_RequestDenied') {
                    $msg = 'not allowed - this account may be an admin, or you need User Administrator'
                }
                $overall = 'Error - ' + $msg
            }
        }

        if (-not $overall) {
            $all = ($notes.Values -join ' | ')
            if     ($all -match 'not a 10-digit|no account|more than one|ERROR|no group with|no All group|not in Role Groups|no 365 title') { $overall = 'Check' }
            elseif ($all -match '(^|\| )set |: added')                     { $overall = 'Updated' }
            elseif ($all -match 'would set|would add')                     { $overall = 'Would update' }
            else                                                           { $overall = 'No change needed' }
        }

        $color = switch -Wildcard ($overall) { 'Updated' {'Green'} 'Would update' {'Yellow'} 'No change needed' {'Gray'} default {'Red'} }
        Write-Host ('{0}  [{1}]' -f $r.Name, $overall) -ForegroundColor $color
        foreach ($k in $notes.Keys) {
            if ($notes[$k] -eq '-') { continue }
            if ($k -eq 'Groups') {
                Write-Host '    Groups:' -ForegroundColor $color
                foreach ($gl in ($notes[$k] -split '; ')) { Write-Host ('        ' + $gl) -ForegroundColor $color }
            } else { Write-Host ('    {0,-13} {1}' -f ($k + ':'), $notes[$k]) -ForegroundColor $color }
        }

        $row = [ordered]@{
            Date   = (Get-Date -Format 'MM/dd/yyyy h:mm tt')
            RunBy  = $env:USERNAME
            Mode   = if ($isTest) { 'TEST' } else { 'LIVE' }
            Name   = $r.Name
            Email  = $email
            Result = $overall
        }
        foreach ($k in @('Mobile', 'Manager', 'Job title', 'Department', 'Office', 'Office phone', 'Fax', 'Street', 'City', 'State', 'Zip')) {
            $row[$k] = $notes[$k]
            $row["Old $k"] = $old[$k]
        }
        $row['Role']   = $r.Role
        $row['Groups'] = $notes['Groups']
        [pscustomobject]$row
    }

    # ---- 5. Summary + results file ----
    Write-Host ''
    $results | Group-Object Result | ForEach-Object { Write-Host ('  {0}: {1}' -f $_.Name, $_.Count) }
    $saved = Save-Results $results $(if ($isTest) { 'TEST' } else { 'LIVE' })
    Write-Host ''
    if ($saved) { Write-Host "Results saved to: $saved" -ForegroundColor Cyan }
    else        { Write-Host 'Results could not be saved to a file (see the lines above).' -ForegroundColor Red }

    # ---- 6. Clear the queue after a live run (kept after a test so the live run can follow) ----
    if (-not $isTest) {
        $left = 0
        foreach ($f in $files) {
            try { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop }
            catch {
                $left++
                Write-Host ("Couldn't remove {0} from the queue ({1}) - delete it by hand so it isn't sent again." -f $f.FullName, $_.Exception.Message) -ForegroundColor DarkYellow
            }
        }
        if ($left -eq 0) { Write-Host 'Queue cleared.' -ForegroundColor Cyan }
        else             { Write-Host ("{0} queued file(s) still need deleting by hand (paths above)." -f $left) -ForegroundColor DarkYellow }
    } else {
        Write-Host 'Queue kept - run again and choose L to apply these changes.' -ForegroundColor Yellow
    }
}
catch {
    Write-Host ''
    Write-Host ('Stopped: ' + $_.Exception.Message) -ForegroundColor Red
}
finally {
    if ($script:ExoConnected) { try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch { } }
    # No Disconnect-MgGraph on purpose: staying signed in lets the next run reuse the sign-in.
    Write-Host ''
    Read-Host 'Press Enter to close'
}
