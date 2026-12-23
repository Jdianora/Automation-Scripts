<#
  Get-ZendeskSetup.ps1  -  READ-ONLY. It changes nothing in Zendesk.

  Exports what the device-agreement automation needs to know about your Zendesk:
    - ticket forms (to find the right New Hire form)
    - ticket fields, with every dropdown option (Department, Employee Home Branch,
      Where should equipment be shipped, Equipment, the device fields, the DocuSign checkbox)
    - macros (to find "IT Device Agreement Form - New Hire")
    - triggers that mention DocuSign (to see how the agreement is sent)
    - the full history of ONE ticket you set up by hand, so the automation can repeat
      your exact steps, including the phone -> Pending -> tablet -> DocuSign workaround

  Usage (from the 365 Automation folder):
    .\Get-ZendeskSetup.ps1 -Ticket 12345

  The first run asks for your Zendesk subdomain, sign-in email and API token, and saves them
  encrypted for your Windows account only (zendesk.cred). Nothing secret goes in the export.
#>
param([Parameter(Mandatory = $true)][long]$Ticket)
$ErrorActionPreference = 'Stop'

$here     = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$credFile = Join-Path $here 'zendesk.cred'
$outDir   = Join-Path $here 'Zendesk Setup'
[IO.Directory]::CreateDirectory($outDir) | Out-Null

try {
    # ---- sign-in details (saved once, encrypted with Windows DPAPI) ----
    if (Test-Path -LiteralPath $credFile) {
        $c = Import-Clixml -LiteralPath $credFile
    } else {
        $sub   = (Read-Host 'Zendesk subdomain (the part before .zendesk.com)').Trim()
        $email = (Read-Host 'Your Zendesk sign-in email').Trim()
        $tok   = Read-Host 'Zendesk API token' -AsSecureString
        $c = [pscustomobject]@{ Subdomain = $sub; Email = $email; Token = $tok }
        $c | Export-Clixml -LiteralPath $credFile
        Write-Host "Saved, encrypted for your Windows account only: $credFile" -ForegroundColor DarkGray
    }
    $bstr  = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($c.Token)
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    $headers = @{ Authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("$($c.Email)/token:$plain")) }
    $base = "https://$($c.Subdomain).zendesk.com/api/v2"

    function ZGet([string]$path, [string]$key) {
        $uri = if ($path -like 'http*') { $path } else { "$base/$path" }
        if (-not $key) { return Invoke-RestMethod -Uri $uri -Headers $headers -Method Get }
        $all = @()
        while ($uri) {
            $r = Invoke-RestMethod -Uri $uri -Headers $headers -Method Get
            $all += @($r.$key)
            $uri = $r.next_page
        }
        return $all
    }

    Write-Host 'Reading ticket fields...' -ForegroundColor Cyan
    $fields = @(ZGet 'ticket_fields.json' 'ticket_fields')
    $fieldName = @{}
    foreach ($f in $fields) { $fieldName["$($f.id)"] = $f.title }
    $fields | ForEach-Object {
        [pscustomobject]@{
            Id       = $_.id
            Title    = $_.title
            Type     = $_.type
            Active   = $_.active
            Required = $_.required
            Options  = (@($_.custom_field_options) | ForEach-Object { "$($_.name) = $($_.value)" }) -join ' | '
        }
    } | Export-Csv -LiteralPath (Join-Path $outDir 'Fields.csv') -NoTypeInformation

    Write-Host 'Reading ticket forms...' -ForegroundColor Cyan
    $forms = @(ZGet 'ticket_forms.json' 'ticket_forms')
    $forms | ForEach-Object {
        [pscustomobject]@{
            Id     = $_.id
            Name   = $_.name
            Active = $_.active
            Fields = (@($_.ticket_field_ids) | ForEach-Object { $t = $fieldName["$_"]; if ($t) { $t } else { $_ } }) -join ' | '
        }
    } | Export-Csv -LiteralPath (Join-Path $outDir 'Forms.csv') -NoTypeInformation

    Write-Host 'Reading macros...' -ForegroundColor Cyan
    $macros = @(ZGet 'macros.json?per_page=100' 'macros')
    $macros | ForEach-Object {
        [pscustomobject]@{
            Id      = $_.id
            Title   = $_.title
            Active  = $_.active
            Actions = (@($_.actions) | ForEach-Object {
                          $fn = if ($_.field -match '^custom_fields_(\d+)$' -and $fieldName[$Matches[1]]) { $fieldName[$Matches[1]] } else { $_.field }
                          $v  = ($(@($_.value) -join ', '))
                          if ($v.Length -gt 120) { $v = $v.Substring(0, 120) + '...' }
                          "$fn = $v"
                      }) -join ' | '
        }
    } | Export-Csv -LiteralPath (Join-Path $outDir 'Macros.csv') -NoTypeInformation

    Write-Host 'Reading DocuSign triggers...' -ForegroundColor Cyan
    $triggers = @(ZGet 'triggers.json?per_page=100' 'triggers')
    $ds = @($triggers | Where-Object { ($_ | ConvertTo-Json -Depth 12) -match '(?i)docusign' })
    $ds | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $outDir 'DocuSign Triggers.json') -Encoding UTF8

    Write-Host "Reading ticket #$Ticket and its history..." -ForegroundColor Cyan
    $t = (ZGet "tickets/$Ticket.json").ticket
    $formName = ($forms | Where-Object { $_.id -eq $t.ticket_form_id } | Select-Object -First 1).name
    $audits = @(ZGet "tickets/$Ticket/audits.json" 'audits')
    $rows = foreach ($a in $audits) {
        foreach ($e in @($a.events)) {
            $fn = "$($e.field_name)"
            if ($fn -match '^\d+$' -and $fieldName[$fn]) { $fn = $fieldName[$fn] }
            $to = if ($e.type -eq 'Comment') { ("" + $e.body) } else { (@($e.value) -join ', ') }
            if ($to.Length -gt 300) { $to = $to.Substring(0, 300) + '...' }
            [pscustomobject]@{
                When     = $a.created_at
                AuditId  = $a.id
                Via      = $a.via.channel
                Event    = $e.type
                Field    = $fn
                From     = (@($e.previous_value) -join ', ')
                To       = $to
            }
        }
    }
    $rows | Export-Csv -LiteralPath (Join-Path $outDir "Ticket $Ticket History.csv") -NoTypeInformation
    [pscustomobject]@{
        Ticket   = $t.id
        Subject  = $t.subject
        Status   = $t.status
        Form     = $formName
        FormId   = $t.ticket_form_id
        Created  = $t.created_at
        Fields   = (@($t.custom_fields) | Where-Object { $_.value } | ForEach-Object { "$($fieldName["$($_.id)"]) = $(@($_.value) -join ', ')" }) -join ' | '
    } | Export-Csv -LiteralPath (Join-Path $outDir "Ticket $Ticket.csv") -NoTypeInformation

    Write-Host ''
    Write-Host ("Done: {0} fields, {1} forms, {2} macros, {3} DocuSign triggers, {4} history events" -f $fields.Count, $forms.Count, $macros.Count, $ds.Count, @($rows).Count) -ForegroundColor Green
    Write-Host "Saved in: $outDir" -ForegroundColor Green
    Write-Host 'Upload the files in that folder (they contain no passwords or tokens).'
}
catch {
    $msg = $_.Exception.Message
    if ($msg -match '401') { $msg += "`n  -> Sign-in failed. Check the email/token, then delete zendesk.cred and run again." }
    if ($msg -match '403') { $msg += "`n  -> Your Zendesk role can't read this. An admin role is needed for forms, fields, macros and triggers." }
    if ($msg -match '404') { $msg += "`n  -> Not found. Check the subdomain and the ticket number." }
    Write-Host "Stopped: $msg" -ForegroundColor Red
}
finally { Write-Host ''; Read-Host 'Press Enter to close' }
