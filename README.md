# IT Onboarding & Device Lifecycle Automations

PowerShell and VBA automations I built to take the repetitive work out of IT onboarding, offboarding and device tracking for a multi-branch healthcare organization (~1,900 tracked devices, 15–20 new hires a week).

> **Showcase copy.** All company details have been replaced with placeholders: the company is "Contoso Health", the domain is `contoso.com`, and branch codes, people, phone numbers and file locations are fictional. No real data, spreadsheets or credentials are included. The scripts are shown as built and won't run without a matching Microsoft 365 tenant and workbooks.

## What's here

| Script | What it does |
|---|---|
| [`Offboard-User.ps1`](scripts/Offboard-User.ps1) | End-to-end offboarding: blocks sign-in, resets the password, cancels and declines meetings, converts the mailbox to shared (with optional forwarding), clears the profile, removes licenses and groups, handles litigation hold, logs to the termination sheet, updates the asset tracker and posts the equipment request in the branch Teams chat. Sends an HTML summary and checklist email. |
| [`Leave-User.ps1`](scripts/Leave-User.ps1) | Leave of absence in both directions from one menu. Going on leave: blocks sign-in (password unchanged), optionally forwards email to the manager, and records the phone forwarding / line suspension choice. It saves a leave record so returning puts back exactly what was changed: unblock, remove or restore forwarding, plus a reverse checklist (Okta, software, Knox lock/unlock, phone line). Emails a summary each time. |
| [`Sync-Devices.ps1`](scripts/Sync-Devices.ps1) | Keeps the asset tracker accurate as devices go out and come back. Assigns new hire and replacement devices by start date, scans returned devices back in (with a Lit Hold alert path), and lists devices still enrolled in Knox that aren't in use. |
| [`Set-MobilePhones.ps1`](scripts/Set-MobilePhones.ps1) | New hire Microsoft 365 setup from the onboarding sheet: phone numbers, office address, job title, department, manager and role-based group membership. |
| [`Send-NewHirePackets.ps1`](scripts/Send-NewHirePackets.ps1) | Sends each week's orientation packets to the right branch Teams chats. |
| [`Get-RoleGroups.ps1`](scripts/Get-RoleGroups.ps1) | Builds the role-to-group mapping used by the 365 setup script. |
| [`Get-ZendeskSetup.ps1`](scripts/Get-ZendeskSetup.ps1) | Exports helpdesk configuration for review (credentials stay encrypted locally). |
| [`FillPDFForm.bas`](scripts/FillPDFForm.bas) | Excel VBA: builds each new hire's orientation packet PDF, checking the right software and equipment boxes for their role. |
| [`AssetSync.bas`](scripts/AssetSync.bas), [`ApplyTrackerChanges.bas`](scripts/ApplyTrackerChanges.bas) | Excel VBA: earlier macro versions of the tracker sync, plus a reviewed "change file" applier for bulk tracker fixes. |
| [`PhoneSync.bas`](scripts/PhoneSync.bas), [`PacketsToTeams.bas`](scripts/PacketsToTeams.bas) | Excel VBA helpers for phone assignments and packet send-out. |
| `*.cmd` | One-click launchers (normal and TEST / dry-run). |

## Design choices worth noting

- **No Excel dependency in the PowerShell scripts.** `.xlsx`, `.xlsm` and `.ods` files are read straight from their zip/XML. The live tracker is edited cell by cell through the Microsoft Graph workbook API, so it works while others have the file open (no more `423 Locked`).
- **Sign-in without the Graph SDK.** Graph calls use MSAL (loaded with the ExchangeOnlineManagement module) with WAM/broker sign-in and a browser fallback. This avoids the assembly conflicts between the Graph and Exchange modules.
- **Review before write.** Every change is shown old → new and nothing is saved until it's confirmed. There's a TEST launcher for dry runs.
- **Safe by default.** Only devices in the right status are changed. Litigation-hold devices are never wiped, reassigned or unenrolled. Anything unexpected is asked about, with No as the default.
- **Exact matching.** IMEIs must match exactly. A 14-digit IMEI (as some MDM consoles report) is completed with its Luhn check digit, never guessed.
- **Audit trail.** Every run writes a CSV log and a custody log line per device, and emails an HTML summary to the team.
- **Version stamps.** Each script prints its version, so out-of-date copies are easy to spot.

## Tech

PowerShell 5.1 · Microsoft Graph (users, groups, mail, calendars, Teams chats, SharePoint/OneDrive files, Excel workbook API) · Exchange Online · MSAL / WAM · Excel VBA · Samsung Knox Manage exports · Microsoft Intune

## Impact (estimated)

- **Offboarding:** about 15–25 minutes saved per termination.
- **Leave of absence:** a consistent, reversible process. Going on leave and returning each take a couple of minutes, with nothing forgotten on the way back.
- **Device sync:** about 2–3.5 hours a week saved on tracker updates and Knox checks.
- **Orientation packets:** about 2–3 hours a week.
- **Tracker accuracy:** a one-time audit found 170+ mismatches between the tracker and MDM. The sync script is built to keep that from building up again.
