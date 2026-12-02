<#
.SYNOPSIS
    Read-only Exchange Online & Entra ID audit for the April 2027 EWS shutdown. (v1.0.2)
.DESCRIPTION
    Audits Exchange Online organization EWS settings (EwsEnabled, EwsAllowedAppIDs, legacy
    EwsApplicationAccessPolicy), finds every app that can or does use EWS, and outputs an
    executive HTML dashboard, a CSV inventory, and a JSON snapshot.

    An app is included when any of these is true:
      - It holds the full_access_as_app application permission (dc890d15-9560-4a4c-9b7f-a736ec74ec40)
      - It holds a delegated EWS.AccessAsUser.All grant (Exchange Online or Microsoft Graph resource)
      - It holds the Exchange RBAC for Applications role "Application EWS.AccessAsApp"
      - Its AppID is on EWSAllowedAppIDs
      - It appears in the Microsoft 365 admin center EWS usage report (-UsageReportCsvPath)

    100% READ-ONLY. Makes zero tenant modifications.

    Permissions: a read-only Entra role (Directory Readers or Global Reader) and a read-only
    Exchange role (Global Reader or View-Only Organization Management). Microsoft Graph
    PowerShell asks for one scope, Directory.Read.All, which an admin must consent to once
    per tenant if it hasn't been already.
.PARAMETER OutputDir
    Directory where HTML, CSV, and JSON reports will be written. Default: .\EWS-Audit-Output
.PARAMETER UsageReportCsvPath
    Path to the EWS usage report exported from the Microsoft 365 admin center
    (Reports > Usage > Exchange > EWS usage > Export). Pick the 90-day period.
    Strongly recommended: without it, apps that call EWS without a standing grant
    (including Microsoft's own apps) can't be detected.
.PARAMETER IncludeMailboxOverrides
    Switch to query Get-CASMailbox for mailbox-level EwsEnabled overrides (slower on large tenants).
.PARAMETER DemoMode
    Generates a full sample report using realistic mock tenant data without connecting to M365.
.EXAMPLE
    .\Invoke-EwsTenantAudit.ps1 -UsageReportCsvPath .\EWSUsageReport.csv -OutputDir .\Reports
.EXAMPLE
    .\Invoke-EwsTenantAudit.ps1 -UsageReportCsvPath .\EWSUsageReport.csv -IncludeMailboxOverrides
.EXAMPLE
    .\Invoke-EwsTenantAudit.ps1 -DemoMode
#>

[CmdletBinding()]
param(
    [string]$OutputDir = ".\EWS-Audit-Output",
    [string]$UsageReportCsvPath = "",
    [switch]$IncludeMailboxOverrides,
    [switch]$DemoMode
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ScriptVersion           = "1.0.2"
$ExoResourceAppId        = "00000002-0000-0ff1-ce00-000000000000" # Office 365 Exchange Online
$GraphResourceAppId      = "00000003-0000-0000-c000-000000000000" # Microsoft Graph
$EwsFullAccessAppRoleId  = "dc890d15-9560-4a4c-9b7f-a736ec74ec40" # full_access_as_app
$EwsDelegatedScopeName   = "EWS.AccessAsUser.All"
$EwsRbacRoleName         = "Application EWS.AccessAsApp"
$MicrosoftOwnerTenantIds = @("f8cdef31-a31e-4b4a-93e4-5f571e91255a", "72f988bf-86f1-41af-91ab-2d7cd011db47")
$ShutdownDate            = Get-Date "2027-04-01"
$DaysRemaining           = [math]::Max(0, [int][math]::Ceiling(($ShutdownDate - (Get-Date)).TotalDays))
$Timestamp               = Get-Date -Format "yyyyMMdd-HHmmss"

# AppIDs that commonly show up in EWS usage reports. Used to name apps that have no service principal.
$KnownApps = @{
    "00000002-0000-0ff1-ce00-000000000000" = @{ Name = "Office 365 Exchange Online"; Publisher = "Microsoft"; Microsoft = $true }
    "00000003-0000-0ff1-ce00-000000000000" = @{ Name = "Office 365 SharePoint Online"; Publisher = "Microsoft"; Microsoft = $true }
    "1fec8e78-bce4-4aaf-ab1b-5451cc387264" = @{ Name = "Microsoft Teams"; Publisher = "Microsoft"; Microsoft = $true }
    "5e3ce6c0-2b1f-4285-8d4b-75ee78787346" = @{ Name = "Microsoft Teams Web Client"; Publisher = "Microsoft"; Microsoft = $true }
    "d3590ed6-52b3-4102-aeff-aad2292ab01c" = @{ Name = "Microsoft Office"; Publisher = "Microsoft"; Microsoft = $true }
    "5d661950-3475-41cd-a2c3-d671a3162bc1" = @{ Name = "Microsoft Outlook"; Publisher = "Microsoft"; Microsoft = $true }
    "f8d98a96-0999-43f5-8af3-69971c7bb423" = @{ Name = "iOS Accounts (Apple Mail on iOS and macOS)"; Publisher = "Apple"; Microsoft = $false }
}

if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

function Write-Banner {
    param([string]$Message)
    Write-Host "`n============================================================" -ForegroundColor Cyan
    Write-Host " $Message" -ForegroundColor White
    Write-Host "============================================================" -ForegroundColor Cyan
}

function Get-PropValue {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function ConvertTo-CallCount {
    param($Value)
    $digits = ([string]$Value) -replace "[^0-9]", ""
    if ($digits) { return [int64]$digits }
    return [int64]0
}

Write-Banner "Exchange Online EWS Shutdown Audit v$ScriptVersion (Read-Only) | $DaysRemaining days until April 1, 2027"

$TenantName              = "UnknownTenant"
$OrgEwsEnabled           = $null
$OrgAppAccessPolicy      = "None"
$OrgEwsAllowList         = @()
$OrgEwsBlockList         = @()
$AllowedAppIds           = @()
$Inventory               = [System.Collections.Generic.List[PSCustomObject]]::new()
$MailboxOverrideCount    = 0
$MailboxOverrides        = @()
$UsageLoaded             = $false
$UsageAppCount           = 0
$AuditNotes              = [System.Collections.Generic.List[string]]::new()

if ($DemoMode) {
    Write-Host "[DEMO MODE] Generating sample executive report without connecting to Microsoft 365..." -ForegroundColor Yellow
    $TenantName         = "contoso-demo.onmicrosoft.com"
    $OrgEwsEnabled      = $true
    $OrgAppAccessPolicy = "None"
    $UsageLoaded        = $true
    $UsageAppCount      = 4
    $AllowedAppIds      = @(
        "19eddf46-2f40-47aa-b9d8-a369f0c97547",
        "8c59ead7-d703-4a27-9e55-c96a0054c8d2",
        "d94e2c11-44af-40b2-9c88-001122334455"
    )
    $demoRows = @(
        [PSCustomObject]@{
            AppDisplayName    = "Legacy CRM Email Sync"
            AppId             = "19eddf46-2f40-47aa-b9d8-a369f0c97547"
            PermissionType    = "Application (full_access_as_app)"
            Publisher         = "Third-Party CRM Vendor"
            OnEwsAllowList    = "Yes"
            UsageCalls        = 48210
            LastEwsActivity   = "2026-11-27"
            SoapActions       = "FindItem, GetItem, SyncFolderItems"
            RiskLevel         = "CRITICAL"
            RecommendedAction = "Allowed, app-only EWS access that is in active use. Ask the vendor for its Microsoft Graph version and move to it before April 2027, scoped with Exchange RBAC for Applications."
        },
        [PSCustomObject]@{
            AppDisplayName    = "M365 Mailbox Backup Service"
            AppId             = "8c59ead7-d703-4a27-9e55-c96a0054c8d2"
            PermissionType    = "Application (full_access_as_app)"
            Publisher         = "Backup Vendor Inc."
            OnEwsAllowList    = "Yes"
            UsageCalls        = 194500
            LastEwsActivity   = "2026-11-28"
            SoapActions       = "ExportItems, SyncFolderHierarchy"
            RiskLevel         = "CRITICAL"
            RecommendedAction = "Allowed, app-only EWS access that is in active use. Ask the vendor for its Microsoft Graph version and move to it before April 2027, scoped with Exchange RBAC for Applications."
        },
        [PSCustomObject]@{
            AppDisplayName    = "Microsoft Office"
            AppId             = "d3590ed6-52b3-4102-aeff-aad2292ab01c"
            PermissionType    = "Usage report only (no EWS grant; first-party or pre-authorized app)"
            Publisher         = "Microsoft"
            OnEwsAllowList    = "No"
            UsageCalls        = 1200
            LastEwsActivity   = "2026-11-26"
            SoapActions       = "GetUserAvailability"
            RiskLevel         = "CRITICAL"
            RecommendedAction = "Called EWS recently but is NOT on EWSAllowedAppIDs, so its EWS requests are being blocked. If users still need it, add it with Update-EwsAllowListSafe.ps1 -Action Add. Microsoft first-party app: Microsoft is removing EWS from its own apps, so keeping it updated is usually the long-term fix."
        },
        [PSCustomObject]@{
            AppDisplayName    = "Internal Invoice Parser (Python)"
            AppId             = "4a2f7b90-1c8e-4c11-9a44-8899aabbccdd"
            PermissionType    = "Application (full_access_as_app)"
            Publisher         = "Internal / Unverified"
            OnEwsAllowList    = "No"
            UsageCalls        = 0
            LastEwsActivity   = ""
            SoapActions       = ""
            RiskLevel         = "HIGH"
            RecommendedAction = "Standing tenant-wide EWS permission, not on the allow list and no calls in the usage report. If retired, remove the permission. If not, scan its code with scan_ews_codebase.py and move it to Graph."
        },
        [PSCustomObject]@{
            AppDisplayName    = "Room Display Kiosk Sync"
            AppId             = "77a1c3d4-9e02-4f10-8123-556677889900"
            PermissionType    = "Delegated (EXO EWS.AccessAsUser.All)"
            Publisher         = "AV Hardware Vendor"
            OnEwsAllowList    = "No"
            UsageCalls        = 0
            LastEwsActivity   = ""
            SoapActions       = ""
            RiskLevel         = "MEDIUM"
            RecommendedAction = "Delegated EWS permission granted, but not on the allow list and no calls in the usage report. If unused, revoke the EWS.AccessAsUser.All grant."
        },
        [PSCustomObject]@{
            AppDisplayName    = "[Not found in Entra ID]"
            AppId             = "d94e2c11-44af-40b2-9c88-001122334455"
            PermissionType    = "AllowList entry only"
            Publisher         = "Unknown"
            OnEwsAllowList    = "Yes"
            UsageCalls        = 0
            LastEwsActivity   = ""
            SoapActions       = ""
            RiskLevel         = "LOW"
            RecommendedAction = "AppID not found in Entra ID and no calls in the usage report. Safe candidate to remove from EWSAllowedAppIDs (Update-EwsAllowListSafe.ps1 -Action Remove)."
        }
    )
    foreach ($r in $demoRows) { $Inventory.Add($r) }
    $MailboxOverrideCount = 4
}
else {
    $requiredModules = @("ExchangeOnlineManagement", "Microsoft.Graph.Applications", "Microsoft.Graph.Identity.SignIns")
    foreach ($mod in $requiredModules) {
        if (-not (Get-Module -ListAvailable -Name $mod)) {
            throw "Required PowerShell module '$mod' is not installed. Run: Install-Module $mod -Scope CurrentUser"
        }
    }

    if ($UsageReportCsvPath -and -not (Test-Path $UsageReportCsvPath)) {
        throw "Usage report not found: $UsageReportCsvPath"
    }

    Write-Host "[1/6] Checking Exchange Online connection..." -ForegroundColor Green
    $exoConn = Get-ConnectionInformation -ErrorAction SilentlyContinue
    if (-not $exoConn) {
        Connect-ExchangeOnline -ShowBanner:$false
    }
    $orgConfig = Get-OrganizationConfig -RetrieveEwsOperationAccessPolicy
    $TenantName         = $orgConfig.Name
    $OrgEwsEnabled      = Get-PropValue $orgConfig "EwsEnabled"
    $policy             = Get-PropValue $orgConfig "EwsApplicationAccessPolicy"
    $OrgAppAccessPolicy = if ($policy) { [string]$policy } else { "None" }
    $OrgEwsAllowList    = @(Get-PropValue $orgConfig "EwsAllowList" | Where-Object { $_ })
    $OrgEwsBlockList    = @(Get-PropValue $orgConfig "EwsBlockList" | Where-Object { $_ })

    $rawAllowed = Get-PropValue $orgConfig "EwsAllowedAppIDs"
    if ($rawAllowed) {
        $AllowedAppIds = @($rawAllowed -split "," | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ } | Select-Object -Unique)
    }

    Write-Host "[2/6] Checking Microsoft Graph connection (read-only scope: Directory.Read.All)..." -ForegroundColor Green
    $mgCtx = Get-MgContext
    if (-not $mgCtx) {
        # Directory.Read.All is the least-privileged scope for listing delegated permission grants,
        # and it also covers reading service principals and app role assignments.
        Connect-MgGraph -Scopes "Directory.Read.All" -NoWelcome
    }
    else {
        $ctxScopes = @(Get-PropValue $mgCtx "Scopes" | Where-Object { $_ })
        if ($ctxScopes.Count -gt 0 -and -not ($ctxScopes | Where-Object { $_ -match '^Directory\.(Read|ReadWrite)\.All$' })) {
            Write-Warning "The current Microsoft Graph session doesn't include Directory.Read.All, so some reads may fail. Run Disconnect-MgGraph and rerun the audit to sign in with the right scope."
        }
    }

    $UsageLookup = @{}
    if ($UsageReportCsvPath) {
        Write-Host "[*] Loading EWS usage report: $UsageReportCsvPath" -ForegroundColor Cyan
        $csvData = @(Import-Csv -Path $UsageReportCsvPath)
        if ($csvData.Count -gt 0) {
            $cols = @($csvData[0].PSObject.Properties.Name)
            $idCol     = $cols | Where-Object { $_ -match "^\s*(Application|App|Client)\s*_?\s*Id\s*$" } | Select-Object -First 1
            if (-not $idCol) { $idCol = $cols | Where-Object { $_ -match "App.?Id|Application.?Id|Client.?Id" } | Select-Object -First 1 }
            $cntCol    = $cols | Where-Object { $_ -match "Call\s*Volume" } | Select-Object -First 1
            if (-not $cntCol) { $cntCol = $cols | Where-Object { $_ -match "Count|Request|Calls|Total" } | Select-Object -First 1 }
            $actionCol = $cols | Where-Object { $_ -match "SOAP\s*Action|Operation" } | Select-Object -First 1
            $dateCol   = $cols | Where-Object { $_ -match "Last\s*Activity" } | Select-Object -First 1
            if (-not $idCol) {
                throw "Could not find an Application ID column in $UsageReportCsvPath. Columns found: $($cols -join ', ')"
            }
            foreach ($row in $csvData) {
                $rawId = [string]$row.$idCol
                if (-not $rawId.Trim()) { continue }
                $key = $rawId.Trim().ToLower()
                if (-not $UsageLookup.ContainsKey($key)) {
                    $UsageLookup[$key] = @{ Calls = [int64]0; Actions = [System.Collections.Generic.List[string]]::new(); LastActivity = "" }
                }
                $u = $UsageLookup[$key]
                $u.Calls += if ($cntCol) { ConvertTo-CallCount $row.$cntCol } else { [int64]1 }
                if ($actionCol) {
                    $a = ([string]$row.$actionCol).Trim()
                    if ($a -and -not $u.Actions.Contains($a)) { $u.Actions.Add($a) }
                }
                if ($dateCol) {
                    $d = ([string]$row.$dateCol).Trim()
                    $parsed = [datetime]::MinValue
                    if ($d -and [datetime]::TryParse($d, [ref]$parsed)) {
                        $iso = $parsed.ToString("yyyy-MM-dd")
                        if ($iso -gt $u.LastActivity) { $u.LastActivity = $iso }
                    }
                }
            }
        }
        $UsageLoaded   = $true
        $UsageAppCount = $UsageLookup.Count
        Write-Host "    $UsageAppCount app(s) found in the usage report." -ForegroundColor Cyan
    }
    else {
        $AuditNotes.Add("No EWS usage report was loaded. Apps that call EWS without a standing grant, including Microsoft's own apps, are NOT in this report. Export the 90-day EWS usage report from the Microsoft 365 admin center (Reports > Usage > Exchange > EWS usage) and rerun with -UsageReportCsvPath.")
    }

    Write-Host "[3/6] Auditing Entra ID service principals with EWS permissions..." -ForegroundColor Green
    $exoSp = Get-MgServicePrincipal -Filter "appId eq '$ExoResourceAppId'" -All | Select-Object -First 1
    $graphSp = Get-MgServicePrincipal -Filter "appId eq '$GraphResourceAppId'" -All | Select-Object -First 1

    $FindingsByAppId = @{}

    function Add-Finding {
        param($ServicePrincipal, [string]$AppId, [string]$Permission)
        $key = $AppId.ToLower()
        if (-not $FindingsByAppId.ContainsKey($key)) {
            $known = $KnownApps[$key]
            $name = if ($ServicePrincipal) { $ServicePrincipal.DisplayName } elseif ($known) { $known.Name } else { "[Not found in Entra ID]" }
            $pub = Get-PropValue $ServicePrincipal "PublisherName"
            if (-not $pub) { $pub = if ($known) { $known.Publisher } elseif ($ServicePrincipal) { "Internal / Unverified" } else { "Unknown" } }
            $owner = [string](Get-PropValue $ServicePrincipal "AppOwnerOrganizationId")
            $FindingsByAppId[$key] = [ordered]@{
                AppDisplayName = $name
                AppId          = $AppId
                Permissions    = [System.Collections.Generic.List[string]]::new()
                Publisher      = $pub
                SpFound        = [bool]$ServicePrincipal
                IsMicrosoft    = ($MicrosoftOwnerTenantIds -contains $owner.ToLower()) -or ($known -and $known.Microsoft)
            }
        }
        if ($Permission -and -not $FindingsByAppId[$key].Permissions.Contains($Permission)) {
            $FindingsByAppId[$key].Permissions.Add($Permission)
        }
    }

    if ($exoSp) {
        $roleAssignments = Get-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $exoSp.Id -All |
            Where-Object { $_.AppRoleId -eq $EwsFullAccessAppRoleId }
        foreach ($assignment in $roleAssignments) {
            $clientSp = Get-MgServicePrincipal -ServicePrincipalId $assignment.PrincipalId -ErrorAction SilentlyContinue
            if ($clientSp) { Add-Finding $clientSp $clientSp.AppId "Application (full_access_as_app)" }
        }

        $exoGrants = Get-MgOauth2PermissionGrant -Filter "resourceId eq '$($exoSp.Id)'" -All |
            Where-Object { $_.Scope -match [regex]::Escape($EwsDelegatedScopeName) }
        foreach ($grant in $exoGrants) {
            $clientSp = Get-MgServicePrincipal -ServicePrincipalId $grant.ClientId -ErrorAction SilentlyContinue
            if ($clientSp) { Add-Finding $clientSp $clientSp.AppId "Delegated (EXO EWS.AccessAsUser.All)" }
        }
    }

    if ($graphSp) {
        $graphGrants = Get-MgOauth2PermissionGrant -Filter "resourceId eq '$($graphSp.Id)'" -All |
            Where-Object { $_.Scope -match [regex]::Escape($EwsDelegatedScopeName) }
        foreach ($grant in $graphGrants) {
            $clientSp = Get-MgServicePrincipal -ServicePrincipalId $grant.ClientId -ErrorAction SilentlyContinue
            if ($clientSp) { Add-Finding $clientSp $clientSp.AppId "Delegated (Graph EWS.AccessAsUser.All)" }
        }
    }

    Write-Host "[4/6] Checking Exchange RBAC for Applications ($EwsRbacRoleName)..." -ForegroundColor Green
    try {
        $rbacAssignments = @(Get-ManagementRoleAssignment -Role $EwsRbacRoleName -ErrorAction Stop)
        foreach ($ra in $rbacAssignments) {
            $assignee = [string](Get-PropValue $ra "RoleAssigneeName")
            if (-not $assignee) { continue }
            $exoPrincipal = Get-ServicePrincipal -Identity $assignee -ErrorAction SilentlyContinue
            $appId = [string](Get-PropValue $exoPrincipal "AppId")
            if (-not $appId) { continue }
            $sp = Get-MgServicePrincipal -Filter "appId eq '$appId'" -ErrorAction SilentlyContinue | Select-Object -First 1
            $scope = Get-PropValue $ra "CustomResourceScope"
            $label = if ($scope) { "Exchange RBAC ($EwsRbacRoleName, scope: $scope)" } else { "Exchange RBAC ($EwsRbacRoleName)" }
            Add-Finding $sp $appId $label
        }
    }
    catch {
        $AuditNotes.Add("Exchange RBAC for Applications check skipped: $($_.Exception.Message)")
        Write-Host "    Skipped: $($_.Exception.Message)" -ForegroundColor DarkGray
    }

    Write-Host "[5/6] Cross-referencing EWSAllowedAppIDs and usage, classifying risks..." -ForegroundColor Green
    $extraIds = @($AllowedAppIds) + @($UsageLookup.Keys)
    foreach ($id in ($extraIds | Select-Object -Unique)) {
        if (-not $FindingsByAppId.ContainsKey($id)) {
            $spCheck = Get-MgServicePrincipal -Filter "appId eq '$id'" -ErrorAction SilentlyContinue | Select-Object -First 1
            $perm = if ($AllowedAppIds -contains $id) { "AllowList entry only" } else { "Usage report only (no EWS grant; first-party or pre-authorized app)" }
            Add-Finding $spCheck $id $perm
        }
    }

    foreach ($entry in $FindingsByAppId.Values) {
        $idLower   = $entry.AppId.ToLower()
        $onAllow   = $AllowedAppIds -contains $idLower
        $usage     = $UsageLookup[$idLower]
        $hasUsage  = ($null -ne $usage) -and ($usage.Calls -gt 0)
        $permStr   = ($entry.Permissions -join "; ")
        $isAppOnly = $permStr -match "full_access_as_app|EWS\.AccessAsApp"

        $msNote = if ($entry.IsMicrosoft) { " Microsoft first-party app: Microsoft is removing EWS from its own apps, so keeping it updated is usually the long-term fix." } else { "" }

        if (-not $entry.SpFound -and -not $hasUsage) {
            $risk = "LOW"
            $action = if ($UsageLoaded) {
                "AppID not found in Entra ID and no calls in the usage report. Safe candidate to remove from EWSAllowedAppIDs (Update-EwsAllowListSafe.ps1 -Action Remove)."
            } else {
                "AppID not found in Entra ID. Load the usage report (-UsageReportCsvPath) to confirm it's unused before removing it from EWSAllowedAppIDs."
            }
        }
        elseif ($hasUsage -and -not $onAllow) {
            $risk = "CRITICAL"
            $action = if ($OrgEwsEnabled -eq $true) {
                "Called EWS recently but is NOT on EWSAllowedAppIDs, so its EWS requests are being blocked. If users still need it, add it with Update-EwsAllowListSafe.ps1 -Action Add."
            } elseif ($OrgEwsEnabled -eq $false) {
                "Called EWS recently, but EWS is disabled for this tenant. Check whether it still works. If it's needed, add it to EWSAllowedAppIDs and set EWSEnabled = True until it's migrated."
            } else {
                "Called EWS recently. It stops working when Microsoft sets EWSEnabled = False on this tenant. If it's needed, add it to EWSAllowedAppIDs and set EWSEnabled = True before then."
            }
            $action += $msNote
        }
        elseif ($isAppOnly -and ($onAllow -or $hasUsage)) {
            $risk = "CRITICAL"
            $action = "Allowed, app-only EWS access. Move it to Microsoft Graph before April 2027, scoped with Exchange RBAC for Applications.$msNote"
        }
        elseif ($hasUsage -and $onAllow) {
            $risk = "HIGH"
            $action = "Allowed and actively calling EWS. It stops working in April 2027: update it or move it to Microsoft Graph.$msNote"
        }
        elseif ($isAppOnly) {
            $risk = "HIGH"
            $seen = if ($UsageLoaded) { " and no calls in the usage report" } else { "" }
            $action = "Standing tenant-wide EWS permission, not on the allow list$seen. If retired, remove the permission. If not, move it to Graph."
        }
        elseif ($onAllow -and $UsageLoaded) {
            $risk = "MEDIUM"
            $action = "On the allow list but no calls in the usage report. Confirm with the owner (some apps run only quarterly or yearly), then consider removing it.$msNote"
        }
        elseif ($onAllow) {
            $risk = "HIGH"
            $action = "On the allow list. It stops working in April 2027. Load the usage report to see whether it's still active.$msNote"
        }
        else {
            $risk = "MEDIUM"
            $seen = if ($UsageLoaded) { " and no calls in the usage report" } else { "" }
            $action = "Delegated EWS permission granted, but not on the allow list$seen. If unused, revoke the EWS.AccessAsUser.All grant."
        }

        $Inventory.Add([PSCustomObject]@{
            AppDisplayName    = $entry.AppDisplayName
            AppId             = $entry.AppId
            PermissionType    = $permStr
            Publisher         = $entry.Publisher
            OnEwsAllowList    = if ($onAllow) { "Yes" } else { "No" }
            UsageCalls        = if ($usage) { $usage.Calls } elseif ($UsageLoaded) { 0 } else { "N/A (no usage report)" }
            LastEwsActivity   = if ($usage) { $usage.LastActivity } else { "" }
            SoapActions       = if ($usage) { ($usage.Actions -join ", ") } else { "" }
            RiskLevel         = $risk
            RecommendedAction = $action
        })
    }

    if ($IncludeMailboxOverrides) {
        Write-Host "[6/6] Auditing mailbox-level EwsEnabled overrides..." -ForegroundColor Green
        $MailboxOverrides = @(Get-CASMailbox -ResultSize Unlimited | Where-Object { $null -ne $_.EwsEnabled } |
            Select-Object DisplayName, PrimarySmtpAddress, EwsEnabled)
        $MailboxOverrideCount = $MailboxOverrides.Count
    }
    else {
        Write-Host "[6/6] Skipping mailbox-level CAS audit (use -IncludeMailboxOverrides to enable)." -ForegroundColor DarkGray
    }
}

$riskOrder = @{ "CRITICAL" = 1; "HIGH" = 2; "MEDIUM" = 3; "LOW" = 4 }
$SortedInventory = @($Inventory | Sort-Object { $riskOrder[$_.RiskLevel] }, AppDisplayName)

$SafeTenant = ($TenantName -replace "[^a-zA-Z0-9\-_.]", "_")
$CsvPath    = Join-Path $OutputDir "EWS-App-Inventory_${SafeTenant}_${Timestamp}.csv"
$JsonPath   = Join-Path $OutputDir "EWS-Tenant-Snapshot_${SafeTenant}_${Timestamp}.json"
$HtmlPath   = Join-Path $OutputDir "EWS-Readiness-Dashboard_${SafeTenant}_${Timestamp}.html"

$CsvColumns = "AppDisplayName", "AppId", "PermissionType", "Publisher", "OnEwsAllowList", "UsageCalls", "LastEwsActivity", "SoapActions", "RiskLevel", "RecommendedAction"
if ($SortedInventory.Count -gt 0) {
    $SortedInventory | Select-Object $CsvColumns | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8
}
else {
    ('"' + ($CsvColumns -join '","') + '"') | Out-File -FilePath $CsvPath -Encoding UTF8
}

$Snapshot = [ordered]@{
    GeneratedAtUtc       = (Get-Date).ToUniversalTime().ToString("o")
    ScriptVersion        = $ScriptVersion
    TenantName           = $TenantName
    ShutdownDeadline     = "2027-04-01"
    DaysRemaining        = $DaysRemaining
    OrganizationConfig   = [ordered]@{
        EwsEnabled                 = $OrgEwsEnabled
        EwsApplicationAccessPolicy = $OrgAppAccessPolicy
        EwsAllowedAppIDsCount      = @($AllowedAppIds).Count
        EwsAllowedAppIDs           = @($AllowedAppIds)
        LegacyEwsAllowList         = @($OrgEwsAllowList)
        LegacyEwsBlockList         = @($OrgEwsBlockList)
    }
    UsageReportLoaded    = $UsageLoaded
    UsageReportAppCount  = $UsageAppCount
    MailboxOverrideCount = $MailboxOverrideCount
    AuditNotes           = @($AuditNotes)
    AppInventory         = @($SortedInventory)
}
$Snapshot | ConvertTo-Json -Depth 6 | Out-File -FilePath $JsonPath -Encoding UTF8

$TotalApps    = $SortedInventory.Count
$CriticalCnt  = @($SortedInventory | Where-Object { $_.RiskLevel -eq "CRITICAL" }).Count
$HighCnt      = @($SortedInventory | Where-Object { $_.RiskLevel -eq "HIGH" }).Count
$AllowListCnt = @($AllowedAppIds).Count
$BlockedCnt   = @($SortedInventory | Where-Object { $_.OnEwsAllowList -eq "No" -and ([string]$_.UsageCalls -match '^\d+$') -and ([int64]$_.UsageCalls -gt 0) }).Count

$PolicyStatusNote = if ($OrgEwsEnabled -eq $false) {
    "EWS is DISABLED at the tenant level (EWSEnabled = False). Any app that still needs EWS is already failing."
} elseif ($OrgEwsEnabled -eq $true -and $AllowListCnt -gt 0) {
    "EWSEnabled = True with $AllowListCnt allow-listed AppID(s). Only those apps can use EWS now, and all of them stop working permanently in April 2027."
} elseif ($OrgEwsEnabled -eq $true -and $AllowListCnt -eq 0) {
    "EWSEnabled = True with an EMPTY EWSAllowedAppIDs list. Since October 2026 this blocks ALL EWS traffic."
} else {
    "EWSEnabled is not set (Null). Microsoft is switching these tenants to False one at a time, after a 7-day Message Center notice. That will block all EWS apps."
}

$Enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }

$HtmlRows = foreach ($item in $SortedInventory) {
    $badgeClass = switch ($item.RiskLevel) {
        "CRITICAL" { "badge-critical" }
        "HIGH"     { "badge-high" }
        "MEDIUM"   { "badge-medium" }
        default    { "badge-low" }
    }
    $callsCell = & $Enc $item.UsageCalls
    if ($item.UsageCalls -is [int64] -or $item.UsageCalls -is [int]) { $callsCell = "{0:N0}" -f $item.UsageCalls }
    if ($item.LastEwsActivity) { $callsCell += "<br><span class='sub'>last: $(& $Enc $item.LastEwsActivity)</span>" }
    if ($item.SoapActions) { $callsCell += "<br><span class='sub'>$(& $Enc $item.SoapActions)</span>" }
    "<tr><td><strong>$(& $Enc $item.AppDisplayName)</strong><br><span class='mono'>$(& $Enc $item.AppId)</span></td><td>$(& $Enc $item.PermissionType)</td><td>$(& $Enc $item.Publisher)</td><td>$(& $Enc $item.OnEwsAllowList)</td><td>$callsCell</td><td><span class='badge $badgeClass'>$(& $Enc $item.RiskLevel)</span></td><td>$(& $Enc $item.RecommendedAction)</td></tr>"
}
if (-not $HtmlRows) {
    $HtmlRows = @("<tr><td colspan='7'>No apps with EWS permissions, allow-list entries, or EWS usage were found.</td></tr>")
}

$NotesHtml = ($AuditNotes | ForEach-Object { "<div class='alert alert-red'><strong>Note:</strong> $(& $Enc $_)</div>" }) -join "`n    "
$UsageLabel = if ($UsageLoaded) { "Calls (usage report)" } else { "Calls (no usage report)" }

$HtmlContent = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Exchange Online EWS Shutdown Readiness Report - $(& $Enc $TenantName)</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #f4f6f9; color: #1e293b; margin: 0; padding: 28px; }
  .container { max-width: 1180px; margin: 0 auto; background: #fff; border-radius: 10px; box-shadow: 0 4px 20px rgba(0,0,0,0.06); overflow: hidden; }
  .header { background: #1b365d; color: #fff; padding: 28px 32px; display: flex; justify-content: space-between; align-items: center; }
  .header h1 { margin: 0 0 6px 0; font-size: 22px; }
  .header p { margin: 0; opacity: 0.85; font-size: 13px; }
  .countdown { background: #b91c1c; padding: 12px 20px; border-radius: 8px; text-align: center; }
  .countdown .num { font-size: 28px; font-weight: 800; display: block; line-height: 1; }
  .countdown .lbl { font-size: 11px; text-transform: uppercase; letter-spacing: 0.8px; }
  .section { padding: 24px 32px; }
  .alert { background: #fef3c7; border-left: 4px solid #d97706; padding: 14px 18px; border-radius: 6px; font-size: 14px; margin-bottom: 14px; }
  .alert-red { background: #fee2e2; border-left-color: #b91c1c; }
  .kpis { display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px; margin: 22px 0 24px; }
  .kpi { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px; text-align: center; }
  .kpi .val { font-size: 26px; font-weight: 700; color: #0f172a; }
  .kpi .lbl { font-size: 12px; color: #64748b; margin-top: 4px; }
  .kpi.crit .val { color: #b91c1c; }
  .kpi.high .val { color: #c2410c; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th { background: #eef3f8; color: #1b365d; text-align: left; padding: 10px 12px; border-bottom: 2px solid #cbd5e1; }
  td { padding: 11px 12px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }
  .mono { font-family: Consolas, monospace; font-size: 11px; color: #64748b; }
  .sub { font-size: 11px; color: #64748b; }
  .badge { padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; display: inline-block; }
  .badge-critical { background: #fee2e2; color: #991b1b; }
  .badge-high { background: #ffedd5; color: #9a3412; }
  .badge-medium { background: #fef9c3; color: #854d0e; }
  .badge-low { background: #e0f2fe; color: #075985; }
  .footer { padding: 16px 32px; background: #f8fafc; font-size: 12px; color: #64748b; border-top: 1px solid #e2e8f0; }
  @media print { body { background: #fff; padding: 0; } .container { box-shadow: none; } }
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div>
      <h1>Exchange Online EWS Shutdown Readiness Report</h1>
      <p>Tenant: <strong>$(& $Enc $TenantName)</strong> &nbsp;|&nbsp; Generated: $(Get-Date -Format "yyyy-MM-dd HH:mm") &nbsp;|&nbsp; EWSEnabled: <strong>$(if ($null -eq $OrgEwsEnabled) { "Null (not set)" } else { $OrgEwsEnabled })</strong></p>
    </div>
    <div class="countdown">
      <span class="num">$DaysRemaining</span>
      <span class="lbl">Days to Apr 1, 2027</span>
    </div>
  </div>
  <div class="section">
    <div class="alert"><strong>Tenant Policy Status:</strong> $(& $Enc $PolicyStatusNote)</div>
    $NotesHtml
    <div class="kpis">
      <div class="kpi"><div class="val">$TotalApps</div><div class="lbl">EWS Apps Found</div></div>
      <div class="kpi crit"><div class="val">$CriticalCnt</div><div class="lbl">Critical Risk</div></div>
      <div class="kpi high"><div class="val">$HighCnt</div><div class="lbl">High Risk</div></div>
      <div class="kpi crit"><div class="val">$BlockedCnt</div><div class="lbl">Active, Not Allow-Listed</div></div>
      <div class="kpi"><div class="val">$AllowListCnt</div><div class="lbl">Allow-Listed AppIDs</div></div>
    </div>
    <h2>Application Inventory &amp; Remediation Register</h2>
    <table>
      <thead>
        <tr>
          <th>Application / AppID</th>
          <th>EWS Access</th>
          <th>Publisher</th>
          <th>On AllowList</th>
          <th>$UsageLabel</th>
          <th>Risk</th>
          <th>Recommended Action</th>
        </tr>
      </thead>
      <tbody>
        $($HtmlRows -join "`n        ")
      </tbody>
    </table>
    <p class="sub">Mailbox-level EwsEnabled overrides: $MailboxOverrideCount$(if (-not $IncludeMailboxOverrides -and -not $DemoMode) { " (not checked; use -IncludeMailboxOverrides)" }). Microsoft's usage report covers at most 90 days, so apps that run quarterly or yearly can be missing from it.</p>
  </div>
  <div class="footer">
    Generated by Invoke-EwsTenantAudit.ps1 v$ScriptVersion (read-only). EWS in Exchange Online is permanently retired in April 2027 with no extensions.
  </div>
</div>
</body>
</html>
"@

$HtmlContent | Out-File -FilePath $HtmlPath -Encoding UTF8

Write-Banner "Audit Complete!"
Write-Host " Executive HTML Dashboard : $HtmlPath" -ForegroundColor Green
Write-Host " App Inventory CSV        : $CsvPath" -ForegroundColor Green
Write-Host " Tenant JSON Snapshot     : $JsonPath" -ForegroundColor Green
if (-not $UsageLoaded -and -not $DemoMode) {
    Write-Host "`n WARNING: No usage report loaded. Apps that call EWS without a standing grant aren't listed." -ForegroundColor Yellow
    Write-Host "          Export it from Reports > Usage > Exchange > EWS usage and rerun with -UsageReportCsvPath." -ForegroundColor Yellow
}
