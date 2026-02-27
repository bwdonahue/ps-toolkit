<#
M365 License Workbook for vCIO
Creates: 
  - All Users
  - One worksheet per assigned license SKU
  - Not Licensed Users
  - Floating Summary (Purchased vs Assigned vs Unassigned)
Requires:
  - Microsoft.Graph (delegated)
  - ImportExcel

Connection behavior in this version:
 - ALWAYS prompts for sign-in.
 - Tries interactive browser login first (with WAM disabled to avoid silent reuse).
 - If interactive is blocked/suppressed, falls back to Device Code.
#>

# -----------------------------
# Helper: Ensure Module Installed (renamed to Import-RequiredModule)
# -----------------------------
function Import-RequiredModule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Name
    )
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        Write-Host "Installing required module: $Name ..." -ForegroundColor Yellow
        try {
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            Write-Error "Failed to install module '$Name'. Please install manually (Install-Module $Name) and re-run."
            throw
        }
    }
    Import-Module $Name -ErrorAction Stop | Out-Null
}

# Ensure modules
Import-RequiredModule -Name Microsoft.Graph
Import-RequiredModule -Name ImportExcel

# Use stable graph profile
try { Select-MgProfile -Name "v1.0" | Out-Null } catch {}

# -----------------------------
# Always prompt: robust connect (interactive first, then device code)
# -----------------------------
# Start fresh so we don't silently reuse a previous session
try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch {}

$scopes = @("User.Read.All","Directory.Read.All","Organization.Read.All")

# Prefer interactive, but disable WAM in this process to avoid silent SSO and ensure a visible popup
$env:AZURE_PS_DISABLE_AZURE_AD_WAM = "true"

try {
    Write-Host "Connecting to Microsoft Graph (interactive browser)..." -ForegroundColor Cyan
    Connect-MgGraph -Scopes $scopes | Out-Null
} catch {
    Write-Warning "Interactive sign-in failed or was suppressed. Falling back to Device Code."
    Write-Host "Open https://microsoft.com/devicelogin; a short code will appear below." -ForegroundColor Yellow
    Connect-MgGraph -UseDeviceCode -Scopes $scopes | Out-Null
}

# Show who/where we connected
$ctx = Get-MgContext
Write-Host ("Connected Account: {0}" -f $ctx.Account) -ForegroundColor DarkCyan
Write-Host ("Connected Tenant : {0}" -f ($ctx.Tenant ?? $ctx.TenantId)) -ForegroundColor DarkCyan

# -----------------------------
# Output path & metadata
# -----------------------------
try {
    $org = Get-MgOrganization -ErrorAction Stop | Select-Object -First 1
    $tenantName = $org.DisplayName
    if (-not $tenantName) { $tenantName = "Tenant" }
} catch {
    $tenantName = "Tenant"
}

# Sanitize a string for file/worksheet names (renamed to Convert-NameToSafe)
function Convert-NameToSafe {
    [CmdletBinding()]
    param(
        [string]$s,
        [int]$max = 60
    )
    if (-not $s) { return "Name" }
    $x = ($s -replace '[\\/:*?\[\]]','-').Trim()
    if ($x.Length -gt $max) { $x = $x.Substring(0, $max) }
    return $x
}

# Excel sheet naming constraints
function Get-SafeSheetName([string]$name) {
    if (-not $name) { $name = "Sheet" }
    $clean = ($name -replace '[:\\\/\?\*\[\]]',' ').Trim()
    if ($clean.Length -gt 31) { $clean = $clean.Substring(0,31) }
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = "Sheet" }
    return $clean
}

$tenantNameSafe = Convert-NameToSafe $tenantName 40
$timestamp = (Get-Date).ToString("yyyy-MM-dd")
$exportPath = ".\${tenantNameSafe} - M365 License Assignments - $timestamp.xlsx"

if (Test-Path $exportPath) { Remove-Item $exportPath -Force }

# -----------------------------
# Friendly Name Map
# -----------------------------
$PartToFriendly = @{
    "O365_BUSINESS_ESSENTIALS" = "Microsoft 365 Business Basic"
    "O365_BUSINESS_PREMIUM"    = "Microsoft 365 Business Standard"
    "SPB"                      = "Microsoft 365 Business Premium"
    "SPE_E3"                   = "Microsoft 365 E3"
    "SPE_E5"                   = "Microsoft 365 E5"
    "ENTERPRISEPACK"           = "Office 365 E3"
    "ENTERPRISEPREMIUM"        = "Office 365 E5"
    "EXCHANGESTANDARD"         = "Exchange Online (Plan 1)"
    "EXCHANGEENTERPRISE"       = "Exchange Online (Plan 2)"
    "EMS"                      = "Enterprise Mobility + Security E3"
    "EMSPREMIUM"               = "Enterprise Mobility + Security E5"
    "AAD_PREMIUM"              = "Azure AD Premium P1"
    "AAD_PREMIUM_P2"           = "Azure AD Premium P2"
    "PROJECTPROFESSIONAL"      = "Project Plan 3"
    "VISIOCLIENT"              = "Visio Plan 2"
}

function Get-FriendlyName([string]$skuPart) {
    if ([string]::IsNullOrWhiteSpace($skuPart)) { return $skuPart }
    return $PartToFriendly[$skuPart] ?? $skuPart
}

# -----------------------------
# Get tenant SKUs (purchased)
# -----------------------------
Write-Host "Retrieving tenant subscribed SKUs..." -ForegroundColor Cyan
$tenantSkus = Get-MgSubscribedSku

$SkuIdToPart = @{}
foreach ($s in $tenantSkus) { $SkuIdToPart[$s.SkuId] = $s.SkuPartNumber }

$SubSummary = $tenantSkus | ForEach-Object {
    $purchased = ($_.PrepaidUnits.Enabled + $_.PrepaidUnits.Warning + $_.PrepaidUnits.Suspended)
    [PSCustomObject]@{
        SkuPartNumber = $_.SkuPartNumber
        LicenseName   = Get-FriendlyName $_.SkuPartNumber
        Purchased     = $purchased
        Consumed      = $_.ConsumedUnits
        Available     = $purchased - $_.ConsumedUnits
    }
} | Sort-Object LicenseName

# -----------------------------
# All Users Worksheet
# -----------------------------
Write-Host "Retrieving users..." -ForegroundColor Cyan
$users = Get-MgUser -All -Property id,displayName,givenName,surname,userPrincipalName,accountEnabled,assignedLicenses

$AllUsersRows = foreach ($u in $users) {
    $licenseParts = @()
    foreach ($lic in $u.AssignedLicenses) {
        $part = $SkuIdToPart[$lic.SkuId]
        if ($part) { $licenseParts += $part }
    }
    $licensesText = if ($licenseParts) {
        ($licenseParts | ForEach-Object { Get-FriendlyName $_ }) -join ", "
    } else { "None" }

    [PSCustomObject]@{
        "Principal name" = $u.UserPrincipalName
        "First name"     = $u.GivenName
        "Last name"      = $u.Surname
        "Licenses"       = $licensesText
    }
}

Write-Host "Writing 'All Users' worksheet..." -ForegroundColor Cyan
$AllUsersRows |
    Export-Excel $exportPath -WorksheetName (Get-SafeSheetName "All Users") `
        -AutoSize -FreezeTopRow -BoldTopRow

# -----------------------------
# Per-License Worksheets
# -----------------------------
Write-Host "Building per-license worksheets..." -ForegroundColor Cyan

$AssignedRows = foreach ($u in $users) {
    foreach ($lic in $u.AssignedLicenses) {
        $part = $SkuIdToPart[$lic.SkuId]
        if ($part) {
            [PSCustomObject]@{
                License          = Get-FriendlyName $part
                "Principal name" = $u.UserPrincipalName
                "First name"     = $u.GivenName
                "Last name"      = $u.Surname
            }
        }
    }
}

if ($AssignedRows -and $AssignedRows.Count -gt 0) {
    $licenseGroups = $AssignedRows | Group-Object License | Sort-Object Name
    foreach ($grp in $licenseGroups) {
        $sheetName = Get-SafeSheetName $grp.Name
        $grp.Group |
            Select-Object "Principal name","First name","Last name",License |
            Export-Excel $exportPath -WorksheetName $sheetName `
                -AutoSize -FreezeTopRow -BoldTopRow -Append
    }
}

# -----------------------------
# Not Licensed Users
# -----------------------------
$NotLicensed = $AllUsersRows | Where-Object { $_.Licenses -eq "None" }
if ($NotLicensed.Count -gt 0) {
    Write-Host "Writing 'Not Licensed Users' worksheet..." -ForegroundColor Cyan
    $NotLicensed |
        Select-Object "Principal name","First name","Last name" |
        Export-Excel $exportPath -WorksheetName (Get-SafeSheetName "Not Licensed Users") `
            -AutoSize -FreezeTopRow -BoldTopRow -Append
}

# -----------------------------
# Floating Summary
# -----------------------------
Write-Host "Building 'Floating Summary'..." -ForegroundColor Cyan

$FriendlyToPart = @{}
foreach ($kv in $PartToFriendly.GetEnumerator()) {
    $FriendlyToPart[$kv.Value] = $kv.Key
}

$AssignedCounts = @{}
foreach ($row in $AssignedRows) {
    $friendly = $row.License
    $part = $FriendlyToPart[$friendly]
    if (-not $part) {
        $part = ($SubSummary |
                 Where-Object { $_.LicenseName -eq $friendly } |
                 Select-Object -First 1 -ExpandProperty SkuPartNumber)

        if (-not $part) { $part = $friendly }
    }
    if (-not $AssignedCounts.ContainsKey($part)) { $AssignedCounts[$part] = 0 }
    $AssignedCounts[$part]++
}

$FloatingSummary = foreach ($sub in $SubSummary) {
    $assigned = $AssignedCounts[$sub.SkuPartNumber]
    if ($null -eq $assigned) { $assigned = 0 }

    [PSCustomObject]@{
        "License"              = $sub.LicenseName
        "SkuPart"              = $sub.SkuPartNumber
        "Purchased"            = $sub.Purchased
        "Assigned"             = $assigned
        "Unassigned"           = [Math]::Max($sub.Purchased - $assigned, 0)
        "M365 Consumed (raw)"  = $sub.Consumed
        "M365 Available (raw)" = $sub.Available
    }
}

$FloatingSummary |
    Sort-Object License |
    Export-Excel $exportPath -WorksheetName (Get-SafeSheetName "Floating Summary") `
        -AutoSize -FreezeTopRow -BoldTopRow -Append

Write-Host ""
Write-Host "✅ Created workbook:" -ForegroundColor Green
Write-Host "   $exportPath" -ForegroundColor Green
Write-Host ""
Write-Host "Sheets:" -ForegroundColor Cyan
Write-Host " - All Users"
Write-Host " - One tab per license (assigned)"
Write-Host " - Not Licensed Users (if any)"
Write-Host " - Floating Summary (Purchased vs Assigned vs Unassigned)"