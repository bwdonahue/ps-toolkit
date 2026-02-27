<#
=============================================================================================
Name:           Combined MFA Report (Graph-only, your connection pattern)
Description:    - Uses your 'always-prompt' login: Interactive first (WAM disabled), then Device Code
                - Combines Reports API + per-user authentication methods
                - Includes PrimarySMTP & Aliases from proxyAddresses
                - CSV filename includes Tenant name
                - Optional -Excel switch to also write XLSX (requires ImportExcel)
Requires:       Microsoft.Graph (delegated), ImportExcel
=============================================================================================
#>

[CmdletBinding()]
param(
    [string]$OutputDir = "C:\Temp",     # Output folder
    [switch]$Excel,                     # Also export an .xlsx using ImportExcel
    [switch]$Timestamp,                 # Append timestamp to file names
    [switch]$IncludeGuests,             # Include Guest accounts (default excludes)
    [string]$TenantId                   # Optional: force a specific tenant (ID or domain)
)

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
Import-RequiredModule -Name ImportExcel   # Used only if -Excel is passed

# Use stable graph profile
try { Select-MgProfile -Name "v1.0" | Out-Null } catch {}

# -----------------------------
# Always prompt: robust connect (interactive first, then device code)
# -----------------------------
# Start fresh so we don't silently reuse a previous session
try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch {}

# 🔐 Scopes required for this report:
# - User.Read.All, Directory.Read.All, Organization.Read.All: base directory info
# - Reports.Read.All: credentialUserRegistrationDetails
# - UserAuthenticationMethod.Read.All: per-user auth methods (for phone, method flags)
$scopes = @(
    "User.Read.All",
    "Directory.Read.All",
    "Organization.Read.All",
    "Reports.Read.All",
    "UserAuthenticationMethod.Read.All"
)

# Prefer interactive, but disable WAM in this process to avoid silent SSO and ensure a visible popup
$env:AZURE_PS_DISABLE_AZURE_AD_WAM = "true"

try {
    if ($PSBoundParameters.ContainsKey('TenantId') -and $TenantId) {
        Write-Host "Connecting to Microsoft Graph (interactive browser) for tenant '$TenantId'..." -ForegroundColor Cyan
        Connect-MgGraph -Scopes $scopes -TenantId $TenantId | Out-Null
    } else {
        Write-Host "Connecting to Microsoft Graph (interactive browser)..." -ForegroundColor Cyan
        Connect-MgGraph -Scopes $scopes | Out-Null
    }
} catch {
    Write-Warning "Interactive sign-in failed or was suppressed. Falling back to Device Code."
    Write-Host "Open https://microsoft.com/devicelogin; a short code will appear below." -ForegroundColor Yellow
    if ($PSBoundParameters.ContainsKey('TenantId') -and $TenantId) {
        Connect-MgGraph -UseDeviceCode -Scopes $scopes -TenantId $TenantId | Out-Null
    } else {
        Connect-MgGraph -UseDeviceCode -Scopes $scopes | Out-Null
    }
}

# Show who/where we connected
$ctx = Get-MgContext
if ($null -eq $ctx) { throw "Failed to establish a Microsoft Graph context." }
Write-Host ("Connected Account: {0}" -f $ctx.Account) -ForegroundColor DarkCyan
Write-Host ("Connected Tenant : {0}" -f ($ctx.Tenant ?? $ctx.TenantId)) -ForegroundColor DarkCyan

# -----------------------------
# Output path & metadata
# -----------------------------
try {
    $org = Get-MgOrganization -ErrorAction Stop | Select-Object -First 1
    $tenantName = $org.DisplayName
    if (-not $tenantName) { $tenantName = ($ctx.Tenant ?? $ctx.TenantId) }
} catch {
    $tenantName = ($ctx.Tenant ?? $ctx.TenantId)
}
$tenantSafe = $tenantName -replace "[^a-zA-Z0-9\-]", "_"

if (-not (Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }
$ts = if ($Timestamp) { "_" + (Get-Date).ToString("yyyy-MM-dd_HHmm") } else { "" }

$csvPath  = Join-Path $OutputDir ("MFAUsers_{0}{1}.csv"  -f $tenantSafe, $ts)
$xlsxPath = Join-Path $OutputDir ("MFAUsers_{0}{1}.xlsx" -f $tenantSafe, $ts)

# -----------------------------
# Data Retrieval
# -----------------------------
Write-Host "Retrieving users..." -ForegroundColor Cyan
$guestFilter = if ($IncludeGuests) { { $true } } else { { $_.UserType -ne "Guest" } }

# Pull users with proxyAddresses so we can derive PrimarySMTP/Aliases
$Users = Get-MgUser -All -Property "id,displayName,userPrincipalName,userType,proxyAddresses" | Where-Object $guestFilter
Write-Host ("Processing {0} accounts..." -f $Users.Count) -ForegroundColor Cyan

# Reports API for org-wide MFA registration details
Write-Host "Retrieving credential user registration details (Reports)..." -ForegroundColor Cyan
$RegDetails = Get-MgReportCredentialUserRegistrationDetail -All

# Index registration by UPN (lowercase for reliable matching)
$regByUpn = @{}
foreach ($r in $RegDetails) {
    if ($r.UserPrincipalName) { $regByUpn[$r.UserPrincipalName.ToLower()] = $r }
}

# Helper: get per-user authentication methods (for flags + phone)
function Get-UserAuthMethods {
    param([string]$UserId)
    try {
        return Get-MgUserAuthenticationMethod -UserId $UserId -ErrorAction Stop
    } catch {
        return @()
    }
}

# Robustly determine OData type
function Get-ODataType {
    param($Method)
    return (
        $Method.AdditionalProperties["@odata.type"] `
        ?? $Method.'@odata.type' `
        ?? $Method.ODataType `
        ?? $null
    )
}

# Map a "preferred/default" method (heuristic) to a friendly label
function Get-FriendlyDefaultMethod {
    param([string[]]$MethodsRegistered)
    if (-not $MethodsRegistered -or $MethodsRegistered.Count -eq 0) { return "Not enabled" }

    $order = @(
        "microsoftAuthenticatorPush",
        "softwareOneTimePasscode",
        "sms",
        "voiceMobile",
        "voiceAlternateMobile",
        "voiceOffice",
        "email",
        "fido2",
        "temporaryAccessPass",
        "windowsHelloForBusiness"
    )
    $preferred = $order | Where-Object { $MethodsRegistered -contains $_ } | Select-Object -First 1

    switch ($preferred) {
        "microsoftAuthenticatorPush" { "Microsoft Authenticator app (push)" }
        "softwareOneTimePasscode"    { "Authenticator app or hardware token" }
        "sms"                        { "Text code authentication phone" }
        "voiceMobile"                { "Call authentication phone" }
        "voiceAlternateMobile"       { "Call authentication phone (alt)" }
        "voiceOffice"                { "Call office phone" }
        "email"                      { "Email" }
        "fido2"                      { "FIDO2 security key" }
        "temporaryAccessPass"        { "Temporary Access Pass" }
        "windowsHelloForBusiness"    { "Windows Hello for Business" }
        default                      { ($MethodsRegistered -join ";") }
    }
}

# -----------------------------
# Build Report
# -----------------------------
$Report = New-Object System.Collections.Generic.List[object]

foreach ($u in $Users) {
    Write-Host "Checking methods for $($u.UserPrincipalName)" -ForegroundColor DarkGray

    $upnKey = $u.UserPrincipalName.ToLower()
    $rd = $regByUpn[$upnKey]

    # Start with Reports signal, then refine with per-user methods
    $mfaState = if ($rd -and $rd.IsMfaRegistered) { "Enabled/Registered" } else { "Disabled" }

    # Registered methods from the Reports API (fast)
    $methodsRegistered = if ($rd) { $rd.MethodsRegistered } else { @() }

    # Per-user auth methods
    $MFAData = Get-UserAuthMethods -UserId $u.Id

    # Flags (ActiveDirectoryPro style)
    $flags = @{
        email         = "-"
        fido2         = "-"
        app           = "-"
        password      = "-"
        phone         = "-"
        softwareoath  = "-"
        tempaccess    = "-"
        hellobusiness = "-"
    }
    $phoneOut = $null

    foreach ($method in $MFAData) {
        $odata = Get-ODataType $method
        switch ($odata) {
            "#microsoft.graph.emailAuthenticationMethod"                    { $flags.email = $true;        $mfaState = "Enabled" }
            "#microsoft.graph.fido2AuthenticationMethod"                    { $flags.fido2 = $true;        $mfaState = "Enabled" }
            "#microsoft.graph.microsoftAuthenticatorAuthenticationMethod"   { $flags.app = $true;          $mfaState = "Enabled" }
            "#microsoft.graph.passwordAuthenticationMethod"                 {
                $flags.password = $true
                if ($mfaState -ne "Enabled") { $mfaState = "Disabled" }
            }
            "#microsoft.graph.phoneAuthenticationMethod"                    {
                $flags.phone = $true; $mfaState = "Enabled"
                try { if ($method.PhoneNumber) { $phoneOut = $method.PhoneNumber } } catch {}
            }
            "#microsoft.graph.softwareOathAuthenticationMethod"             { $flags.softwareoath = $true; $mfaState = "Enabled" }
            "#microsoft.graph.temporaryAccessPassAuthenticationMethod"      { $flags.tempaccess = $true;   $mfaState = "Enabled" }
            "#microsoft.graph.windowsHelloForBusinessAuthenticationMethod"  { $flags.hellobusiness = $true;$mfaState = "Enabled" }
            default { }
        }
    }

    # Friendly "default" method (heuristic)
    $defaultMethodDisplay = Get-FriendlyDefaultMethod -MethodsRegistered $methodsRegistered

    # ProxyAddresses -> PrimarySMTP + Aliases
    $primarySMTP = @()
    $aliases     = @()
    if ($u.ProxyAddresses) {
        $primarySMTP = $u.ProxyAddresses | Where-Object { $_ -clike "SMTP*" } | ForEach-Object { $_ -replace "^SMTP:", "" }
        $aliases     = $u.ProxyAddresses | Where-Object { $_ -clike "smtp*" } | ForEach-Object { $_ -replace "^smtp:", "" }
    }

    $Report.Add([PSCustomObject]@{
        UserPrincipalName = $u.UserPrincipalName
        DisplayName       = $u.DisplayName
        MFAState          = $mfaState
        MFADefaultMethod  = $defaultMethodDisplay
        MFAPhoneNumber    = $phoneOut
        PrimarySMTP       = ($primarySMTP -join ',')
        Aliases           = ($aliases -join ',')
        email             = $flags.email
        fido2             = $flags.fido2
        app               = $flags.app
        password          = $flags.password
        phone             = $flags.phone
        softwareoath      = $flags.softwareoath
        tempaccess        = $flags.tempaccess
        hellobusiness     = $flags.hellobusiness
        MethodsRegistered = ($methodsRegistered -join ';')
    })
}

# -----------------------------
# Output
# -----------------------------
Write-Host "Exporting MFA results to CSV..." -ForegroundColor Cyan
$Report | Sort-Object UserPrincipalName | Export-Csv -Encoding UTF8 -NoTypeInformation -Path $csvPath
Write-Host "✅ MFA CSV export complete: $csvPath" -ForegroundColor Green
Write-Host "✅ Records exported: $($Report.Count)" -ForegroundColor Green

if ($Excel) {
    try {
        Write-Host "Exporting MFA results to Excel..." -ForegroundColor Cyan
        $Report | Sort-Object UserPrincipalName | Export-Excel -Path $xlsxPath -WorksheetName "MFA" -AutoSize
        Write-Host "✅ MFA Excel export complete: $xlsxPath" -ForegroundColor Green
    } catch {
        Write-Warning "Excel export failed (ImportExcel issue?): $($_.Exception.Message)"
    }
}