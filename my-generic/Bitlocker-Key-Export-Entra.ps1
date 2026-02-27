<#
Connection behavior:
 - ALWAYS prompts for sign-in.
 - Tries interactive browser login first (with WAM disabled to avoid silent reuse).
 - If interactive is blocked/suppressed, falls back to Device Code.
#>

# -----------------------------
# Helper: Ensure Module Installed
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
            Write-Error "Failed to install module '$Name'. Please install manually."
            throw
        }
    }
    Import-Module $Name -ErrorAction Stop | Out-Null
}

# -----------------------------
# Graph Connection Helper
# -----------------------------
function Connect-GraphAlwaysPrompt {
    [CmdletBinding()]
    param(
        [string[]]$Scopes = @(
            "BitLockerKey.Read.All",
            "Device.Read.All",
            "Directory.Read.All"
        )
    )

    Import-RequiredModule -Name Microsoft.Graph

    try { Select-MgProfile -Name "v1.0" | Out-Null } catch {}

    try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch {}

    # Force visible login window
    $env:AZURE_PS_DISABLE_AZURE_AD_WAM = "true"

    try {
        Write-Host "Connecting to Microsoft Graph (interactive)..." -ForegroundColor Cyan
        Connect-MgGraph -Scopes $Scopes | Out-Null
    } catch {
        Write-Warning "Interactive login failed – falling back to Device Code."
        Write-Host "Open https://microsoft.com/devicelogin and enter the shown code." -ForegroundColor Yellow
        Connect-MgGraph -UseDeviceCode -Scopes $Scopes | Out-Null
    }

    # Connection summary
    $ctx = Get-MgContext
    Write-Host ("Connected Account: {0}" -f $ctx.Account) -ForegroundColor DarkCyan
    Write-Host ("Connected Tenant : {0}" -f ($ctx.Tenant ?? $ctx.TenantId)) -ForegroundColor DarkCyan

    return $ctx
}

# ===============================
# Intune BitLocker Key Export
# ===============================

# --- Connect to Graph with required scopes ---
$ctx = Connect-GraphAlwaysPrompt
$TenantName = $ctx.Tenant -replace "[^a-zA-Z0-9\-]", "_"

# Output filename now includes tenant name
$ExportPath = "Intune_BitLocker_RecoveryKeys_$TenantName.csv"

Write-Host "Retrieving Intune managed devices..." -ForegroundColor Cyan

$ManagedDevices = Get-MgDeviceManagementManagedDevice -All |
    Select-Object `
        DeviceName,
        AzureADDeviceId,
        UserPrincipalName,
        OperatingSystem,
        EnrolledDateTime,
        LastSyncDateTime

Write-Host "Retrieving BitLocker recovery keys..." -ForegroundColor Cyan

$BitLockerKeys = Get-MgInformationProtectionBitlockerRecoveryKey -All

$Results = @()

Write-Host "Resolving computer names using AzureADDeviceId..." -ForegroundColor Cyan

foreach ($Key in $BitLockerKeys) {

    # Pull recovery password
    $KeyWithPassword = Get-MgInformationProtectionBitlockerRecoveryKey `
        -BitLockerRecoveryKeyId $Key.Id `
        -Property "key"

    $Device = $ManagedDevices | Where-Object { $_.AzureADDeviceId -eq $Key.DeviceId }

    $Results += [PSCustomObject]@{
        ComputerName    = if ($Device) { $Device.DeviceName } else { "UNKNOWN" }
        AzureADDeviceId = $Key.DeviceId
        UserPrincipal   = $Device.UserPrincipalName
        OS              = $Device.OperatingSystem
        EnrolledDate    = $Device.EnrolledDateTime
        LastSync        = $Device.LastSyncDateTime
        RecoveryKey     = $KeyWithPassword.Key
        VolumeType      = $Key.VolumeType
        CreatedDateTime = $Key.CreatedDateTime
        KeyId           = $Key.Id
    }
}

Write-Host "Exporting results to CSV..." -ForegroundColor Cyan

$Results |
    Sort-Object ComputerName |
    Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8

Write-Host "✅ Export complete: $ExportPath" -ForegroundColor Green
Write-Host "✅ Records exported: $($Results.Count)" -ForegroundColor Green