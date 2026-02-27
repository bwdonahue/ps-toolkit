<#
.SYNOPSIS
MSP: Infosec + Avanan (Check Point Harmony E+C) mail flow setup (idempotent, retry-enabled)

Creates/updates these rules with final order:
  1   Infosec IQ Safe Attachment Bypass            (no stop)
  2   Infosec IQ Safe Links Bypass                 (no stop)
  3   Infosec IQ Header Bypass (SCL = -1)          (no stop)
  4   Infosec Exclusion from Avanan Scanning       (STOP; stamps X-CLOUD-SEC-AV-Info)
  5   Avanan - Protect                              (EXCEPTION added; placed directly below #4)
  Last  Infosec IQ - MS Report Phishing Bypass     (STOP, Delete; forced to Count-1)

Also:
 - Appends only the Infosec CIDRs to EOP Connection Filter IPAllowList (safe append).
 - Supports -WhatIf / -Confirm and includes retry/backoff for transient EXO faults.

Docs:
 - EXO V3 module install/connect & resiliency.  https://learn.microsoft.com/.../exchange-online-powershell-v2  (About EXO V3)  [1](https://microsoft365dsc.com/resources/exchange/EXOHostedConnectionFilterPolicy/)
 - Mail-flow rules cmdlets & actions.            New-/Set-/Enable-TransportRule; actions incl. SetSCL, SetHeader*, DeleteMessage.  [4](https://learn.microsoft.com/en-us/azure/well-architected/design-guides/handle-transient-faults)[5](https://www.powershellgallery.com/packages/Posh365/0.8.1.8/Content/Public%5CEOP%5CAdd-ConnectionFilterPolicyDetail.ps1)[6](https://sc1.checkpoint.com/documents/Avanan_Admin_Guide/Topics-Harmony-Email-Collaboration-Admin-Guide/Appendix/Permitted-IP-Addresses-to-access-Check-Poin-Azure-Application.htm?TocPath=Appendix%7C_____7)[8](https://help.bullphishid.kaseya.com/help/Content/12_Safelisting_guides/Avanan_safelisting_guide.html)
 - Rule priority handling (0-based).             Get-/Set-TransportRule (0 highest; last = Count-1).  [7](https://m365corner.com/m365-powershell/new-transportrule.html)
 - EOP IP allow list append pattern.             Set-HostedConnectionFilterPolicy -IPAllowList @{ Add = ... }  [3](https://m365admin.handsontek.net/microsoft-service-health-dashboard-archive-service-health-issues-organization/)
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact='Medium')]
param(
    [Parameter(Mandatory = $false)]
    [string]$PortalShortName,

    [Parameter(Mandatory = $false)]
    [string]$BackupPath
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

Write-Host "=== Infosec + Avanan (Check Point Harmony) Mail Flow Setup ===" -ForegroundColor Cyan

# ---- 0) Ensure EXO module, then connect ----
function Install-ExchangeOnlineModule {
    [CmdletBinding()]
    param()

    $moduleName = 'ExchangeOnlineManagement'
    $mod = Get-Module -ListAvailable -Name $moduleName
    if (-not $mod) {
        Write-Verbose "Installing ExchangeOnlineManagement for CurrentUser..."
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
        $installSplat = @{
            Name         = $moduleName
            Scope        = 'CurrentUser'
            Force        = $true
            AllowClobber = $true
        }
        Install-Module @installSplat
    }
    Import-Module $moduleName -Force
}

function Connect-ExchangeOnlineSafe {
    [CmdletBinding()]
    param()
    try {
        Get-OrganizationConfig -ErrorAction Stop | Out-Null
        Write-Verbose "Already connected to Exchange Online."
    } catch {
        Write-Verbose "Connecting to Exchange Online..."
        $connectSplat = @{ ShowBanner = $false }
        Connect-ExchangeOnline @connectSplat
        Get-OrganizationConfig -ErrorAction Stop | Out-Null
        Write-Verbose "Exchange Online connection established."
    }
}

Install-ExchangeOnlineModule     # EXO V3 (REST-backed cmdlets).  [1](https://microsoft365dsc.com/resources/exchange/EXOHostedConnectionFilterPolicy/)
Connect-ExchangeOnlineSafe

# ---- 1) Inputs ----
if (-not $PortalShortName) {
    $PortalShortName = Read-Host -Prompt 'Enter Avanan/Harmony portal short name (e.g., badgerfulfillmentgroup)'
}
if ([string]::IsNullOrWhiteSpace($PortalShortName)) {
    throw "Portal short name is required."
}
if ($BackupPath) {
    if (-not (Test-Path -LiteralPath $BackupPath)) {
        New-Item -ItemType Directory -Path $BackupPath | Out-Null
    }
}

# Infosec/Avanan sender networks (CIDR)
$InfosecCidrs = @(
  '69.32.224.120/30',  # .120-.123
  '54.240.57.46/31',   # .46-.47
  '159.135.238.30/32'
)

# ---- 2) Names & constants ----
$Rule_Attach   = 'Infosec IQ Safe Attachment Bypass'      # Priority 1
$Rule_Links    = 'Infosec IQ Safe Links Bypass'           # Priority 2
$Rule_Header   = 'Infosec IQ Header Bypass'               # Priority 3
$Rule_Excl     = 'Infosec Exclusion from Avanan Scanning' # Priority 4
$Rule_Protect  = 'Avanan - Protect'                       # placed directly after Excl
$Rule_MSRpt    = 'Infosec IQ - MS Report Phishing Bypass' # always last (Count-1)

$MatchHeaderName  = 'X-PHISH'
$MatchHeaderWords = @('InfoSec Institute')

$Header_Avanan_Name  = 'X-CLOUD-SEC-AV-Info'
$Header_Avanan_Value = "$PortalShortName,office365_emails,inline"

$RecipientWords_MSRpt = @('phish@office365.microsoft.com','junk@office365.microsoft.com')
$InfosecIpWords_MSRpt = @('69.32.224.120','69.32.224.121','69.32.224.122','69.32.224.123','54.240.57.47','54.240.57.46','159.135.238.30')

# ---- 3) Optional BACKUP ----
if ($BackupPath) {
    $ts = Get-Date -Format "yyyyMMdd-HHmmss"
    $rulesBackup = Join-Path $BackupPath "TransportRules-$ts.xml"
    $eopBackup   = Join-Path $BackupPath "HostedConnectionFilterPolicy-Default-$ts.xml"

    Write-Verbose "Backing up transport rules to: $rulesBackup"
    Get-TransportRule | Export-Clixml -Path $rulesBackup

    Write-Verbose "Backing up HostedConnectionFilterPolicy(Default) to: $eopBackup"
    Get-HostedConnectionFilterPolicy -Identity 'Default' | Export-Clixml -Path $eopBackup
}

# ---- 4) Retry wrappers (transient EXO faults & throttling) ----
function Invoke-WithRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ScriptBlock]$ScriptBlock,
        [Parameter(Mandatory)][string]$Operation,
        [int]$MaxAttempts = 6,
        [int]$BaseDelaySec = 2
    )
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try { return & $ScriptBlock }
        catch {
            $msg = $_.Exception.Message
            $isLast = ($attempt -eq $MaxAttempts)
            $retryable = ($msg -match 'server side error' -or $msg -match '\b(429|5\d\d)\b' -or
                          $msg -match 'timeout' -or $msg -match 'temporar(y|ily) unavailable')
            if (-not $retryable -or $isLast) {
                Write-Error "[$Operation] failed ($attempt/$MaxAttempts): $msg"
                throw
            }
            $delay = [math]::Min($BaseDelaySec * [math]::Pow(2, $attempt - 1), 60)
            Write-Verbose "[$Operation] transient: $msg  → retry in ${delay}s..."
            Start-Sleep -Seconds $delay
            Start-Sleep -Milliseconds (Get-Random -Minimum 50 -Maximum 500)  # jitter
        }
    }
}

function Invoke-EXO {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ScriptBlock]$Script,
        [Parameter(Mandatory)][string]$Operation
    )
    Invoke-WithRetry -ScriptBlock $Script -Operation $Operation -MaxAttempts 6 -BaseDelaySec 2 | Out-Null
}

# ---- 5) Idempotent upsert for transport rules ----
function Set-OrCreate-TransportRuleByName {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [Parameter(Mandatory)][string]$Name,
        [hashtable]$SetParams,
        [hashtable]$NewParams,
        [int]$Priority = -1,              # -1 = leave as-is
        [bool]$StopRuleProcessing = $false,
        [string]$Mode = 'Enforce'
    )

    $existing = Get-TransportRule -Identity $Name -ErrorAction SilentlyContinue

    if ($existing) {
        $setSplat = @{ Identity = $Name; Mode = $Mode }
        if ($SetParams) { $setSplat += $SetParams }

        if ($PSCmdlet.ShouldProcess("Transport Rule '$Name'","Update")) {
            Invoke-EXO -Operation "Set-TransportRule:$Name" -Script { Set-TransportRule @setSplat }
            if ($Priority -ge 0) {
                $prioSplat = @{ Identity = $Name; Priority = $Priority }
                Invoke-EXO -Operation "Set-TransportRule:Priority:$Name" -Script { Set-TransportRule @prioSplat }
            }
            $stopSplat = @{ Identity = $Name; StopRuleProcessing = $StopRuleProcessing }
            Invoke-EXO -Operation "Set-TransportRule:StopFlag:$Name" -Script { Set-TransportRule @stopSplat }
            $enableSplat = @{ Identity = $Name }
            Invoke-EXO -Operation "Enable-TransportRule:$Name" -Script { Enable-TransportRule @enableSplat }
        }
    }
    else {
        $newSplat = @{ Name = $Name; Mode = $Mode }
        if ($Priority -ge 0) { $newSplat.Priority = $Priority }
        if ($NewParams) { $newSplat += $NewParams } else { $newSplat += $SetParams }

        if ($PSCmdlet.ShouldProcess("Transport Rule '$Name'","Create")) {
            Invoke-EXO -Operation "New-TransportRule:$Name" -Script { New-TransportRule @newSplat }
            $stopSplat2 = @{ Identity = $Name; StopRuleProcessing = $StopRuleProcessing }
            Invoke-EXO -Operation "Set-TransportRule:StopFlag:$Name" -Script { Set-TransportRule @stopSplat2 }
            $enableSplat2 = @{ Identity = $Name }
            Invoke-EXO -Operation "Enable-TransportRule:$Name" -Script { Enable-TransportRule @enableSplat2 }
        }
    }
}

function Move-Rule-ToEnd {
    [CmdletBinding(SupportsShouldProcess=$true)]
    param([Parameter(Mandatory)][string]$RuleName)

    for ($i=1; $i -le 3; $i++) {
        $count = (Get-TransportRule | Measure-Object).Count
        $last  = [Math]::Max($count - 1, 0)
        if ($PSCmdlet.ShouldProcess("Transport Rule '$RuleName'","Move to $last")) {
            $prioSplat = @{ Identity = $RuleName; Priority = $last }
            Invoke-EXO -Operation "Set-TransportRule:Priority:$RuleName:last=$last" -Script { Set-TransportRule @prioSplat }
        }
        $rule = Get-TransportRule -Identity $RuleName -ErrorAction SilentlyContinue
        if ($rule -and $rule.Priority -eq $last) { return }
        Start-Sleep -Seconds 1
    }
}

function Show-RuleIfExists {
    param([Parameter(Mandatory)][string]$Name, [string[]]$Properties = @('Name','Priority','Enabled','StopRuleProcessing'))
    $r = Get-TransportRule -Identity $Name -ErrorAction SilentlyContinue
    if ($r) { $r | Select-Object $Properties | Format-List }
    else     { Write-Host "   (Rule '$Name' not present — run without -WhatIf to create/apply.)" -ForegroundColor Yellow }
}

# ---- 6) Create/Update the 4 Infosec rules (priorities 1–4) ----

$attachCall = @{
  Name               = $Rule_Attach
  SetParams          = @{
    HeaderContainsMessageHeader = $MatchHeaderName
    HeaderContainsWords         = $MatchHeaderWords
    SetHeaderName               = 'X-MS-Exchange-Organization-SkipSafeAttachmentProcessing'
    SetHeaderValue              = '1'
  }
  Priority           = 1
  StopRuleProcessing = $false
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @attachCall   # New/Set-TransportRule; Set header action. [4](https://learn.microsoft.com/en-us/azure/well-architected/design-guides/handle-transient-faults)[8](https://help.bullphishid.kaseya.com/help/Content/12_Safelisting_guides/Avanan_safelisting_guide.html)

$linksCall = @{
  Name               = $Rule_Links
  SetParams          = @{
    HeaderContainsMessageHeader = $MatchHeaderName
    HeaderContainsWords         = $MatchHeaderWords
    SetHeaderName               = 'X-MS-Exchange-Organization-SkipSafeLinksProcessing'
    SetHeaderValue              = '1'
  }
  Priority           = 2
  StopRuleProcessing = $false
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @linksCall    # New/Set-TransportRule; Set header action. [4](https://learn.microsoft.com/en-us/azure/well-architected/design-guides/handle-transient-faults)[8](https://help.bullphishid.kaseya.com/help/Content/12_Safelisting_guides/Avanan_safelisting_guide.html)

$headerCall = @{
  Name               = $Rule_Header
  SetParams          = @{
    HeaderContainsMessageHeader = $MatchHeaderName
    HeaderContainsWords         = $MatchHeaderWords
    SetSCL                      = -1
  }
  Priority           = 3
  StopRuleProcessing = $false
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @headerCall   # SetSCL -1 = Bypass Spam Filtering. [4](https://learn.microsoft.com/en-us/azure/well-architected/design-guides/handle-transient-faults)

$exclCall = @{
  Name               = $Rule_Excl
  SetParams          = @{
    SenderIpRanges = $InfosecCidrs
    SetHeaderName  = $Header_Avanan_Name
    SetHeaderValue = $Header_Avanan_Value
  }
  Priority           = 4
  StopRuleProcessing = $true
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @exclCall     # Stamp X‑CLOUD‑SEC‑AV‑Info; Stop=True. [4](https://learn.microsoft.com/en-us/azure/well-architected/design-guides/handle-transient-faults)

# ---- 7) EOP Connection Filter: append allow-list IPs (no clobber) ----
$policy  = Get-HostedConnectionFilterPolicy -Identity 'Default'
$current = @($policy.IPAllowList)
$toAdd   = @()
foreach ($cidr in $InfosecCidrs) {
    if ($current -notcontains $cidr) { $toAdd += $cidr }
}
if ($toAdd.Count -gt 0) {
    if ($PSCmdlet.ShouldProcess("HostedConnectionFilterPolicy 'Default'","Add IPAllowList: $($toAdd -join ', ')")) {
        $eopSplat = @{ Identity = 'Default'; IPAllowList = @{ Add = $toAdd } }
        Invoke-EXO -Operation "Set-HostedConnectionFilterPolicy:Append" -Script { Set-HostedConnectionFilterPolicy @eopSplat }
        Write-Host "EOP Connection Filter (Default) appended: $($toAdd -join ', ')" -ForegroundColor Green
    }
} else {
    Write-Host "EOP Connection Filter already contains all Infosec CIDRs." -ForegroundColor Yellow
}

# ---- 8) MS Report Phishing Bypass (always moved to end) ----
$msRptCall = @{
  Name               = $Rule_MSRpt
  SetParams          = @{
    AnyOfRecipientAddressContainsWords = $RecipientWords_MSRpt
    SubjectOrBodyContainsWords         = $InfosecIpWords_MSRpt
    DeleteMessage                      = $true
  }
  Priority           = ((Get-TransportRule | Measure-Object).Count - 1)  # provisional
  StopRuleProcessing = $true
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @msRptCall
Move-Rule-ToEnd -RuleName $Rule_MSRpt          # verified “Count-1” placement (idempotent). [7](https://m365corner.com/m365-powershell/new-transportrule.html)

# ---- 9) Update "Avanan - Protect": add exception & place directly under the Exclusion rule ----
# ExceptIf header 'X-PHISH' includes 'InfoSec Institute'
$ProtectSetParams = @{
  ExceptIfHeaderContainsMessageHeader = 'X-PHISH'
  ExceptIfHeaderContainsWords         = @('InfoSec Institute')
}
$protectCall = @{
  Name               = $Rule_Protect
  SetParams          = $ProtectSetParams
  Priority           = -1    # do not change here; place it relatively below the Excl rule next
  StopRuleProcessing = $false
  Mode               = 'Enforce'
}
Set-OrCreate-TransportRuleByName @protectCall  # Add the exception on existing Protect. [5](https://www.powershellgallery.com/packages/Posh365/0.8.1.8/Content/Public%5CEOP%5CAdd-ConnectionFilterPolicyDetail.ps1)

# Relative placement: "Avanan - Protect" directly BELOW the Exclusion rule
$exclusion = Get-TransportRule -Identity $Rule_Excl -ErrorAction SilentlyContinue
if ($exclusion) {
    $desired = $exclusion.Priority + 1
} else {
    $desired = 5  # fallback during -WhatIf or transient read
}
$count   = (Get-TransportRule | Measure-Object).Count
$max     = [Math]::Max($count - 1, 0)
$desired = [Math]::Min([Math]::Max($desired, 0), $max)

# Build readable labels without interpolation gotchas
$targetLabel = ('Transport Rule ''{0}''' -f $Rule_Protect)   # -> Transport Rule 'Avanan - Protect'
$actionLabel = ('Set to priority {0}' -f $desired)

if ($PSCmdlet.ShouldProcess($targetLabel, $actionLabel)) {
    $prioProtectSplat = @{ Identity = $Rule_Protect; Priority = $desired }
    Invoke-EXO -Operation ('Set-TransportRule:Priority:{0}:{1}' -f $Rule_Protect, $desired) -Script {
        Set-TransportRule @prioProtectSplat
    }
}

# ---- 10) Summary (no "not found" noise during WhatIf) ----
Write-Host "`n=== FINAL MAIL FLOW RULE ORDER (selected) ===" -ForegroundColor Cyan
Get-TransportRule | Where-Object Name -in @(
  $Rule_Attach, $Rule_Links, $Rule_Header, $Rule_Excl, $Rule_Protect, $Rule_MSRpt
) | Sort-Object Priority | Format-Table Name,Priority,Enabled,StopRuleProcessing -AutoSize

Write-Host "`n--- Rule Details ---" -ForegroundColor Cyan
Show-RuleIfExists -Name $Rule_Attach  -Properties @('Name','Priority','SetHeaderName','SetHeaderValue','StopRuleProcessing')
Show-RuleIfExists -Name $Rule_Links   -Properties @('Name','Priority','SetHeaderName','SetHeaderValue','StopRuleProcessing')
Show-RuleIfExists -Name $Rule_Header  -Properties @('Name','Priority','HeaderContainsMessageHeader','HeaderContainsWords','SetSCL','StopRuleProcessing')
Show-RuleIfExists -Name $Rule_Excl    -Properties @('Name','Priority','SenderIpRanges','SetHeaderName','SetHeaderValue','StopRuleProcessing')
Show-RuleIfExists -Name $Rule_Protect -Properties @('Name','Priority','ExceptIfHeaderContainsMessageHeader','ExceptIfHeaderContainsWords')
Show-RuleIfExists -Name $Rule_MSRpt   -Properties @('Name','Priority','AnyOfRecipientAddressContainsWords','SubjectOrBodyContainsWords','DeleteMessage','StopRuleProcessing')

Write-Host "`nEOP Connection Filter (Default) - IPAllowList snapshot:" -ForegroundColor Cyan
(Get-HostedConnectionFilterPolicy -Identity 'Default').IPAllowList