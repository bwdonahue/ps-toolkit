
# Run in an elevated PowerShell session with RSAT ActiveDirectory installed
Import-Module ActiveDirectory

# Collect latest BitLocker recovery info for each computer
$rows = Get-ADComputer -Filter * -Properties DistinguishedName | ForEach-Object {
    $computer = $_

    # Query BitLocker recovery child objects under the computer
    $recoveryObjects = Get-ADObject -Filter 'objectClass -eq "msFVE-RecoveryInformation"' -SearchBase $computer.DistinguishedName -Properties msFVE-RecoveryPassword, msFVE-RecoveryGuid, msFVE-VolumeGuid, whenCreated | Sort-Object -Property whenCreated -Descending

    $latest = $recoveryObjects | Select-Object -First 1
    if ($latest) {
        # Build Details string (VolumeGuid + DateAdded)
        $detailsParts = @()
        if ($latest.'msFVE-VolumeGuid') { $detailsParts += "VolumeGuid=$($latest.'msFVE-VolumeGuid')" }
        if ($latest.whenCreated)        { $detailsParts += "DateAdded=$($latest.whenCreated.ToString('yyyy-MM-dd HH:mm:ss'))" }
        $detailsString = $detailsParts -join "; "

        [PSCustomObject]@{
            ComputerName = $computer.Name
            PasswordID   = $latest.'msFVE-RecoveryGuid'      # GUID shown as "Password ID" in ADUC
            BitLockerKey = $latest.'msFVE-RecoveryPassword'  # Numeric recovery password
            Details      = $detailsString
        }
    }
}

# Export to CSV (Excel-readable)
$path = "C:\Exports\BitLocker-Recovery-Latest.csv"
$destFolder = Split-Path $path
if (-not (Test-Path $destFolder)) { New-Item -ItemType Directory -Path $destFolder | Out-Null }
$rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8

Write-Host "Export completed: $path"
``
