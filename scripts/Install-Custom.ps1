$ErrorActionPreference = 'Stop'
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { throw 'Close Outlook completely before installing.' }
$msi = Join-Path $PSScriptRoot 'CalDavSynchronizer.Setup.msi'
if (!(Test-Path $msi)) { throw 'Installer MSI not found beside this script.' }
$backup = Join-Path $env:LOCALAPPDATA ('CalDavSynchronizer-UpgradeBackups\' + (Get-Date -Format 'yyyyMMdd-HHmmss-fff'))
New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($scope in @('LOCALAPPDATA','APPDATA')) {
    $source = Join-Path ([Environment]::GetEnvironmentVariable($scope)) 'CalDavSynchronizer'
    if (Test-Path $source) {
        Copy-Item -LiteralPath $source -Destination (Join-Path $backup $scope) -Recurse
    }
}
if (Test-Path 'HKCU:\Software\CalDavSynchronizer') {
    & reg.exe export 'HKCU\Software\CalDavSynchronizer' (Join-Path $backup 'GlobalSettings.reg') /y
    if ($LASTEXITCODE -ne 0) { throw 'Registry backup failed; installation not started.' }
}
Write-Host "Backup: $backup"
Write-Host 'Use the SAME installation scope (Just me or Everyone) as your existing installation.'
Write-Host 'No trust settings are changed by this script. Follow your organization policy.'
$setup = Join-Path $PSScriptRoot 'setup.exe'
if (Test-Path $setup) {
    $process = Start-Process $setup -Wait -PassThru
} else {
    $process = Start-Process msiexec.exe -ArgumentList ('/i "' + $msi + '"') -Wait -PassThru
}
if ($process.ExitCode -notin @(0,3010,1641)) { throw "Installer exited with $($process.ExitCode). Backup retained at $backup" }
Write-Host 'Installer finished. Check the profiles in Outlook before enabling synchronization.'
