param([Parameter(Mandatory=$true)][string]$Msi)
$ErrorActionPreference = 'Stop'
$installer = New-Object -ComObject WindowsInstaller.Installer
$db = $installer.GetType().InvokeMember('OpenDatabase','InvokeMethod',$null,$installer,@($Msi,0))
function Get-MsiProperty([string]$name) {
    $query = 'SELECT '+[char]96+'Value'+[char]96+' FROM '+[char]96+'Property'+[char]96+' WHERE '+[char]96+'Property'+[char]96+"='$name'"
    $view = $db.GetType().InvokeMember('OpenView','InvokeMethod',$null,$db,@($query))
    $view.GetType().InvokeMember('Execute','InvokeMethod',$null,$view,$null) | Out-Null
    $row = $view.GetType().InvokeMember('Fetch','InvokeMethod',$null,$view,$null)
    if ($row) { $row.GetType().InvokeMember('StringData','GetProperty',$null,$row,@(1)) }
}
if ((Get-MsiProperty 'UpgradeCode') -ne '{691063F4-DD9A-4264-948D-3FBD2565572C}') { throw 'Incorrect upgrade identity' }
if ((Get-MsiProperty 'ProductVersion') -ne '4.7.3') { throw 'Incorrect product version' }
if ((Get-MsiProperty 'ProductCode') -ne '{718C575D-FB92-4292-8E68-29A76DB8D87D}') { throw 'Incorrect product code' }
Write-Host "MSI product version: $(Get-MsiProperty 'ProductVersion'); product code: $(Get-MsiProperty 'ProductCode')"
Write-Host 'MSI upgrade identity and version verified.'
