$ErrorActionPreference = 'Stop'
Set-Location (Split-Path -Parent $PSScriptRoot)
$root = (Get-Location).Path
$vswhere = Join-Path ([Environment]::GetEnvironmentVariable('ProgramFiles(x86)')) 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products * -property installationPath
if (!$vs) { throw 'Visual Studio installation not found' }
$disable = Join-Path $vs 'Common7\IDE\CommonExtensions\Microsoft\VSI\DisableOutOfProcBuild\DisableOutOfProcBuild.exe'
if (!(Test-Path $disable)) { throw 'Visual Studio Installer Projects extension not found' }
Push-Location (Split-Path $disable)
try {
    & $disable
    if ($LASTEXITCODE -ne 0) { throw 'DisableOutOfProcBuild failed' }
} finally { Pop-Location }
if (!$env:MANIFEST_THUMBPRINT) { throw 'Missing CI certificate thumbprint' }
$project = Join-Path $root 'CalDavSynchronizer\CalDavSynchronizer.csproj'
$xml = [xml](Get-Content -LiteralPath $project -Raw)
$ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$ns.AddNamespace('m', $xml.DocumentElement.NamespaceURI)
$xml.SelectSingleNode('//m:ManifestCertificateThumbprint', $ns).InnerText = $env:MANIFEST_THUMBPRINT
$xml.SelectSingleNode('//m:ManifestTimestampUrl', $ns).InnerText = ''
$xml.Save($project)
$vdproj = Join-Path $root 'CalDavSynchronizer.Setup\CalDavSynchronizer.Setup.vdproj'
$vd = Get-Content -LiteralPath $vdproj -Raw
$vd = $vd -replace '(?m)("PackageCode" = "8:)\{[^}]+\}"', ('$1{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}"')
[IO.File]::WriteAllText($vdproj, $vd, [Text.UTF8Encoding]::new($true))
$log = Join-Path $root 'installer-build.log'
$devenv = Join-Path $vs 'Common7\IDE\devenv.com'
& $devenv (Join-Path $root 'CalDavSynchronizer.sln') /Build 'Release|Any CPU' /Project 'CalDavSynchronizer.Setup' /ProjectConfig 'Release' /Out $log
$buildExit = $LASTEXITCODE
if (Test-Path $log) { Get-Content $log -Tail 100 }
if ($buildExit -ne 0) { throw "Installer build failed: $buildExit" }
$release = Join-Path $root 'CalDavSynchronizer.Setup\Release'
$msi = Join-Path $release 'CalDavSynchronizer.Setup.msi'
$setup = Join-Path $release 'setup.exe'
foreach ($file in @($msi,$setup)) { if (!(Test-Path $file)) { throw "Missing installer output: $file" } }
# Use Windows PowerShell for Windows Installer COM.
& powershell.exe -NoProfile -File (Join-Path $root 'scripts\Verify-Msi.ps1') -Msi $msi
if ($LASTEXITCODE -ne 0) { throw 'MSI metadata check failed' }
$extract = Join-Path $env:RUNNER_TEMP 'msi-admin-extract'
New-Item -ItemType Directory -Force $extract | Out-Null
$extractLog = Join-Path $root 'installer-extract.log'
$args = '/a "{0}" /qn TARGETDIR="{1}" /l*v "{2}"' -f $msi,$extract,$extractLog
$proc = Start-Process msiexec.exe -ArgumentList $args -Wait -PassThru
if ($proc.ExitCode -ne 0) { Get-Content $extractLog -Tail 100; throw "MSI extraction failed: $($proc.ExitCode)" }
$bin = Join-Path $root 'CalDavSynchronizer\bin\Release'
foreach ($name in @('CalDavSynchronizer.dll','CalDavSynchronizer.dll.manifest','CalDavSynchronizer.vsto')) {
    $match = @(Get-ChildItem $extract -Recurse -File -Filter $name)
    if ($match.Count -ne 1) { throw "Expected exactly one $name in MSI, got $($match.Count)" }
    if ((Get-FileHash $match[0].FullName).Hash -ne (Get-FileHash (Join-Path $bin $name)).Hash) { throw "MSI payload differs from Release output: $name" }
}
$installedDll = @(Get-ChildItem $extract -Recurse -File -Filter 'CalDavSynchronizer.dll')[0].FullName
$assemblyVersion = [Reflection.AssemblyName]::GetAssemblyName($installedDll).Version.ToString()
if ($assemblyVersion -ne '4.7.3.0') { throw "Unexpected MSI assembly version: $assemblyVersion" }
$fileVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo($installedDll).FileVersion
if ($fileVersion -ne '4.7.3.0') { throw "Unexpected MSI DLL file version: $fileVersion" }
# Smoke check that the packaged DLL contains the current WPF mapping labels, not the legacy view.
$bytes = [IO.File]::ReadAllBytes($installedDll)
$utf8 = [Text.Encoding]::UTF8.GetString($bytes)
$utf16 = [Text.Encoding]::Unicode.GetString($bytes)
foreach ($label in @('Attachment mapping','Calendar size and diagnostics','Maximum plain text body (KiB; truncate if exceeded)')) {
    if (!$utf8.Contains($label) -and !$utf16.Contains($label)) { throw "Packaged DLL missing mapping UI label: $label" }
}
if ($utf8.Contains('Outbound event performance and size limits') -or $utf16.Contains('Outbound event performance and size limits')) { throw 'Packaged DLL still contains the legacy mapping UI label' }
$commit = (& git rev-parse HEAD).Trim()
if ($LASTEXITCODE -ne 0) { throw 'Cannot identify source revision' }
$buildInfo = @(
    "ProductVersion=4.7.3"
    "AssemblyVersion=$assemblyVersion"
    "ProductCode={718C575D-FB92-4292-8E68-29A76DB8D87D}"
    "Commit=$commit"
    "RunId=$env:GITHUB_RUN_ID"
    "CalDavSynchronizer.dll.SHA256=$((Get-FileHash -LiteralPath $installedDll -Algorithm SHA256).Hash)"
)
$buildInfo | Write-Host
Write-Host 'MSI packaged mapping UI labels verified.'
$out = Join-Path $root 'installer-output'
New-Item -ItemType Directory -Force $out | Out-Null
Copy-Item (Join-Path $release '*') $out -Recurse -Force
Copy-Item (Join-Path $env:RUNNER_TEMP 'development-publisher.cer') $out
Copy-Item (Join-Path $root 'scripts\Install-Custom.ps1') $out
Copy-Item (Join-Path $root 'INSTALL-CUSTOM.md') $out
$buildInfo | Set-Content (Join-Path $out 'BUILD-INFO.txt')
Get-ChildItem $out -File | Get-FileHash -Algorithm SHA256 | ForEach-Object { "$($_.Hash)  $(Split-Path $_.Path -Leaf)" } | Set-Content (Join-Path $out 'SHA256SUMS.txt')
