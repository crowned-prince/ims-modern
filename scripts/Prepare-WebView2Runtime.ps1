param(
    [Parameter(Mandatory = $true)]
    [string]$CabPath,
    [string]$DestinationPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'WebView2Runtime')
)

$ErrorActionPreference = 'Stop'
$cab = (Resolve-Path -LiteralPath $CabPath).Path
$destination = [System.IO.Path]::GetFullPath($DestinationPath)
if ([System.IO.Path]::GetExtension($cab) -ne '.cab') { throw 'Supply the x64 WebView2 Fixed Version runtime .cab downloaded from Microsoft.' }
if (Test-Path -LiteralPath $destination) { Remove-Item -LiteralPath $destination -Recurse -Force }
New-Item -ItemType Directory -Path $destination -Force | Out-Null

Write-Host 'Extracting Microsoft WebView2 Fixed Version runtime...'
& "$env:WINDIR\System32\expand.exe" $cab '-F:*' $destination
if ($LASTEXITCODE -ne 0) { throw 'Windows expand.exe failed while extracting the runtime CAB.' }

$runtimeExe = Get-ChildItem -LiteralPath $destination -Filter 'msedgewebview2.exe' -File -Recurse | Select-Object -First 1
if (-not $runtimeExe) { throw 'The CAB did not contain msedgewebview2.exe. Make sure you downloaded the x64 Fixed Version runtime, not the Evergreen installer.' }
$runtimeRoot = $runtimeExe.Directory.FullName
if ($runtimeRoot -ne $destination) {
    $temp = Join-Path $destination '_normalize'
    New-Item -ItemType Directory -Path $temp -Force | Out-Null
    Get-ChildItem -LiteralPath $runtimeRoot -Force | Move-Item -Destination $temp
    Get-ChildItem -LiteralPath $temp -Force | Move-Item -Destination $destination
    Remove-Item -LiteralPath $temp -Force
}
$finalExe = Join-Path $destination 'msedgewebview2.exe'
if (-not (Test-Path $finalExe)) { throw 'WebView2 runtime normalization did not produce the executable at the runtime root.' }
$version = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($finalExe).FileVersion
Set-Content -LiteralPath (Join-Path $destination 'WEBVIEW2-VERSION.txt') -Value "Microsoft Edge WebView2 Fixed Version x64`r`nFile version: $version`r`n" -Encoding UTF8
Write-Host "WebView2 runtime prepared: $destination ($version)"
