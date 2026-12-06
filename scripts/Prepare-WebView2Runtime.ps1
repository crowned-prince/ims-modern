param(
    [Parameter(Mandatory = $true)]
    [string]$CabPath,
    [string]$DestinationPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'WebView2Runtime')
)

$ErrorActionPreference = 'Stop'
$cab = (Resolve-Path -LiteralPath $CabPath).Path
$destination = [System.IO.Path]::GetFullPath($DestinationPath)

if ([System.IO.Path]::GetExtension($cab) -ne '.cab') {
    throw 'The WebView2 Fixed Version package must be a .cab file.'
}
if (Test-Path -LiteralPath $destination) {
    Remove-Item -LiteralPath $destination -Recurse -Force
}
New-Item -ItemType Directory -Path $destination -Force | Out-Null

Write-Host 'Extracting WebView2 Fixed Version runtime...'
& "$env:WINDIR\System32\expand.exe" $cab '-F:*' $destination
if ($LASTEXITCODE -ne 0) { throw 'expand.exe failed to extract the WebView2 CAB.' }

$runtimeExe = Get-ChildItem -LiteralPath $destination -Filter 'msedgewebview2.exe' -File -Recurse | Select-Object -First 1
if (-not $runtimeExe) {
    throw 'msedgewebview2.exe was not found. Confirm you downloaded the x64 Fixed Version runtime CAB.'
}

# Normalize the package so msedgewebview2.exe is directly inside WebView2Runtime.
$runtimeRoot = $runtimeExe.Directory.FullName
if ($runtimeRoot -ne $destination) {
    $staging = Join-Path $destination '_runtime-root'
    New-Item -ItemType Directory -Path $staging -Force | Out-Null
    Get-ChildItem -LiteralPath $runtimeRoot -Force | Move-Item -Destination $staging
    Get-ChildItem -LiteralPath $staging -Force | Move-Item -Destination $destination
    Remove-Item -LiteralPath $staging -Force
}

$finalExe = Join-Path $destination 'msedgewebview2.exe'
if (-not (Test-Path -LiteralPath $finalExe)) {
    throw 'Runtime extraction completed but the expected root executable is missing.'
}
$version = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($finalExe).FileVersion
Set-Content -LiteralPath (Join-Path $destination 'WEBVIEW2-VERSION.txt') -Value "Microsoft WebView2 Fixed Version x64`r`nFile version: $version`r`nSource: Microsoft Edge WebView2 download page`r`n"
Write-Host "WebView2 runtime prepared at: $destination"
Write-Host "Version: $version"
Write-Host 'Keep this folder beside IMS.Modern.exe in the portable release.'
