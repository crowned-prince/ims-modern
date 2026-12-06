param(
    [string]$WebView2RuntimePath = (Join-Path $PSScriptRoot 'WebView2Runtime'),
    [switch]$AllowSystemWebView2
)

$ErrorActionPreference = 'Stop'
$project = Join-Path $PSScriptRoot 'src\IMS.Modern\IMS.Modern.csproj'
$releaseRoot = Join-Path $PSScriptRoot 'release'
$output = Join-Path $releaseRoot 'IMS-Modern-Portable'
$zipPath = Join-Path $releaseRoot 'IMS-Modern-Portable-win-x64.zip'

if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    throw 'The .NET 10 SDK is needed only to BUILD the release. End users do not need .NET installed.'
}
$sdkList = (& dotnet --list-sdks) -join "`n"
if ($sdkList -notmatch '10\.\d+\.\d+') {
    throw "The .NET 10 SDK is required to build. Installed SDKs:`n$sdkList"
}

$hasBundledRuntime = Test-Path -LiteralPath (Join-Path $WebView2RuntimePath 'msedgewebview2.exe')
if (-not $hasBundledRuntime -and -not $AllowSystemWebView2) {
    throw @'
A complete no-install portable release needs the x64 WebView2 Fixed Version runtime.
Download the x64 Fixed Version .cab from Microsoft's official WebView2 page, then run:
  .\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\path\to\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
Then run .\build.ps1 again.
For a smaller build that relies on a WebView2 Runtime already present on the PC, use:
  .\build.ps1 -AllowSystemWebView2
'@
}

if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output -Recurse -Force }
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
New-Item -ItemType Directory -Path $output -Force | Out-Null

Write-Host 'Restoring NuGet packages...'
& dotnet restore $project
if ($LASTEXITCODE -ne 0) { throw 'dotnet restore failed.' }

Write-Host 'Publishing self-contained x64 Windows application...'
& dotnet publish $project -c Release -r win-x64 --self-contained true -p:Platform=x64 -p:PublishSingleFile=false -o $output
if ($LASTEXITCODE -ne 0) { throw 'dotnet publish failed.' }

if (-not (Test-Path -LiteralPath (Join-Path $output 'IMS.Modern.exe'))) {
    throw 'Publish ended but IMS.Modern.exe was not found.'
}

Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Start IMS.cmd') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Open IMS.vbs') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'PORTABLE-README.txt') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'LICENSE') -Destination $output

$workbookSource = Join-Path $PSScriptRoot 'Original\IMS.xlsm'
if (Test-Path -LiteralPath $workbookSource) {
    $workbookFolder = Join-Path $output 'Workbook'
    New-Item -ItemType Directory -Path $workbookFolder -Force | Out-Null
    Copy-Item -LiteralPath $workbookSource -Destination (Join-Path $workbookFolder 'IMS.xlsm')
}

if ($hasBundledRuntime) {
    Write-Host 'Bundling app-local WebView2 Fixed Version runtime...'
    Copy-Item -LiteralPath $WebView2RuntimePath -Destination (Join-Path $output 'WebView2Runtime') -Recurse
} else {
    Set-Content -LiteralPath (Join-Path $output 'WEBVIEW2-RUNTIME-NOT-BUNDLED.txt') -Value @'
This build does not contain the WebView2 runtime.
It only runs on PCs where a compatible Microsoft Edge WebView2 Runtime is already available.
For a no-install portable release, rebuild with the x64 WebView2 Fixed Version runtime folder present.
'@
}
Remove-Item -LiteralPath (Join-Path $output 'IMS.Modern.pdb') -Force -ErrorAction SilentlyContinue
Write-Host 'Creating portable ZIP...'
Compress-Archive -Path (Join-Path $output '*') -DestinationPath $zipPath -CompressionLevel Optimal
Write-Host ''
Write-Host 'PORTABLE RELEASE CREATED'
Write-Host "Folder: $output"
Write-Host "ZIP:    $zipPath"
if ($hasBundledRuntime) {
    Write-Host 'End users need no .NET or WebView2 installation. Keep the full folder together.'
} else {
    Write-Warning 'This build relies on WebView2 already being present on each target PC.'
}
Write-Host 'Excel mode still requires 64-bit Microsoft Excel on that PC. SQLite mode does not.'
