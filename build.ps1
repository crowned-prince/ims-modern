param(
    [string]$WebView2RuntimePath = (Join-Path $PSScriptRoot 'WebView2Runtime'),
    [switch]$AllowInstalledWebView2,
    [switch]$IncludePrivateUserDatabase,
    [string]$PythonLauncher = 'py',
    [string]$PythonVersion = '3.11'
)

$ErrorActionPreference = 'Stop'
$project = Join-Path $PSScriptRoot 'src\IMS.Modern\IMS.Modern.csproj'
$releaseRoot = Join-Path $PSScriptRoot 'release'
$output = Join-Path $releaseRoot 'IMS-Unified-Portable'
$zipPath = Join-Path $releaseRoot 'IMS-Unified-Portable-win-x64.zip'
$sidecarBuild = Join-Path $releaseRoot '_DataBridgeSidecar'

if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    throw 'The .NET 10 SDK is required on the BUILD computer only. End users do not install .NET.'
}
$sdkList = (& dotnet --list-sdks) -join "`n"
if ($sdkList -notmatch '10\.\d+\.\d+') { throw "Install the .NET 10 SDK on the build computer first.`n$sdkList" }

$hasFixedRuntime = Test-Path -LiteralPath (Join-Path $WebView2RuntimePath 'msedgewebview2.exe')
if (-not $hasFixedRuntime -and -not $AllowInstalledWebView2) {
    throw @'
A complete portable release needs Microsoft's x64 WebView2 Fixed Version runtime CAB.
Download it from https://developer.microsoft.com/microsoft-edge/webview2/ then run:
  .\scripts\Prepare-WebView2Runtime.ps1 -CabPath "C:\Downloads\Microsoft.WebView2.FixedVersionRuntime.x64.cab"
Then run .\build.ps1 again.
For a smaller development-only release that depends on WebView2 already installed on each PC, use -AllowInstalledWebView2.
'@
}

if (Test-Path -LiteralPath $releaseRoot) { Remove-Item -LiteralPath $releaseRoot -Recurse -Force }
New-Item -ItemType Directory -Path $output -Force | Out-Null

Write-Host '1/4 - Building the DataBridge Python sidecar (self-contained onedir package)...' -ForegroundColor Cyan
$sidecarScript = Join-Path $PSScriptRoot 'DataBridge\build_sidecar.ps1'
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $sidecarScript -PythonLauncher $PythonLauncher -PythonVersion $PythonVersion -OutputDirectory $sidecarBuild
if ($LASTEXITCODE -ne 0) { throw 'The DataBridge sidecar build failed.' }
if (-not (Test-Path (Join-Path $sidecarBuild 'IMS.DataBridge.exe'))) { throw 'DataBridge sidecar executable was not produced.' }

Write-Host '2/4 - Restoring and publishing the x64 self-contained IMS Modern host...' -ForegroundColor Cyan
& dotnet restore $project
if ($LASTEXITCODE -ne 0) { throw 'NuGet restore failed.' }
& dotnet publish $project -c Release -r win-x64 --self-contained true -p:Platform=x64 -p:PublishSingleFile=false -o $output
if ($LASTEXITCODE -ne 0) { throw 'The C# application publish failed.' }
if (-not (Test-Path (Join-Path $output 'IMS.Modern.exe'))) { throw 'The main IMS executable is missing after publish.' }

Write-Host '3/4 - Assembling launchers, local browser runtime and both application modules...' -ForegroundColor Cyan
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Start IMS.cmd') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Open IMS.vbs') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'PORTABLE-README.txt') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'LICENSE') -Destination $output
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'THIRD_PARTY_NOTICES.md') -Destination $output
New-Item -ItemType Directory -Path (Join-Path $output 'DataBridge') -Force | Out-Null
Copy-Item -Path (Join-Path $sidecarBuild '*') -Destination (Join-Path $output 'DataBridge') -Recurse

$workbookSource = Join-Path $PSScriptRoot 'Original\IMS.xlsm'
if (Test-Path -LiteralPath $workbookSource) {
    $workbookFolder = Join-Path $output 'Workbook'
    New-Item -ItemType Directory -Path $workbookFolder -Force | Out-Null
    Copy-Item -LiteralPath $workbookSource -Destination (Join-Path $workbookFolder 'IMS.xlsm')
}

if ($IncludePrivateUserDatabase) {
    $privateDatabase = Join-Path $PSScriptRoot 'UserData\IMS-Local.db'
    if (-not (Test-Path -LiteralPath $privateDatabase)) { throw 'Private SQLite database was requested but UserData\IMS-Local.db was not found.' }
    $dataFolder = Join-Path $output 'PrivateData'
    New-Item -ItemType Directory -Path $dataFolder -Force | Out-Null
    Copy-Item -LiteralPath $privateDatabase -Destination (Join-Path $dataFolder 'IMS-Local.db')
    Set-Content -LiteralPath (Join-Path $dataFolder 'PRIVATE-DATA.txt') -Value 'This is private business data. Do not upload this portable folder to a public repository or distribute it to other users.' -Encoding UTF8
}

if ($hasFixedRuntime) {
    Copy-Item -LiteralPath $WebView2RuntimePath -Destination (Join-Path $output 'WebView2Runtime') -Recurse
} else {
    Set-Content -LiteralPath (Join-Path $output 'WEBVIEW2-RUNTIME-NOT-BUNDLED.txt') -Value 'This development build requires a compatible WebView2 Evergreen runtime installed on the client PC. It does not meet the no-install user deployment target.'
}

$runtimeReadme = @'
IMS UNIFIED PORTABLE
- IMS Modern desktop host: IMS.Modern.exe
- Integrated data preparation and local AI analyst: DataBridge\IMS.DataBridge.exe (started by IMS Modern)
- Workbook starter copy: Workbook\IMS.xlsm
- The Excel source and SQLite source are selected separately at startup.
- No automatic two-way Excel/SQLite synchronization is performed.
- DataBridge receives a sanitized, read-only snapshot of the active source.
- AI Analyst requires local Ollama and an installed model; neither is bundled.
- Excel mode requires 64-bit Microsoft Excel. SQLite mode does not.
'@
Set-Content -LiteralPath (Join-Path $output 'UNIFIED-APP.txt') -Value $runtimeReadme -Encoding UTF8

Write-Host '4/4 - Creating the distributable ZIP...' -ForegroundColor Cyan
Compress-Archive -Path (Join-Path $output '*') -DestinationPath $zipPath -CompressionLevel Optimal
if (-not (Test-Path -LiteralPath $zipPath)) { throw 'Portable ZIP was not created.' }

Write-Host ''
Write-Host 'IMS UNIFIED PORTABLE RELEASE CREATED' -ForegroundColor Green
Write-Host "Folder: $output"
Write-Host "ZIP:    $zipPath"
if ($hasFixedRuntime) {
    Write-Host 'Users need no .NET, Python, Node.js, Visual Studio or separate WebView2 installation.' -ForegroundColor Green
} else {
    Write-Warning 'This dev build relies on WebView2 already being installed on client PCs.'
}
if ($IncludePrivateUserDatabase) { Write-Warning 'The private SQLite database was deliberately included. Do not publish/share this ZIP.' }
Write-Host 'Ollama + a local model must be installed separately to use AI Analyst.'
Write-Host 'Excel mode requires 64-bit Excel. SQLite mode works without Excel.'
