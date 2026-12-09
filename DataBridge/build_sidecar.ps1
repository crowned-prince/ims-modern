param(
    [string]$PythonLauncher = 'py',
    [string]$PythonVersion = '3.11',
    [string]$OutputDirectory = (Join-Path $PSScriptRoot 'sidecar-package')
)

$ErrorActionPreference = 'Stop'
$venv = Join-Path $PSScriptRoot '.venv-build'
$specDirectory = Join-Path $PSScriptRoot '.pyinstaller'
$workDirectory = Join-Path $PSScriptRoot '.pyinstaller-work'
$distDirectory = Join-Path $PSScriptRoot '.pyinstaller-dist'

if (-not (Get-Command $PythonLauncher -ErrorAction SilentlyContinue)) {
    throw "Python launcher '$PythonLauncher' was not found. Install Python $PythonVersion x64 on the BUILD machine only."
}

if (-not (Test-Path $venv)) {
    & $PythonLauncher -$PythonVersion -m venv $venv
    if ($LASTEXITCODE -ne 0) { throw 'Could not create the DataBridge build virtual environment.' }
}
$python = Join-Path $venv 'Scripts\python.exe'
if (-not (Test-Path $python)) { throw "Build Python was not found: $python" }

Write-Host 'Installing DataBridge dependencies for the build machine...'
& $python -m pip install --upgrade pip wheel
if ($LASTEXITCODE -ne 0) { throw 'pip bootstrap failed.' }
& $python -m pip install -r (Join-Path $PSScriptRoot 'requirements.txt') pyinstaller
if ($LASTEXITCODE -ne 0) { throw 'DataBridge dependencies could not be installed.' }

if (Test-Path $distDirectory) { Remove-Item $distDirectory -Recurse -Force }
if (Test-Path $workDirectory) { Remove-Item $workDirectory -Recurse -Force }
if (Test-Path $specDirectory) { Remove-Item $specDirectory -Recurse -Force }

$collect = @(
    'streamlit','pandas','numpy','pyarrow','duckdb','sqlglot','sqlalchemy',
    'requests','openpyxl','xlrd','altair','pydeck','tornado','watchdog',
    'PIL','dateutil','yaml','tzlocal','pygments','rich','markdown_it','google.protobuf'
)
$pyInstallerArgs = @(
    '-m','PyInstaller','--noconfirm','--clean','--onedir','--noconsole',
    '--name','IMS.DataBridge',
    '--distpath',$distDirectory,
    '--workpath',$workDirectory,
    '--specpath',$specDirectory
)
foreach ($module in $collect) { $pyInstallerArgs += @('--collect-all',$module) }
$pyInstallerArgs += (Join-Path $PSScriptRoot 'launch_sidecar.py')

Write-Host 'Building the bundled DataBridge sidecar. This can take several minutes...'
& $python @pyInstallerArgs
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller could not produce the DataBridge sidecar.' }

$builtFolder = Join-Path $distDirectory 'IMS.DataBridge'
$builtExe = Join-Path $builtFolder 'IMS.DataBridge.exe'
if (-not (Test-Path $builtExe)) { throw 'PyInstaller output is missing IMS.DataBridge.exe.' }

if (Test-Path $OutputDirectory) { Remove-Item $OutputDirectory -Recurse -Force }
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
Copy-Item -Path (Join-Path $builtFolder '*') -Destination $OutputDirectory -Recurse
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'app.py') -Destination $OutputDirectory
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'databridge') -Destination (Join-Path $OutputDirectory 'databridge') -Recurse
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'profiles') -Destination (Join-Path $OutputDirectory 'profiles') -Recurse

$readme = @'
IMS DataBridge sidecar
- Started and stopped by IMS Modern.
- Binds only to 127.0.0.1.
- Receives a single-launch read-only snapshot, not the live database or Excel COM object.
- AI queries require a local Ollama server and an installed model; no model is included.
'@
Set-Content -LiteralPath (Join-Path $OutputDirectory 'HOSTED-MODE.txt') -Value $readme -Encoding UTF8

Write-Host "DataBridge sidecar built successfully: $builtExe"
Write-Host "Sidecar package: $OutputDirectory"
