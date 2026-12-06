$ErrorActionPreference = 'Stop'
$project = Join-Path $PSScriptRoot 'src\IMS.Modern\IMS.Modern.csproj'
if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) { throw 'Install the .NET 10 SDK first.' }
dotnet run --project $project
if ($LASTEXITCODE -ne 0) { throw 'IMS Modern exited with an error.' }
