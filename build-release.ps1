[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$projectRoot = [System.IO.Path]::GetFullPath($PSScriptRoot)
$solutionPath = Join-Path $projectRoot 'WordQuickCompare.sln'
$appProject = Join-Path $projectRoot 'src\WordQuickCompare.App\WordQuickCompare.App.csproj'
$distRoot = [System.IO.Path]::GetFullPath((Join-Path $projectRoot 'dist'))
$selfContainedOutput = Join-Path $distRoot 'self-contained'
$frameworkDependentOutput = Join-Path $distRoot 'framework-dependent'
$officeCompatibleSelfContainedOutput = Join-Path $distRoot 'office-compatible-self-contained'
$officeCompatibleFrameworkDependentOutput = Join-Path $distRoot 'office-compatible-framework-dependent'

if (-not $distRoot.StartsWith($projectRoot + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Distribution directory is outside the project root: $distRoot"
}

if (Test-Path -LiteralPath $distRoot) {
    Remove-Item -LiteralPath $distRoot -Recurse -Force
}

New-Item -ItemType Directory -Force -Path $selfContainedOutput | Out-Null
New-Item -ItemType Directory -Force -Path $frameworkDependentOutput | Out-Null
New-Item -ItemType Directory -Force -Path $officeCompatibleSelfContainedOutput | Out-Null
New-Item -ItemType Directory -Force -Path $officeCompatibleFrameworkDependentOutput | Out-Null

Write-Host '1/6 Restore and build Release...'
dotnet restore $solutionPath
if ($LASTEXITCODE -ne 0) { throw 'dotnet restore failed.' }

dotnet build $solutionPath -c Release --no-restore --nologo
if ($LASTEXITCODE -ne 0) { throw 'dotnet build failed.' }

Write-Host '2/6 Run core tests...'
dotnet test $solutionPath -c Release --no-build --nologo
if ($LASTEXITCODE -ne 0) { throw 'dotnet test failed.' }

Write-Host '3/6 Publish native win-x64 self-contained single-file build...'
dotnet restore $appProject -r win-x64 -p:SelfContained=true
if ($LASTEXITCODE -ne 0) { throw 'Native x64 self-contained restore failed.' }

dotnet publish $appProject `
    -c Release `
    -r win-x64 `
    --self-contained true `
    --no-restore `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:EnableCompressionInSingleFile=true `
    -p:PublishTrimmed=false `
    -p:DebugType=None `
    -p:DebugSymbols=false `
    -o $selfContainedOutput `
    --nologo
if ($LASTEXITCODE -ne 0) { throw 'Self-contained publish failed.' }

Write-Host '4/6 Publish native win-x64 framework-dependent build...'
dotnet restore $appProject -r win-x64 -p:SelfContained=false
if ($LASTEXITCODE -ne 0) { throw 'Framework-dependent restore failed.' }

dotnet publish $appProject `
    -c Release `
    -r win-x64 `
    --self-contained false `
    --no-restore `
    -p:PublishSingleFile=false `
    -p:UseAppHost=true `
    -p:PublishTrimmed=false `
    -p:DebugType=None `
    -p:DebugSymbols=false `
    -o $frameworkDependentOutput `
    --nologo
if ($LASTEXITCODE -ne 0) { throw 'Framework-dependent publish failed.' }

Write-Host '5/6 Publish Office-compatible win-x86 self-contained single-file build...'
dotnet restore $appProject -r win-x86 -p:PlatformTarget=x86 -p:RuntimeIdentifier=win-x86 -p:SelfContained=true
if ($LASTEXITCODE -ne 0) { throw 'Office-compatible self-contained restore failed.' }

dotnet publish $appProject `
    -c Release `
    -r win-x86 `
    --self-contained true `
    --no-restore `
    -p:PlatformTarget=x86 `
    -p:RuntimeIdentifier=win-x86 `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:EnableCompressionInSingleFile=true `
    -p:PublishTrimmed=false `
    -p:DebugType=None `
    -p:DebugSymbols=false `
    -o $officeCompatibleSelfContainedOutput `
    --nologo
if ($LASTEXITCODE -ne 0) { throw 'Office-compatible self-contained publish failed.' }

Write-Host '6/6 Publish Office-compatible win-x86 framework-dependent build...'
dotnet restore $appProject -r win-x86 -p:PlatformTarget=x86 -p:RuntimeIdentifier=win-x86 -p:SelfContained=false
if ($LASTEXITCODE -ne 0) { throw 'Office-compatible framework-dependent restore failed.' }

dotnet publish $appProject `
    -c Release `
    -r win-x86 `
    --self-contained false `
    --no-restore `
    -p:PlatformTarget=x86 `
    -p:RuntimeIdentifier=win-x86 `
    -p:PublishSingleFile=false `
    -p:UseAppHost=true `
    -p:PublishTrimmed=false `
    -p:DebugType=None `
    -p:DebugSymbols=false `
    -o $officeCompatibleFrameworkDependentOutput `
    --nologo
if ($LASTEXITCODE -ne 0) { throw 'Office-compatible framework-dependent publish failed.' }

$selfContainedExe = Join-Path $selfContainedOutput 'WordQuickCompare.exe'
$frameworkDependentExe = Join-Path $frameworkDependentOutput 'WordQuickCompare.exe'
$officeCompatibleSelfContainedExe = Join-Path $officeCompatibleSelfContainedOutput 'WordQuickCompare.exe'
$officeCompatibleFrameworkDependentExe = Join-Path $officeCompatibleFrameworkDependentOutput 'WordQuickCompare.exe'
if (-not (Test-Path -LiteralPath $selfContainedExe)) { throw "Missing output: $selfContainedExe" }
if (-not (Test-Path -LiteralPath $frameworkDependentExe)) { throw "Missing output: $frameworkDependentExe" }
if (-not (Test-Path -LiteralPath $officeCompatibleSelfContainedExe)) { throw "Missing output: $officeCompatibleSelfContainedExe" }
if (-not (Test-Path -LiteralPath $officeCompatibleFrameworkDependentExe)) { throw "Missing output: $officeCompatibleFrameworkDependentExe" }

Write-Host ''
Write-Host 'Publish succeeded:'
Get-Item -LiteralPath $selfContainedExe, $frameworkDependentExe, $officeCompatibleSelfContainedExe, $officeCompatibleFrameworkDependentExe |
    Select-Object FullName, Length, LastWriteTime |
    Format-Table -AutoSize
