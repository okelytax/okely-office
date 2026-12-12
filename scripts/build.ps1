[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [string]$Version = '2026-12-11',
    [string]$BuildDate = ([TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTimeOffset]::UtcNow, 'W. Australia Standard Time').ToString('yyyy-MM-dd')),
    [string]$DotNetPath = ''
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot

function Find-MSBuild {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $path = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
        if ($path -and (Test-Path $path)) { return $path }
    }
    $cmd = Get-Command msbuild.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    if ($DotNetPath -and (Test-Path -LiteralPath $DotNetPath)) { return $DotNetPath }
    $dotnet = Get-Command dotnet.exe -ErrorAction SilentlyContinue
    if ($dotnet -and (& $dotnet.Source --list-sdks)) { return $dotnet.Source }
    throw 'MSBuild.exe not found. Install Visual Studio Build Tools or Visual Studio with MSBuild.'
}

$msbuild = Find-MSBuild
[string[]]$buildPrefix = if ([IO.Path]::GetFileNameWithoutExtension($msbuild) -eq 'dotnet') { @('msbuild') } else { @() }
Write-Host "Using MSBuild: $msbuild"

# 1. Build core libraries, all 4 desktop Office add-ins, and test projects
$projects = @(
    'src\OkelyOffice.Core\OkelyOffice.Core.csproj',
    'src\OkelyOffice.ComInterop\OkelyOffice.ComInterop.csproj',
    'src\OkelyOffice.Excel\OkelyOffice.Excel.csproj',
    'src\OkelyOffice.Word\OkelyOffice.Word.csproj',
    'src\OkelyOffice.PowerPoint\OkelyOffice.PowerPoint.csproj',
    'src\OkelyOffice.Outlook\OkelyOffice.Outlook.csproj',
    'tests\OkelyOffice.Tests\OkelyOffice.Tests.csproj',
    'tests\OkelyOffice.IntegrationTests\OkelyOffice.IntegrationTests.csproj'
)

foreach ($proj in $projects) {
    $fullProj = Join-Path $RepoRoot $proj
    Write-Host "Building $proj ($Configuration)..."
    & $msbuild @buildPrefix $fullProj /p:Configuration=$Configuration /p:OkelyVersion=$Version /p:OkelyBuildDate=$BuildDate /nologo /v:minimal
    if ($LASTEXITCODE -ne 0) {
        throw "MSBuild failed for $proj with exit code $LASTEXITCODE."
    }
}

# 2. Stage clean release payload + deterministic manifest.json + Payload.zip
$distDir = Join-Path $RepoRoot 'dist'
$stageDir = Join-Path $distDir 'stage'
$setupPayloadDir = Join-Path $RepoRoot 'src\OkelyOffice.Setup\Payload'

foreach ($target in @($stageDir, $setupPayloadDir)) {
    $resolvedTarget = [IO.Path]::GetFullPath($target)
    if (-not $resolvedTarget.StartsWith([IO.Path]::GetFullPath($RepoRoot).TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Build cleanup target is outside the repository.'
    }
    if ((Test-Path -LiteralPath $resolvedTarget) -and ((Get-Item -LiteralPath $resolvedTarget).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Build cleanup target must not be a reparse point.'
    }
}

if (Test-Path $stageDir) { Remove-Item $stageDir -Recurse -Force }
if (Test-Path $setupPayloadDir) { Remove-Item $setupPayloadDir -Recurse -Force }
New-Item -ItemType Directory -Path $distDir -Force | Out-Null
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
New-Item -ItemType Directory -Path $setupPayloadDir -Force | Out-Null

$payloadSources = @(
    "src\OkelyOffice.Core\bin\$Configuration\OkelyOffice.Core.dll",
    "src\OkelyOffice.ComInterop\bin\$Configuration\OkelyOffice.ComInterop.dll",
    "src\OkelyOffice.Excel\bin\$Configuration\OkelyOffice.Excel.dll",
    "src\OkelyOffice.Word\bin\$Configuration\OkelyOffice.Word.dll",
    "src\OkelyOffice.PowerPoint\bin\$Configuration\OkelyOffice.PowerPoint.dll",
    "src\OkelyOffice.Outlook\bin\$Configuration\OkelyOffice.Outlook.dll",
    "src\OkelyOffice.Outlook\Prompts\Prompt_Email.txt",
    "src\OkelyOffice.Outlook\Prompts\Prompt_Review_Draft.txt",
    "src\OkelyOffice.Outlook\Prompts\Prompt_Change_Draft.txt"
)

$fileEntries = @()
foreach ($rel in $payloadSources) {
    $srcPath = Join-Path $RepoRoot $rel
    $name = Split-Path -Leaf $srcPath
    $destPath = Join-Path $stageDir $name
    Copy-Item $srcPath $destPath -Force
    $hash = (Get-FileHash $destPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $len = (Get-Item $destPath).Length
    $fileEntries += [ordered]@{
        FileName  = $name
        SizeBytes = $len
        Sha256    = $hash
    }
}

function Get-AsmFullName([string]$dllName) {
    return [System.Reflection.AssemblyName]::GetAssemblyName((Join-Path $stageDir $dllName)).FullName
}

$manifest = [ordered]@{
    ProductName    = 'Okely Office'
    Version        = $Version
    BuildDate      = $BuildDate
    RuntimeVersion = 'v4.0.30319'
    Files          = $fileEntries
    AddIns         = @(
        [ordered]@{
            HostKey      = 'Excel'
            OfficeSubKey = 'Software\Microsoft\Office\Excel\Addins\OkelyOffice.ExcelAddIn'
            ProgId       = 'OkelyOffice.ExcelAddIn'
            Clsid        = '{E110C3A1-7B2D-4C8E-9A11-000100000001}'
            ClassName    = 'OkelyOffice.Excel.ExcelAddIn'
            AssemblyName = (Get-AsmFullName 'OkelyOffice.Excel.dll')
            DllFileName  = 'OkelyOffice.Excel.dll'
            FriendlyName = 'Okely Office for Excel'
            Description  = 'Formatting, model styles, finance formats, and Lambda library tools for desktop Excel.'
        },
        [ordered]@{
            HostKey      = 'Word'
            OfficeSubKey = 'Software\Microsoft\Office\Word\Addins\OkelyOffice.WordAddIn'
            ProgId       = 'OkelyOffice.WordAddIn'
            Clsid        = '{E110C3A1-7B2D-4C8E-9A11-000200000002}'
            ClassName    = 'OkelyOffice.Word.WordAddIn'
            AssemblyName = (Get-AsmFullName 'OkelyOffice.Word.dll')
            DllFileName  = 'OkelyOffice.Word.dll'
            FriendlyName = 'Okely Office for Word'
            Description  = 'Application-level formatting, bullet geometry, and table cleanup add-in for desktop Word.'
        },
        [ordered]@{
            HostKey      = 'PowerPoint'
            OfficeSubKey = 'Software\Microsoft\Office\PowerPoint\Addins\OkelyOffice.PowerPointAddIn'
            ProgId       = 'OkelyOffice.PowerPointAddIn'
            Clsid        = '{E110C3A1-7B2D-4C8E-9A11-000300000003}'
            ClassName    = 'OkelyOffice.PowerPoint.PowerPointAddIn'
            AssemblyName = (Get-AsmFullName 'OkelyOffice.PowerPoint.dll')
            DllFileName  = 'OkelyOffice.PowerPoint.dll'
            FriendlyName = 'Okely Office for PowerPoint'
            Description  = 'Margins, bullets, alignment, and table cleanup add-in for desktop PowerPoint.'
        },
        [ordered]@{
            HostKey      = 'Outlook'
            OfficeSubKey = 'Software\Microsoft\Office\Outlook\Addins\OkelyOffice.OutlookAddIn'
            ProgId       = 'OkelyOffice.OutlookAddIn'
            Clsid        = '{E110C3A1-7B2D-4C8E-9A11-000400000004}'
            ClassName    = 'OkelyOffice.Outlook.OutlookAddIn'
            AssemblyName = (Get-AsmFullName 'OkelyOffice.Outlook.dll')
            DllFileName  = 'OkelyOffice.Outlook.dll'
            FriendlyName = 'Okely Office for Classic Outlook'
            Description  = 'Draft formatting, table styling, export, approval draft, and time copy tools for classic Outlook.'
        }
    )
}

$manifestJson = $manifest | ConvertTo-Json -Depth 6
$manifestPath = Join-Path $setupPayloadDir 'manifest.json'
[System.IO.File]::WriteAllText($manifestPath, $manifestJson, (New-Object System.Text.UTF8Encoding($false)))
Copy-Item $manifestPath (Join-Path $distDir 'manifest.json') -Force

Add-Type -AssemblyName System.IO.Compression.FileSystem
$payloadZip = Join-Path $setupPayloadDir 'Payload.zip'
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $payloadZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

Get-ChildItem -LiteralPath $distDir -Filter 'OkelyOffice-*-portable.zip' -File -ErrorAction SilentlyContinue | Remove-Item -Force
$portableZip = Join-Path $distDir "OkelyOffice-$Version-portable.zip"
Copy-Item (Join-Path $distDir 'manifest.json') (Join-Path $stageDir 'manifest.json') -Force
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $portableZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

# 3. Compile single-file Windows installer OkelyOfficeSetup.exe with embedded Payload.zip & manifest.json
$setupProj = Join-Path $RepoRoot 'src\OkelyOffice.Setup\OkelyOffice.Setup.csproj'
Write-Host "Building single-file Windows installer OkelyOfficeSetup.exe ($Configuration)..."
& $msbuild @buildPrefix $setupProj /t:Rebuild /p:Configuration=$Configuration /p:OkelyVersion=$Version /p:OkelyBuildDate=$BuildDate /nologo /v:minimal
if ($LASTEXITCODE -ne 0) {
    throw "MSBuild failed for OkelyOffice.Setup with exit code $LASTEXITCODE."
}

$setupOut = Join-Path $RepoRoot "src\OkelyOffice.Setup\bin\$Configuration\OkelyOfficeSetup.exe"
$distSetup = Join-Path $distDir 'OkelyOfficeSetup.exe'
Copy-Item $setupOut $distSetup -Force

# Clean transient staging directory and embedded build artifacts from src/
Remove-Item $stageDir -Recurse -Force
Remove-Item $setupPayloadDir -Recurse -Force

Write-Host ""
Write-Host "Build completed cleanly!"
Write-Host "  Installer : $distSetup"
Write-Host "  Portable  : $portableZip"
Write-Host "  Manifest  : $(Join-Path $distDir 'manifest.json')"
