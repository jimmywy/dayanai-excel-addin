<#
.SYNOPSIS
  Build DataPrism & 大岩AI native Excel COM Add-in (NoPIA, AnyCPU .NET 4.x)
  and run zero-Excel kernel unit tests or full live-Excel acceptance tests.
#>
param(
    [switch]$Install,
    [switch]$RunTests,
    [switch]$TestKernelOnly,
    [switch]$RequireMysql,
    [string]$OfficeReferenceDir = ''
)

$ErrorActionPreference = 'Stop'
$RootDir    = $PSScriptRoot
$SrcDir     = Join-Path $RootDir 'src'
$TestsDir   = Join-Path $RootDir 'tests'
$DistDir    = Join-Path $RootDir 'dist'
$PayloadDir = Join-Path $DistDir 'payload'
$ReleaseDir = Join-Path $RootDir 'release'

if (Test-Path $DistDir) { Remove-Item -Path $DistDir -Recurse -Force }
New-Item -ItemType Directory -Path $DistDir, $PayloadDir, $ReleaseDir -Force | Out-Null

function Resolve-CscCompiler {
    $winDir = $env:WINDIR
    if ([string]::IsNullOrEmpty($winDir)) { $winDir = 'C:\Windows' }
    $candidates = @(
        (Join-Path $winDir 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'),
        (Join-Path $winDir 'Microsoft.NET\Framework\v4.0.30319\csc.exe')
    )
    foreach ($c in $candidates) {
        if (Test-Path $c) { return $c }
    }
    throw "Required .NET Framework 4.x C# compiler (csc.exe) not found under $winDir."
}

$csc = Resolve-CscCompiler

function Invoke-KernelTests {
    Write-Host '[Kernel-CI] Compiling & running pure C# SqlCheckpointTests.exe (zero Excel required)...'
    $kernelExe = Join-Path $DistDir 'SqlCheckpointTests.exe'
    & $csc /nologo /codepage:65001 /target:exe /platform:anycpu /optimize+ `
        "/out:$kernelExe" `
        /reference:System.dll /reference:System.Core.dll `
        (Join-Path $SrcDir 'Core\SqlCheckpointEngine.cs') `
        (Join-Path $TestsDir 'SqlCheckpointTests.cs')
    if ($LASTEXITCODE -ne 0) { throw "Failed to compile SqlCheckpointTests.exe ($LASTEXITCODE)" }
    & $kernelExe
    if ($LASTEXITCODE -ne 0) { throw "SqlCheckpointTests failed ($LASTEXITCODE)" }
}

if ($TestKernelOnly) {
    Invoke-KernelTests
    Write-Host '[Kernel-CI] Verifying SetupInstaller.cs compiles cleanly...'
    $dummyZip = Join-Path $DistDir 'empty_ci_probe.zip'
    [System.IO.File]::WriteAllBytes($dummyZip, [byte[]](0x50,0x4B,0x05,0x06,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0))
    $ciInstallerProbe = Join-Path $DistDir 'SetupInstaller.Probe.exe'
    & $csc /nologo /codepage:65001 /target:winexe /platform:anycpu /optimize+ `
        "/out:$ciInstallerProbe" `
        "/resource:$dummyZip,DataPrism.Payload.zip" `
        /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.IO.Compression.dll /reference:System.IO.Compression.FileSystem.dll `
        (Join-Path $SrcDir 'SetupInstaller.cs')
    if ($LASTEXITCODE -ne 0) { throw "SetupInstaller.cs failed to compile ($LASTEXITCODE)" }
    Remove-Item $dummyZip, $ciInstallerProbe -Force -ErrorAction SilentlyContinue
    Write-Host 'Kernel + Installer CI checks passed cleanly.'
    exit 0
}

function Resolve-OfficeAssembly([string]$fileName, [string]$explicitDir, [string[]]$preferredPaths) {
    if (-not [string]::IsNullOrEmpty($explicitDir)) {
        $p = Join-Path $explicitDir $fileName
        if (Test-Path $p) { return $p }
        throw "Assembly '$fileName' not found inside -OfficeReferenceDir '$explicitDir'."
    }
    foreach ($p in $preferredPaths) {
        if (Test-Path $p) { return $p }
    }
    $vsRoots = @(
        'C:\Program Files\Microsoft Visual Studio',
        'C:\Program Files (x86)\Microsoft Visual Studio',
        'C:\Program Files (x86)\Microsoft.NET\Primary Interop Assemblies'
    ) | Where-Object { Test-Path $_ }
    foreach ($root in $vsRoots) {
        $hit = Get-ChildItem -Path $root -Filter $fileName -Recurse -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -notmatch 'ADL Tools' } |
            Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    $gacDir = Join-Path $env:WINDIR 'assembly'
    if (Test-Path $gacDir) {
        $gacHit = Get-ChildItem -Path $gacDir -Filter $fileName -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($gacHit) { return $gacHit.FullName }
    }
    return $null
}

$winDir = $env:WINDIR
$extDll = Resolve-OfficeAssembly 'extensibility.dll' $OfficeReferenceDir @(
    (Join-Path $winDir 'assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll')
)
$offDll = Resolve-OfficeAssembly 'OFFICE.DLL' $OfficeReferenceDir @(
    (Join-Path $winDir 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL')
)
$xlDll  = Resolve-OfficeAssembly 'Microsoft.Office.Interop.Excel.dll' $OfficeReferenceDir @(
    (Join-Path $winDir 'assembly\GAC_MSIL\Microsoft.Office.Interop.Excel\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Excel.dll')
)

$missing = @()
if (-not $extDll) { $missing += 'extensibility.dll' }
if (-not $offDll) { $missing += 'OFFICE.DLL' }
if (-not $xlDll)  { $missing += 'Microsoft.Office.Interop.Excel.dll' }
if ($missing.Count -gt 0) {
    throw "Missing required Office interop compilation references ($($missing -join ', ')). Pass -OfficeReferenceDir or install Microsoft Office / Visual Studio Office Developer Tools (or run .\build.ps1 -TestKernelOnly on CI without Office)."
}

Write-Host '[1/3] Compiling DataPrism.ExcelAddin.dll (NoPIA /link: zero external Office PIA DLLs redistributed)...'
$addinDllOut = Join-Path $PayloadDir 'DataPrism.ExcelAddin.dll'
$addinSources = @(
    (Join-Path $SrcDir 'AssemblyInfo.cs'),
    (Join-Path $SrcDir 'Models.cs'),
    (Join-Path $SrcDir 'RibbonIconRenderer.cs'),
    (Join-Path $SrcDir 'DataProvidersAndGovernance.cs'),
    (Join-Path $SrcDir 'OlapAndPlanningEngine.cs'),
    (Join-Path $SrcDir 'ExcelSheetRenderer.cs'),
    (Join-Path $SrcDir 'TaskPaneAndDialogs.cs'),
    (Join-Path $SrcDir 'Core\AiOfficeAndCrossSheetEngine.cs'),
    (Join-Path $SrcDir 'Core\SqlCheckpointEngine.cs'),
    (Join-Path $SrcDir 'Core\SqlStepDebuggerPanel.cs'),
    (Join-Path $SrcDir 'Core\GeminiExcelMysqlAgent.cs'),
    (Join-Path $SrcDir 'Core\UniversalUndoEngine.cs'),
    (Join-Path $SrcDir 'Core\CoreEngineController.cs'),
    (Join-Path $SrcDir 'Loader\SharedContracts.cs'),
    (Join-Path $SrcDir 'Loader\LoaderConnect.cs')
)

& $csc /nologo /codepage:65001 /target:library /platform:anycpu /optimize+ `
    "/out:$addinDllOut" `
    "/link:$extDll" "/link:$offDll" "/link:$xlDll" `
    /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.Security.dll /reference:System.Web.Extensions.dll `
    $addinSources
if ($LASTEXITCODE -ne 0) { throw "Failed to compile DataPrism.ExcelAddin.dll ($LASTEXITCODE)" }
Write-Host "  -> Built $addinDllOut ($((Get-Item $addinDllOut).Length) bytes)"

Write-Host '[2/3] Packaging allowlisted payload (DataPrism.ExcelAddin.dll only) & compiling Setup EXE...'
$payloadFiles = Get-ChildItem -Path $PayloadDir -File
$disallowed = $payloadFiles | Where-Object { $_.Name -ne 'DataPrism.ExcelAddin.dll' }
if ($disallowed) {
    throw "Payload allowlist violation: unexpected files present: $($disallowed.Name -join ', ')"
}
$payloadZip  = Join-Path $DistDir 'payload.zip'
Compress-Archive -Path (Join-Path $PayloadDir 'DataPrism.ExcelAddin.dll') -DestinationPath $payloadZip -Force

$setupExeOut = Join-Path $ReleaseDir 'DataPrism-Excel-Plugin-Setup.exe'
& $csc /nologo /codepage:65001 /target:winexe /platform:anycpu /optimize+ `
    "/out:$setupExeOut" `
    "/resource:$payloadZip,DataPrism.Payload.zip" `
    /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.IO.Compression.dll /reference:System.IO.Compression.FileSystem.dll `
    (Join-Path $SrcDir 'SetupInstaller.cs')
if ($LASTEXITCODE -ne 0) { throw "Failed to compile DataPrism-Excel-Plugin-Setup.exe ($LASTEXITCODE)" }

$hash = (Get-FileHash -Path $setupExeOut -Algorithm SHA256).Hash.ToLowerInvariant()
[System.IO.File]::WriteAllLines((Join-Path $ReleaseDir 'SHA256SUMS.txt'), @("$hash  DataPrism-Excel-Plugin-Setup.exe"), (New-Object System.Text.UTF8Encoding($false)))
Write-Host "  -> Built $setupExeOut ($((Get-Item $setupExeOut).Length) bytes) SHA256=$hash"

if ($Install) {
    Write-Host '[+] Installing add-in silently (--silent)...'
    $p = Start-Process -FilePath $setupExeOut -ArgumentList '--silent' -Wait -PassThru -NoNewWindow
    if ($p.ExitCode -ne 0) { throw "Silent install failed ($($p.ExitCode))" }
}

if ($RunTests) {
    Invoke-KernelTests
    Write-Host '[3/3] Compiling & running live-Excel FeatureSuiteRunner.exe --strict...'
    $suiteExe = Join-Path $DistDir 'FeatureSuiteRunner.exe'
    & $csc /nologo /codepage:65001 /target:exe /platform:anycpu /optimize+ `
        "/out:$suiteExe" `
        "/link:$extDll" "/link:$offDll" "/link:$xlDll" `
        /reference:System.dll /reference:System.Core.dll /reference:System.Security.dll /reference:System.Web.Extensions.dll /reference:Microsoft.CSharp.dll `
        (Join-Path $SrcDir 'Tools\FeatureSuiteRunner.cs')
    if ($LASTEXITCODE -ne 0) { throw "Failed to compile FeatureSuiteRunner.exe ($LASTEXITCODE)" }

    $runnerArgs = @('--strict')
    if ($RequireMysql) { $runnerArgs += '--require-mysql' }
    & $suiteExe @runnerArgs
    if ($LASTEXITCODE -ne 0) { throw "FeatureSuiteRunner failed ($LASTEXITCODE)" }
}

Write-Host 'Build completed cleanly.'
