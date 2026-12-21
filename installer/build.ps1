# AlwaysIME installer build script (run on Windows)
# Requires: .NET 10 SDK, Inno Setup 6.3 or later, including 7.x (ISCC.exe)
# Usage:    pwsh .\installer\build.ps1            (or: powershell -File .\installer\build.ps1)
#           .\installer\build.ps1 -Iscc "D:\Tools\Inno Setup 7\ISCC.exe"
#           .\installer\build.ps1 -PublishDir publish -Tag v0.6.8     (CI: package an existing publish folder)
#           .\installer\build.ps1 -SelfContained                       (include the .NET runtime)

param(
    [string]$Iscc = "",
    # If given, "dotnet publish" is skipped and this folder is packaged as is.
    [string]$PublishDir = "",
    # If given (for example v0.6.8 or v0.7.0-beta.1), it must match VersionPrefix in the csproj.
    [string]$Tag = "",
    # Include the .NET runtime (self-contained). With -PublishDir, the folder must be a self-contained publish.
    [switch]$SelfContained
)

$ErrorActionPreference = "Stop"
$root    = Split-Path -Parent $PSScriptRoot
$csproj  = Join-Path $root "AlwaysIME\AlwaysIME.csproj"
$script  = Join-Path $PSScriptRoot "AlwaysIME.iss"

# Version comes from VersionPrefix in the csproj (single source of truth)
[xml]$xml = Get-Content -LiteralPath $csproj -Raw
$version = ($xml.Project.PropertyGroup | ForEach-Object { $_.VersionPrefix } | Where-Object { $_ } | Select-Object -First 1)
if (-not $version) { throw "VersionPrefix was not found in $csproj" }
Write-Host "Version: $version"

if ($Tag) {
    $tagVersion = (($Tag -replace '^v', '') -split '-' | Select-Object -First 1)
    if ($tagVersion -ne $version) {
        throw "Tag '$Tag' does not match VersionPrefix '$version' in $csproj"
    }
}

# Locate ISCC.exe
if (-not $Iscc) {
    # Newer major version first (7 before 6); then whatever is on PATH
    $candidates = @()
    foreach ($ver in @("7", "6")) {
        $candidates += (Join-Path $env:ProgramFiles "Inno Setup $ver\ISCC.exe")
        $candidates += (Join-Path ${env:ProgramFiles(x86)} "Inno Setup $ver\ISCC.exe")
        $candidates += (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup $ver\ISCC.exe")
    }
    $Iscc = $candidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
    if (-not $Iscc) {
        $cmd = Get-Command ISCC.exe -ErrorAction SilentlyContinue
        if ($cmd) { $Iscc = $cmd.Source }
    }
}
if (-not $Iscc -or -not (Test-Path $Iscc)) { throw "ISCC.exe was not found. Install Inno Setup or pass -Iscc." }

if ($PublishDir) {
    $publish = (Resolve-Path -LiteralPath $PublishDir).Path
}
else {
    # Publish (x64). Without -SelfContained, the .NET 10 Desktop Runtime is required on the target PC.
    $publishName = if ($SelfContained) { "publish-selfcontained" } else { "publish" }
    $publish = Join-Path $PSScriptRoot $publishName
    if (Test-Path $publish) { Remove-Item -LiteralPath $publish -Recurse -Force }
    dotnet publish $csproj -c Release -r win-x64 --self-contained ($SelfContained.IsPresent.ToString().ToLower()) -o $publish
    if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed" }
}

# Required files must be present before packaging
foreach ($f in @("AlwaysIME.exe", "AlwaysIME.dll", "AlwaysIME.runtimeconfig.json", "AlwaysIME.dll.config.default", "LICENSE.txt")) {
    if (-not (Test-Path (Join-Path $publish $f))) { throw "Missing in publish output: $f" }
}

# The two kinds of publish output must not be mixed up
$hasRuntime = Test-Path (Join-Path $publish "hostfxr.dll")
if ($hasRuntime -ne $SelfContained.IsPresent) {
    throw "Publish output does not match -SelfContained=$($SelfContained.IsPresent): $publish"
}

# Self-contained only: record the runtime files, so that a later install can remove them.
# (A leftover hostfxr.dll would stop the framework-dependent version from starting.)
if ($SelfContained) {
    $base = $publish.TrimEnd('\')
    $list = Get-ChildItem -LiteralPath $base -Recurse -File |
        Where-Object { $_.Name -notlike "AlwaysIME*" -and $_.Name -notin @("LICENSE.txt", "runtime-files.txt") -and $_.Extension -ne ".pdb" } |
        ForEach-Object { $_.FullName.Substring($base.Length + 1) }
    Set-Content -LiteralPath (Join-Path $base "runtime-files.txt") -Value $list -Encoding utf8
}

# Build the installer
Write-Host "ISCC: $Iscc"
$isccArgs = @("/DMyAppVersion=$version", "/DPublishDir=$publish")
if ($SelfContained) { $isccArgs += "/DSelfContained" }
& $Iscc @isccArgs $script
if ($LASTEXITCODE -ne 0) { throw "ISCC failed" }

$suffix = if ($SelfContained) { "-selfcontained" } else { "" }
$setup = Join-Path $PSScriptRoot "Output\AlwaysIME-$version-x64$suffix-setup.exe"
$hash  = (Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash
Write-Host ""
Write-Host "Installer: $setup"
Write-Host "SHA256:    $hash"

# On GitHub Actions, also show the hash on the run summary (needed for the winget manifest)
if ($env:GITHUB_STEP_SUMMARY) {
    "### Installer`n`n- File: ``$(Split-Path -Leaf $setup)```n- SHA256: ``$hash``" | Out-File -FilePath $env:GITHUB_STEP_SUMMARY -Append -Encoding utf8
}
