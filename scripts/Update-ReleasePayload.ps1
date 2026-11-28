param(
    [string]$Configuration = "Release",
    [string]$RuntimeIdentifier = "win-x64"
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$projectPath = Join-Path $repoRoot "AudioRoute.csproj"
$testProjectPath = Join-Path $repoRoot "AudioRoute.Tests\AudioRoute.Tests.csproj"
$projectXml = [xml](Get-Content -LiteralPath $projectPath)
$targetFramework = $projectXml.Project.PropertyGroup.TargetFramework | Select-Object -First 1

if ([string]::IsNullOrWhiteSpace($targetFramework)) {
    throw "Unable to resolve TargetFramework from $projectPath"
}

$version = (Get-Content -Raw (Join-Path $repoRoot "VERSION")).Trim()
$assetBaseName = "AudioRoute-v$version-$RuntimeIdentifier"
$buildOutputDir = Join-Path $repoRoot "bin\$Configuration\$targetFramework\$RuntimeIdentifier"
$packageRoot = Join-Path $repoRoot "artifacts\package\$assetBaseName"
$releaseDir = Join-Path $repoRoot "artifacts\release"
$zipPath = Join-Path $releaseDir "$assetBaseName.zip"
$hashPath = Join-Path $releaseDir "$assetBaseName.sha256"

Write-Host "Running unit tests..."
dotnet test $testProjectPath -c $Configuration
if ($LASTEXITCODE -ne 0) {
    throw "dotnet test failed with exit code $LASTEXITCODE."
}

Write-Host "Building $Configuration ($RuntimeIdentifier)..."
dotnet build $projectPath -c $Configuration -r $RuntimeIdentifier
if ($LASTEXITCODE -ne 0) {
    throw "dotnet build failed with exit code $LASTEXITCODE."
}

if (-not (Test-Path $buildOutputDir)) {
    throw "Build output directory not found: $buildOutputDir"
}

$expectedFileVersion = "$version.0"
foreach ($binary in @("AudioRoute.exe", "AudioRoute.dll")) {
    $binaryPath = Join-Path $buildOutputDir $binary
    $actualFileVersion = (Get-Item -LiteralPath $binaryPath).VersionInfo.FileVersion
    if ($actualFileVersion -ne $expectedFileVersion) {
        throw "$binary version mismatch after build: VERSION=$version, FileVersion=$actualFileVersion"
    }
}

if (Test-Path $packageRoot) { Remove-Item -LiteralPath $packageRoot -Recurse -Force }
New-Item -ItemType Directory -Path $packageRoot -Force | Out-Null
New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null

Copy-Item (Join-Path $buildOutputDir "*") -Destination $packageRoot -Recurse -Force
if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
Compress-Archive -Path $packageRoot -DestinationPath $zipPath -Force

$hash = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
Set-Content -Path $hashPath -Value "$hash  $(Split-Path $zipPath -Leaf)" -Encoding ascii

Write-Host "Release package created: $zipPath"
Write-Host "SHA256: $hash"
