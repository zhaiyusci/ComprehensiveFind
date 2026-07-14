param(
    [ValidatePattern('^\d+\.\d+\.\d+$')]
    [string]$Version = '0.1.0'
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$project = Join-Path $root 'src\ComprehensiveFind.Word.AddIn\ComprehensiveFind.Word.AddIn.csproj'
$publishDir = Join-Path $root 'src\ComprehensiveFind.Word.AddIn\bin\Release\app.publish'
$stagingDir = Join-Path $root 'dist\staging'
$outputDir = Join-Path $root 'dist\release'
$certificatePath = Join-Path $stagingDir 'publisher.cer'
$msbuild = 'C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe'
$iscc = 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'

foreach ($required in @($msbuild, $iscc, $project)) {
    if (-not (Test-Path -LiteralPath $required)) { throw "Required build input was not found: $required" }
}

$rootPath = [IO.Path]::GetFullPath($root).TrimEnd('\') + '\'
foreach ($path in @($stagingDir, $outputDir, $publishDir)) {
    $resolved = [IO.Path]::GetFullPath($path)
    if (-not $resolved.StartsWith($rootPath, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clean a path outside the repository: $resolved"
    }
    if (Test-Path -LiteralPath $resolved) { Remove-Item -LiteralPath $resolved -Recurse -Force }
}
New-Item -ItemType Directory -Path $stagingDir, $outputDir -Force | Out-Null

$certificate = Get-ChildItem Cert:\CurrentUser\My |
    Where-Object { $_.Subject -eq 'CN=Comprehensive Find Development' -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date) } |
    Sort-Object NotAfter -Descending |
    Select-Object -First 1
if (-not $certificate) {
    throw 'Run Initialize-ComprehensiveFind.ps1 before publishing.'
}

$versionParts = @($Version.Split('.'))
$applicationVersion = ($versionParts + @('0') | Select-Object -First 4) -join '.'

& $msbuild $project /t:Publish /p:Configuration=Release /p:VisualStudioVersion=18.0 `
    /p:IsWebBootstrapper=false /p:BootstrapperComponentsLocation=HomeSite `
    '/p:PublishUrl=bin\Release\app.publish\' "/p:ApplicationVersion=$applicationVersion" /v:minimal
if ($LASTEXITCODE -ne 0) { throw "VSTO publish failed with exit code $LASTEXITCODE." }

if (-not (Test-Path -LiteralPath (Join-Path $publishDir 'setup.exe'))) {
    throw 'VSTO publish did not produce setup.exe.'
}

[void](Export-Certificate -Cert $certificate -FilePath $certificatePath -Force)

$iss = Join-Path $root 'installer\ComprehensiveFind.iss'
& $iscc "/DMyAppVersion=$Version" "/DSourceDir=$publishDir" "/DCertPath=$certificatePath" `
    "/DOutputDir=$outputDir" $iss
if ($LASTEXITCODE -ne 0) { throw "Inno Setup failed with exit code $LASTEXITCODE." }

$installer = Join-Path $outputDir "ComprehensiveFind-Setup-$Version.exe"
if (-not (Test-Path -LiteralPath $installer)) { throw "Installer was not produced: $installer" }

$signTool = Get-ChildItem 'C:\Program Files (x86)\Windows Kits\10\bin' -Filter signtool.exe -Recurse -ErrorAction SilentlyContinue |
    Where-Object { $_.FullName -match '\\x64\\signtool\.exe$' } |
    Sort-Object FullName -Descending |
    Select-Object -First 1
if ($signTool) {
    & $signTool.FullName sign /sha1 $certificate.Thumbprint /fd SHA256 $installer
    if ($LASTEXITCODE -ne 0) { throw "Signing the installer failed with exit code $LASTEXITCODE." }
}

$hash = Get-FileHash -LiteralPath $installer -Algorithm SHA256
$checksumPath = $installer + '.sha256'
[IO.File]::WriteAllText(
    $checksumPath,
    $hash.Hash + '  ' + [IO.Path]::GetFileName($installer) + [Environment]::NewLine,
    [Text.UTF8Encoding]::new($false))
Write-Output "Installer: $installer"
Write-Output "SHA256: $($hash.Hash)"
Write-Output "Checksum: $checksumPath"
