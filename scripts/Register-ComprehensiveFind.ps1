param([ValidateSet('Debug','Release')][string]$Configuration='Debug')
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
$manifest=Join-Path $root "src\ComprehensiveFind.Word.AddIn\bin\$Configuration\ComprehensiveFind.Word.AddIn.vsto"
if(-not (Test-Path $manifest)){throw 'Build Comprehensive Find before registering it.'}
$key='HKCU:\Software\Microsoft\Office\Word\Addins\ComprehensiveFind.Word.AddIn'
if(-not (Test-Path $key)){[void](New-Item $key -Force)}
$uri=([Uri](Resolve-Path $manifest).Path).AbsoluteUri+'|vstolocal'
Set-ItemProperty $key FriendlyName 'Comprehensive Find'
Set-ItemProperty $key Description 'Find meaningful text in Word documents and visual objects'
Set-ItemProperty $key LoadBehavior -Type DWord 3
Set-ItemProperty $key Manifest $uri
Write-Output "Registered Comprehensive Find: $uri"
if(Get-Process WINWORD -ErrorAction SilentlyContinue){Write-Warning 'Close every Word window and reopen Word to load this build.'}
