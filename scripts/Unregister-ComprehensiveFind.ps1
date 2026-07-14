$key='HKCU:\Software\Microsoft\Office\Word\Addins\ComprehensiveFind.Word.AddIn'
if(Test-Path $key){Remove-Item $key -Recurse -Force}
Write-Output 'Comprehensive Find unregistered.'
