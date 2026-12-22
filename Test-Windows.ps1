# Run from the repository root with PowerShell 7 and .NET 10 SDK.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
$target = Join-Path $PSScriptRoot 'out'
dotnet publish GpOutput.csproj -c Release -p:Desktop=true -o $target
if ($LASTEXITCODE -ne 0) { throw 'Build failed' }
$exe = Join-Path $target 'GPOutput.exe'
$report = 'checks-' + [guid]::NewGuid().ToString('N') + '.txt'
$p = Start-Process -FilePath $exe -WorkingDirectory $target -ArgumentList @('--self-test', $report) -PassThru -Wait
$testLog = Join-Path $target $report
if (Test-Path $testLog) { Get-Content $testLog -Encoding utf8 }
if ($p.ExitCode -ne 0 -or !(Test-Path $testLog)) { throw "Self-test failed ($($p.ExitCode))" }
if (!(Select-String -Path $testLog -Pattern 'Windows GUI startup' -Quiet)) { throw 'Desktop tests were skipped' }
Copy-Item $testLog (Join-Path $target 'SelfTest.txt') -Force
$hash = (Get-FileHash $exe -Algorithm SHA256).Hash.ToLowerInvariant()
"$hash  GPOutput.exe" | Set-Content (Join-Path $target 'SHA256SUMS.txt') -Encoding ascii
Write-Host "Verified Windows x64 binary, SHA-256 $hash"
