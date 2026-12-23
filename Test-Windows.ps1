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

function Invoke-GpTest([string] $Command, [string] $Destination) {
    $app = Start-Process -FilePath $exe -WorkingDirectory $target -ArgumentList @($Command, $Destination) -PassThru -Wait -RedirectStandardError (Join-Path $target 'failure.log')
    if ($app.ExitCode -ne 0) {
        Get-Content (Join-Path $target 'failure.log') -Encoding utf8
        throw "GPOutput $Command failed ($($app.ExitCode))"
    }
}
$run = [guid]::NewGuid().ToString('N')
Invoke-GpTest '--benchmark' "$run.txt"
Copy-Item (Join-Path $target "$run.txt") (Join-Path $target 'Benchmark.txt') -Force
Get-Content (Join-Path $target 'Benchmark.txt')
foreach ($ext in @('html','xlsx')) {
    Invoke-GpTest '--demo' "$run.$ext"
    Copy-Item (Join-Path $target "$run.$ext") (Join-Path $target "Demo.$ext") -Force
}
if ($env:GITHUB_ACTIONS -eq 'true') {
    $tag = 'v' + ([xml](Get-Content -Raw GpOutput.csproj)).SelectSingleNode('/Project/PropertyGroup/Version').InnerText
    if (!(Test-Path "docs/$tag/overview.png") -or !(Select-String -Path README.md -SimpleMatch "docs/$tag/overview.png" -Quiet)) {
        # The CI runner might not include Simplified Chinese fonts. Only use this font for fixture screenshots.
        $font = Join-Path $target 'NotoSansSC.ttf'
        Invoke-WebRequest 'https://raw.githubusercontent.com/google/fonts/main/ofl/notosanssc/NotoSansSC%5Bwght%5D.ttf' -OutFile $font -MaximumRetryCount 2
        if ((Get-FileHash $font).Hash -ne 'a3041811a78c361b1de50f953c805e0244951c21c5bd412f7232ef0d899af0da') { throw 'Unexpected CI font hash' }
        python -m pip install --disable-pip-version-check --no-deps fonttools==4.59.2
        if ($LASTEXITCODE -ne 0) { throw 'Cannot prepare font' }
        $env:GP_DEMO_FONT = Join-Path $target 'DemoSans.ttf'
        @'
from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont
import os
font = instantiateVariableFont(TTFont('out/NotoSansSC.ttf'), {'wght':400})
values = {1:'Demo Sans SC',2:'Regular',4:'Demo Sans SC',6:'DemoSansSC',16:'Demo Sans SC',17:'Regular'}
for row in font['name'].names:
    if row.nameID in values:
        row.string = values[row.nameID].encode(row.getEncoding())
font.save(os.environ['GP_DEMO_FONT'])
'@ | python -
        if ($LASTEXITCODE -ne 0) { throw 'Cannot instantiate font' }
        Invoke-GpTest '--screenshots' 'pictures'
        # Check the offline HTML export with a local font for this CI capture only.
        $markup = Get-Content 'out/Demo.html' -Raw -Encoding utf8
        $fontData = [Convert]::ToBase64String([IO.File]::ReadAllBytes($env:GP_DEMO_FONT))
        $css = "<style>@font-face{font-family:DemoSC;src:url(data:font/ttf;base64,$fontData)}body,button,input{font-family:DemoSC!important}</style>"
        $markup.Replace("default-src 'none';", "default-src 'none'; font-src data:;").Replace('</head>',"$css</head>") | Set-Content out/Preview.html -Encoding utf8
        $capture = Join-Path $target 'pictures/html.png'
        $preview = [Uri]::new((Join-Path $target 'Preview.html')).AbsoluteUri
        $browsers = @(
            (Join-Path $env:ProgramFiles 'Google/Chrome/Application/chrome.exe'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft/Edge/Application/msedge.exe')
        )
        foreach ($browser in $browsers) {
            if (!(Test-Path $browser)) { continue }
            $profile = Join-Path $target ('profile-' + [guid]::NewGuid().ToString('N'))
            $arguments = @('--headless=new','--disable-gpu','--disable-background-networking','--no-first-run','--no-default-browser-check',
                "--user-data-dir=`"$profile`"",'--window-size=1440,1050','--virtual-time-budget=4500',"--screenshot=`"$capture`"",$preview)
            $log = Join-Path $target 'browser-errors.txt'
            $browserTest = Start-Process -FilePath $browser -WorkingDirectory $target -ArgumentList $arguments -PassThru -Wait -RedirectStandardError $log
            if (Test-Path $capture) { break }
            Write-Warning "Preview capture failed in $browser with exit code $($browserTest.ExitCode)"
            Get-Content $log -Tail 8 | ForEach-Object { $_.Substring(0,[Math]::Min(300,$_.Length)) }
        }
        if (!(Test-Path $capture)) { throw 'HTML capture failed' }
        Get-ChildItem out/pictures/*.png | Select-Object Name, Length
    }
}
