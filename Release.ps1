# Two manual runs per release. Prepare synthetic screenshots, review the illustrated manual, then publish.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
if ($env:GITHUB_EVENT_NAME -ne 'workflow_dispatch' -or $env:GITHUB_REF -ne 'refs/heads/main') { throw 'Release from main via Windows workflow only' }
$version = ([xml](Get-Content -Raw GpOutput.csproj)).SelectSingleNode('/Project/PropertyGroup/Version').InnerText
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'Invalid version' }
$tag = "v$version"
$hash = (Get-FileHash out/GPOutput.exe -Algorithm SHA256).Hash.ToLowerInvariant()
if ((Get-Content out/SHA256SUMS.txt -Raw).Trim() -ne "$hash  GPOutput.exe") { throw 'Release binary changed after tests' }
if (!(Select-String -Path out/SelfTest.txt -Pattern 'PASS  Windows GUI startup' -Quiet)) { throw 'No GUI test result' }
$names = 'start','overview','import','calendar','through','output','editor','range','projects','months','flow','people','overtime','member','timeline','alerts','detail','business','screen','wall','settings','export','html'
$guide = "docs/$tag"
if (!(Test-Path "$guide/overview.png") -or !(Select-String -Path README.md -SimpleMatch "$guide/overview.png" -Quiet)) {
    New-Item -ItemType Directory -Force -Path $guide | Out-Null
    foreach ($key in $names) {
        $file = Get-Item "out/pictures/$key.png"
        if ($file.Length -lt 1500) { throw "Empty screenshot $key" }
        Copy-Item $file.FullName "$guide/$key.png"
        git add --force -- "$guide/$key.png"
        if ($LASTEXITCODE -ne 0) { throw "Cannot stage $key" }
    }
    git diff --cached --quiet -- $guide
    if ($LASTEXITCODE -eq 0) { Write-Host 'Screenshots unchanged. Check the guide before publishing.'; exit 0 }
    git -c user.name='github-actions[bot]' -c user.email='41898282+github-actions[bot]@users.noreply.github.com' commit -m "docs: capture $tag on Windows with synthetic data" -- $guide
    if ($LASTEXITCODE -ne 0) { throw 'Cannot create screenshot commit' }
    git -c credential.helper= -c 'credential.helper=!gh auth git-credential' push origin HEAD:refs/heads/main
    if ($LASTEXITCODE -ne 0) { throw 'Cannot add screenshots to main. Check for concurrent edits.' }
    Write-Host "Screenshots ready for review. Verify images and update README, then run Windows again to publish $tag."
    exit 0
}
foreach ($key in $names) { if (!(Test-Path "$guide/$key.png")) { throw "Missing screenshot $key" } }
if (!(Test-Path excel.png) -or !(Test-Path RULES.md)) { throw 'Update the illustrated manual before publishing' }
$notes = @"
## GP 产出助手 $tag

[**下载 Windows x64 绿色版**](https://github.com/$env:GITHUB_REPOSITORY/releases/download/$tag/GPOutput.exe) · [图文说明](https://github.com/$env:GITHUB_REPOSITORY/blob/$tag/README.md) · [自测记录](https://github.com/$env:GITHUB_REPOSITORY/actions/runs/$env:GITHUB_RUN_ID)

双击 GPOutput.exe，拖入一个或多个月份的 GP 表。Windows 10 / 11 x64 可离线运行，无需安装 Office 或 .NET。程序未经商业签名，首次运行可能出现系统信誉提示。

- 新增项目投入与流动、人员贡献与负荷、可轮播的大屏和分级预警。
- 可配置非项目关键词和预警阈值。培训、内培和待岗命中时有效排班计 0，外派保留蓝底空白。
- 月度产出按整月生成。HTML 和 Excel 分析报告可按筛选范围或全部数据导出。Demo 文件全部使用虚构人员和项目。

SHA-256  $hash
"@
gh release create $tag out/GPOutput.exe out/SelfTest.txt out/Benchmark.txt out/SHA256SUMS.txt out/Demo.html out/Demo.xlsx ThirdParty.md THIRD-PARTY-NOTICES.txt --repo $env:GITHUB_REPOSITORY --target $env:GITHUB_SHA --title "GP 产出助手 $tag · Windows x64" --notes $notes
if ($LASTEXITCODE -ne 0) { throw 'Release creation failed. Existing versions must not be overwritten.' }
