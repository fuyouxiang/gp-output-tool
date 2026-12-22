# GitHub Actions only. Run after Test-Windows.ps1 succeeds on the same runner.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
if ($env:GITHUB_EVENT_NAME -ne 'workflow_dispatch' -or $env:GITHUB_REF -ne 'refs/heads/main') { throw 'Release from main via Windows workflow only' }
$version = ([xml](Get-Content -Raw GpOutput.csproj)).SelectSingleNode('/Project/PropertyGroup/Version').InnerText
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'Invalid version' }
$tag = "v$version"
$hash = (Get-FileHash out/GPOutput.exe -Algorithm SHA256).Hash.ToLowerInvariant()
if ((Get-Content out/SHA256SUMS.txt -Raw).Trim() -ne "$hash  GPOutput.exe") { throw 'Release binary changed after tests' }
if (!(Select-String -Path out/SelfTest.txt -Pattern 'PASS  Windows GUI startup' -Quiet)) { throw 'No GUI test result' }
$notes = @"
## GP 产出助手 $tag

下载 **GPOutput.exe** 并双击运行。适用 64 位 Windows 10 / 11，无需安装 .NET 或 Office。数据仅在本机处理。程序未做商业代码签名，首次启动可能出现系统信誉提示。请先核对校验值。

- 读取 GP 月排班，保留项目颜色、转项目、请假、加班、入离职与试用期标记。
- 自动汇总内部产出与应出勤，导出前可校对人员、调整休息日。具体规则和限制见 [使用说明](https://github.com/$env:GITHUB_REPOSITORY/blob/$tag/README.md)。
- 同一份程序已在 Windows 上自动完成表格转换、读回校验和窗口启动测试，结果见 SelfTest.txt。[运行记录](https://github.com/$env:GITHUB_REPOSITORY/actions/runs/$env:GITHUB_RUN_ID)

SHA-256  $hash
"@
gh release create $tag out/GPOutput.exe out/SelfTest.txt out/SHA256SUMS.txt ThirdParty.md THIRD-PARTY-NOTICES.txt --repo $env:GITHUB_REPOSITORY --target $env:GITHUB_SHA --title "GP 产出助手 $tag · Windows x64" --notes $notes
if ($LASTEXITCODE -ne 0) { throw 'Release creation failed. Existing versions must not be overwritten.' }
