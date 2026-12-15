#requires -Version 7.0
# 由 update-github.ps1 在已检查的 Git 快照中调用。所有中间产物留在快照内。
param(
    [Parameter(Mandatory)][string]$ProjectDirectory,
    [Parameter(Mandatory)][hashtable]$Provenance,
    [switch]$Preview
)
$ErrorActionPreference = 'Stop'
$source = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'inputs.ps1')
$versions = Get-ReleaseVersions
$tag = 'v' + $versions.Version
$skillTag = 'v' + $versions.SkillVersion
$skill = 'docx-latex-to-mathtype'
if ($Preview) {
    $treeId = $Provenance.SourceTree.Substring(0, 10)
    $runId = [guid]::NewGuid().ToString('N').Substring(0, 6)
    $destination = Join-Path $ProjectDirectory "build/release-preview/$tag-$treeId-$runId"
} else {
    if (-not $Provenance.SourceCommit) { throw '正式附件缺少源码提交。' }
    $destination = Join-Path $ProjectDirectory "dist/$tag-release-assets"
}
if (Test-Path -LiteralPath $destination) { throw "附件目录已存在，已保留原件 $destination" }

Write-Output "正在从公开源码构建桌面版 $tag 和 Skill $skillTag"
& (Join-Path $source 'build.ps1') -Target Release
& (Join-Path $source 'package.ps1') -Target All -Version $tag -SkillVersion $skillTag
$gui = Get-Content -LiteralPath (Join-Path $source "dist/DocxMathTypeBatch-$tag-win-x64.json") -Raw | ConvertFrom-Json
$agent = Get-Content -LiteralPath (Join-Path $source "dist/$skill-skill-$skillTag.json") -Raw | ConvertFrom-Json
$assets = Join-Path $source 'release-assets'
[void][IO.Directory]::CreateDirectory($assets)
$exe = 'DocxMathTypeBatch.exe'
$exePath = Join-Path $assets $exe
Copy-Item -LiteralPath (Join-Path $source $gui.Folder $exe) -Destination $exePath
$expected = [ordered]@{ $exe = $gui.ExeSHA256 }
foreach ($package in $gui, $agent) {
    if (-not $package.ArchiveReadBackVerified) { throw '交付包未通过 ZIP 校验。' }
    Copy-Item -LiteralPath (Join-Path $source $package.Zip) -Destination $assets
    $expected[[IO.Path]::GetFileName($package.Zip)] = $package.ZipSHA256
}
$artifacts = foreach ($name in $expected.Keys) {
    $file = Get-Item -LiteralPath (Join-Path $assets $name)
    $hash = (Get-FileHash -LiteralPath $file.FullName).Hash
    if ($hash -ne $expected[$name]) { throw "附件与打包结果不一致 $name" }
    [ordered]@{ Name = $name; Bytes = $file.Length; SHA256 = $hash }
}

# 从待交付的 ZIP 解压，在没有开发目录配置的情况下确认两个 PowerShell 均连接到包内引擎。
$extracted = Join-Path $source 'extracted'
[IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $assets ([IO.Path]::GetFileName($agent.Zip))), $extracted)
$engine = Join-Path $extracted $skill 'bin/DocxMathTypeEngine.exe'
$connect = Join-Path $extracted $skill 'scripts/connect.ps1'
if ((Get-FileHash -LiteralPath $engine).Hash -ne $agent.BundledExeSHA256 -or
    $agent.BundledExeSHA256 -eq $gui.ExeSHA256) { throw 'Skill 未包含独立的无界面引擎。' }
$shell5 = Join-Path $env:SystemRoot 'System32/WindowsPowerShell/v1.0/powershell.exe'
foreach ($shell in $shell5, (Join-Path $PSHOME 'pwsh.exe')) {
    $connection = & $shell -NoProfile -NonInteractive -File $connect | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0 -or $connection.Status -ne 'CONNECTED' -or
        $connection.ExecutablePath -ne $engine -or $connection.ApplicationVersion -ne $versions.Version -or
        $connection.SkillVersion -ne $versions.SkillVersion -or $connection.CliContractVersion -ne $versions.CliContractVersion) {
        throw "解压后的 Skill 连接失败或版本不符 $([IO.Path]::GetFileName($shell))"
    }
}

# 只记录本轮实际完成的检查。尚未提交的预览用源码树标识，提交号保留空值。
$info = [ordered]@{
    Application = 'DocxMathTypeBatch'
    Version = $versions.Version
    SkillVersion = $versions.SkillVersion
    Engine = $agent.Engine
    EngineSHA256 = $agent.BundledExeSHA256
    CliContractVersion = $versions.CliContractVersion
    ReportSchemaVersion = $agent.ReportSchemaVersion
    Tag = $tag
    Preview = [bool]$Preview
    SourceCommit = $Provenance.SourceCommit
    SourceTree = $Provenance.SourceTree
    PreviousReleaseTag = $Provenance.PreviousReleaseTag
    PreviousSourceCommit = $Provenance.PreviousSourceCommit
    Artifacts = $artifacts
    Validation = [ordered]@{
        CleanPublicSourceBuild = $true
        CommonControlsV6 = $true
        BothPackagesContainSameExe = $false
        HeadlessSkillEngine = $true
        ArchiveReadBackVerified = $true
        PowerShell51Connect = $true
        PowerShell7Connect = $true
        SampleTestsRun = $false
    }
}
$infoPath = Join-Path $assets 'release-info.json'
$info | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $infoPath -Encoding utf8
$expected['release-info.json'] = (Get-FileHash -LiteralPath $infoPath).Hash
$sums = foreach ($name in $expected.Keys) { $expected[$name].ToLowerInvariant() + '  ' + $name }
$sums | Set-Content -LiteralPath (Join-Path $assets 'SHA256SUMS.txt') -Encoding utf8

# 五个文件一起交付。同名目录会导致移动失败，已发布的文件不会被替换。
[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($destination))
[IO.Directory]::Move($assets, $destination)
$status = if ($Preview) { 'RELEASE_PREVIEW_CREATED' } else { 'RELEASE_ASSETS_READY' }
Write-Output ("{0}: {1}" -f $status, $destination)
Write-Output '已在本机生成五个附件，未联网、未创建标签、未发布。'

# 只有正式附件已完整交付到 dist 后才同步。同步失败时保留附件，允许单独重试。
if (-not $Preview) {
    & (Join-Path $PSScriptRoot 'sync-codex-skill.ps1') -ProjectDirectory $ProjectDirectory
}
