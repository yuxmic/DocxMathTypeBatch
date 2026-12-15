#requires -Version 7.0
# 从本机当前版本的正式发布包更新 Codex。也可在附件生成后单独运行本脚本重试。
param([string]$ProjectDirectory = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'inputs.ps1')
$versions = Get-ReleaseVersions
$tag = 'v' + $versions.Version
$skill = 'docx-latex-to-mathtype'
$assets = Join-Path $ProjectDirectory "dist/$tag-release-assets"
$info = Get-Content -LiteralPath (Join-Path $assets 'release-info.json') -Raw | ConvertFrom-Json
if ($info.Preview -ne $false -or -not $info.SourceCommit -or $info.Tag -cne $tag -or
    $info.Version -ne $versions.Version -or $info.SkillVersion -ne $versions.SkillVersion) {
    throw '本机正式发布记录与当前版本不符，未更改 Codex。'
}
$name = "$skill-skill-v$($versions.SkillVersion).zip"
$zip = Join-Path $assets $name
$package = $info.Artifacts | Where-Object Name -CEQ $name
if ($package.SHA256 -ne (Get-FileHash -LiteralPath $zip).Hash) {
    throw "发布包 $name 与发布记录的 SHA-256 不符，未更改 Codex。"
}

# 文件名和内容均相同时跳过，避免重复备份，也能识别同版本的本地预览程序。
function Get-SkillFileHashes([string]$Directory) {
    foreach ($file in Get-ChildItem -LiteralPath $Directory -File -Recurse -Force) {
        [IO.Path]::GetRelativePath($Directory, $file.FullName) + ' ' + (Get-FileHash -LiteralPath $file.FullName).Hash
    }
}

$codex = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
if (-not [IO.Path]::IsPathFullyQualified($codex)) { throw 'CODEX_HOME 需要使用绝对路径。' }
$codex = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($codex))
$skills = Join-Path $codex 'skills'
$installed = Join-Path $skills $skill
$backups = Join-Path $codex 'skill-backups'
$id = [guid]::NewGuid().ToString('N')
$stage = Join-Path $codex ".skill-update-$id"
$incoming = Join-Path $stage $skill
$backup = Join-Path $backups "$skill-before-$tag-$id"

# 解压目录和旧版备份都在 skills 外部，同卷改名可避免新旧脚本混用。
foreach ($path in $skills, $installed, $backups) {
    if ((Test-Path -LiteralPath $path) -and ((Get-Item -LiteralPath $path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "Codex 目录是链接，未替换 $path"
    }
}
[void][IO.Directory]::CreateDirectory($stage)
try {
    [IO.Compression.ZipFile]::ExtractToDirectory($zip, $stage)
    $manifest = Get-Content -LiteralPath (Join-Path $incoming 'SKILL.md') -Raw
    $engine = Join-Path $incoming 'bin/DocxMathTypeEngine.exe'
    if ($manifest -notmatch "(?m)^name: $skill\s*$" -or
        $manifest -notmatch '(?m)^  version: "([^"]+)"\s*$' -or $Matches[1] -ne $info.SkillVersion -or
        (Get-FileHash -LiteralPath $engine).Hash -ne $info.EngineSHA256) {
        throw '包内 Skill 声明或独立引擎与发布记录不符，未更改 Codex。'
    }
    $exists = Test-Path -LiteralPath $installed -PathType Container
    if ($exists) {
        $newFiles = @(Get-SkillFileHashes $incoming)
        $oldFiles = @(Get-SkillFileHashes $installed)
        if (-not (Compare-Object $newFiles $oldFiles -CaseSensitive)) {
            Write-Output "CODEX_SKILL_CURRENT  $skill v$($info.SkillVersion)"
            return
        }
        [void][IO.Directory]::CreateDirectory($backups)
        [IO.Directory]::Move($installed, $backup)
    } else {
        [void][IO.Directory]::CreateDirectory($skills)
    }
    try {
        [IO.Directory]::Move($incoming, $installed)
    } catch {
        if ($exists) { [IO.Directory]::Move($backup, $installed) }
        throw
    }
    if ($exists) { Write-Output "旧版 Skill 已备份到 $backup" }
    Write-Output "CODEX_SKILL_UPDATED  $skill v$($info.SkillVersion)  $installed"
} finally {
    # 仅清理为本次解压创建的目录，保留已安装的 Skill 和旧版备份。
    if ([IO.Path]::GetDirectoryName($stage) -ne $codex) { throw 'Skill 临时目录越界。' }
    Remove-Item -LiteralPath $stage -Recurse -Force
}
