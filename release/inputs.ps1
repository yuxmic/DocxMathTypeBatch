#requires -Version 7.0
# 构建和打包共用源文件中的版本声明，标签只在文件名和发布页面使用。
function Get-ReleaseVersions {
    $root = Split-Path -Parent $PSScriptRoot
    $header = Get-Content -LiteralPath (Join-Path $root 'src/app_version.h') -Raw
    $metadata = Get-Content -LiteralPath (Join-Path $root 'skills/docx-latex-to-mathtype/SKILL.md') -Raw
    if ($header -notmatch '(?m)^#define DMTB_VERSION "(\d+\.\d+\.\d+)"\s*$') {
        throw '无法读取程序版本。'
    }
    $version = $Matches[1]
    if ($header -notmatch '(?m)^#define DMTB_VERSION_NUMBERS ([0-9, ]+)\s*$' -or
        $Matches[1].Replace(' ', '') -ne ($version.Replace('.', ',') + ',0')) {
        throw '程序文本版本与 Windows 资源版本不一致。'
    }
    if ($header -notmatch '(?m)^#define DMTB_CLI_CONTRACT "(\d+)"\s*$') {
        throw '无法读取程序接口版本。'
    }
    $contract = [int]$Matches[1]
    if ($metadata -notmatch '(?m)^  cli_contract: "(\d+)"\s*$' -or [int]$Matches[1] -ne $contract) {
        throw 'Skill 声明的接口版本与程序不一致。'
    }
    if ($metadata -notmatch '(?m)^  version: "(\d+\.\d+\.\d+)"\s*$') {
        throw '无法读取 Skill 版本。'
    }
    [pscustomobject]@{ Version = $version; SkillVersion = $Matches[1]; CliContractVersion = $contract }
}

# 将编译单元、公开头文件、资源和构建选项一起记录。说明文档变动无需重新编译。
function Get-BuildInputHash([string]$Component, [string[]]$Sources) {
    $root = Split-Path -Parent $PSScriptRoot
    $public = Get-Content -LiteralPath (Join-Path $root 'upload-files.txt')
    $inputs = @('build.ps1', 'release/inputs.ps1', 'assets/app.rc') + $Sources
    $inputs += if ($Component -eq 'Gui') { 'assets/app_icon.ico', 'assets/author.png' } else { 'skills/docx-latex-to-mathtype/SKILL.md' }
    $inputs += @($public -clike 'src/*.h')
    $entries = foreach ($file in $inputs) {
        if ($file -cnotin $public) { throw "构建输入未列入公开清单 $file" }
        $hash = (Get-FileHash -LiteralPath (Join-Path $root $file) -Algorithm SHA256).Hash
        "$hash  $file"
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes(($entries -join [char]10))
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
}
