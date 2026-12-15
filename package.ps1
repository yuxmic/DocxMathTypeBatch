#requires -Version 7.0
# 仅从公开清单和指定组件的构建结果打包。显式提供的版本号用来核对源码。
param(
    [string]$Version,
    [string]$SkillVersion,
    [ValidateSet('All', 'Exe', 'Skill')][string]$Target = 'All'
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'release/inputs.ps1')
$declared = Get-ReleaseVersions
if (($Version -and $Version -cne ('v' + $declared.Version)) -or
    ($SkillVersion -and $SkillVersion -cne ('v' + $declared.SkillVersion))) {
    throw '指定的版本号与源码声明不符。'
}
$Version = 'v' + $declared.Version
$SkillVersion = 'v' + $declared.SkillVersion
$dist = Join-Path $PSScriptRoot 'dist'
$guide = Join-Path $PSScriptRoot 'docs/简要使用说明.txt'
$license = Join-Path $PSScriptRoot 'LICENSE'
$skill = 'docx-latex-to-mathtype'
$packages = [ordered]@{}
if ($Target -in 'All', 'Exe') { $packages.Gui = "DocxMathTypeBatch-$Version-win-x64" }
if ($Target -in 'All', 'Skill') { $packages.Agent = "$skill-skill-$SkillVersion" }

# 先检查全部目标，防止第二个包重名时只留下第一个包。
foreach ($name in $packages.Values) {
    foreach ($suffix in '', '.zip', '.json') {
        if (Test-Path -LiteralPath (Join-Path $dist ($name + $suffix))) {
            throw "dist/$name$suffix 已存在，保留原件。试打包请使用 .\update-github.ps1 -Preview。"
        }
    }
}

function Get-CheckedBinary([string]$Component, [string]$FileName) {
    $path = Join-Path $PSScriptRoot "build/bin/$FileName"
    $record = Join-Path $PSScriptRoot "build/bin/$($Component.ToLowerInvariant())-build-info.json"
    $build = Get-Content -LiteralPath $record -Raw | ConvertFrom-Json
    $hash = (Get-FileHash -LiteralPath $path).Hash
    if ($build.ExecutableSHA256 -ne $hash -or -not $build.SourceFiles -or
        $build.BuildInputSHA256 -ne (Get-BuildInputHash $Component $build.SourceFiles)) {
        throw "成品或构建输入已变化，请先运行 .\build.ps1 -Target $Component。"
    }
    $product = [Diagnostics.FileVersionInfo]::GetVersionInfo($path)
    if ($product.ProductName -ne 'DocxMathTypeBatch' -or $product.ProductVersion -ne $declared.Version -or
        $product.OriginalFilename -ne $FileName) { throw "$FileName 程序资源版本或组件身份不符。" }

    $files = @($path, $license)
    $allowed = @('ole32.dll','oleaut32.dll','user32.dll','xmllite.dll','crypt32.dll','gdi32.dll','advapi32.dll','kernel32.dll')
    if ($Component -eq 'Gui') {
        if (-not $build.EmbeddedGuiManifest) { throw 'GUI 缺少嵌入清单。' }
        if ((Get-Content -LiteralPath $guide -TotalCount 1) -cne "DocxMathTypeBatch $Version") {
            throw '简要使用说明的版本与程序不符。'
        }
        $files += $guide
        # “关于”窗口通过 SHCreateMemStream 读取内置头像，只有桌面版需要 SHLWAPI。
        $allowed += @('comctl32.dll','comdlg32.dll','shell32.dll','shlwapi.dll','gdiplus.dll','d2d1.dll','dwrite.dll','uxtheme.dll')
    } else {
        $allowed += @('combase.dll','api-ms-win-core-winrt-l1-1-0.dll','api-ms-win-core-winrt-error-l1-1-1.dll','api-ms-win-core-winrt-string-l1-1-0.dll')
    }
    if ($build.Machine -ne 'x64' -or $build.ClrDirectory -ne 0 -or -not $build.ImportedDlls -or
        ($build.ImportedDlls | Where-Object { $_ -notin $allowed }) -or (Get-Item -LiteralPath $path).Length -gt 2MB) {
        throw "$FileName 的 PE 依赖、架构或大小不符合发布约定。"
    }
    foreach ($file in $files) {
        $bytes = [IO.File]::ReadAllBytes($file)
        foreach ($encoding in [Text.Encoding]::UTF8, [Text.Encoding]::Unicode) {
            $text = $encoding.GetString($bytes)
            foreach ($value in $PSScriptRoot, $env:USERPROFILE, $env:USERNAME) {
                if ($value -and $text.Contains($value)) { throw "$FileName 发布文件含本机路径或身份。" }
            }
        }
    }

    # 实际查询两个程序，核对界面类型、应用版本和接口，防止互相替代。
    $identity = & $path --describe --json | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0 -or $identity.Application -ne 'DocxMathTypeBatch' -or
        $identity.Version -ne $declared.Version -or $identity.CliContractVersion -ne $declared.CliContractVersion -or
        -not $identity.ReportSchemaVersion) { throw "$FileName 自报版本或接口不符。" }
    if ($Component -eq 'Agent') {
        if (-not $identity.Headless -or $identity.Engine -ne 'DocxMathTypeEngine' -or
            $identity.SkillVersion -ne $declared.SkillVersion) { throw 'Skill 版本或引擎身份不符。' }
    } elseif ($identity.Headless -or $identity.Engine) {
        throw '桌面包误用了无界面引擎。'
    }
    [pscustomobject]@{ Path = $path; Hash = $hash; Identity = $identity }
}

# 从 ZIP 读取每项并与打包前的摘要比较，同时拒绝重名和多余文件。
function Test-PackageArchive([string]$Zip, $Expected) {
    $archive = [IO.Compression.ZipFile]::OpenRead($Zip)
    try {
        $seen = [Collections.Generic.HashSet[string]]::new()
        if ($archive.Entries.Count -ne $Expected.Count) { throw 'ZIP 文件数量错误。' }
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName -cnotin $Expected.Keys -or -not $seen.Add($entry.FullName)) {
                throw "ZIP 文件名异常 $($entry.FullName)"
            }
            $stream = $entry.Open()
            try { $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream)) }
            finally { $stream.Dispose() }
            if ($hash -ne $Expected[$entry.FullName]) { throw "ZIP 字节不符 $($entry.FullName)" }
        }
    } finally { $archive.Dispose() }
}

$publicHashes = & (Join-Path $PSScriptRoot 'check-upload.ps1') -PassThru
$binaries = @{}
if ($packages.Contains('Gui')) { $binaries.Gui = Get-CheckedBinary Gui 'DocxMathTypeBatch.exe' }
if ($packages.Contains('Agent')) { $binaries.Agent = Get-CheckedBinary Agent 'DocxMathTypeEngine.exe' }
if ($binaries.Count -eq 2 -and $binaries.Gui.Identity.ReportSchemaVersion -ne $binaries.Agent.Identity.ReportSchemaVersion) {
    throw '桌面程序和引擎的报告格式版本不一致。'
}

$stage = Join-Path $dist ('.package-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($stage)
try {
    foreach ($component in $packages.Keys) {
        $name = $packages[$component]
        $binary = $binaries[$component]
        $folder = Join-Path $stage $name
        $zip = $folder + '.zip'
        $sources = [ordered]@{}
        $expected = [ordered]@{}
        $info = [ordered]@{
            Status = 'PACKAGED'
            License = 'MIT'
            Folder = "dist/$name"
            Zip = "dist/$name.zip"
            CliContractVersion = $binary.Identity.CliContractVersion
            ReportSchemaVersion = $binary.Identity.ReportSchemaVersion
            SampleTestsRun = $false
        }
        if ($component -eq 'Gui') {
            $exeName = 'DocxMathTypeBatch.exe'
            $sources['简要使用说明.txt'] = 'docs/简要使用说明.txt'
            $sources['LICENSE'] = 'LICENSE'
            $info.Version = $Version
            $info.ExeSHA256 = $binary.Hash
            $info.SourceSHA256 = $publicHashes
        } else {
            $exeName = "$skill/bin/DocxMathTypeEngine.exe"
            foreach ($path in $publicHashes.Keys) {
                if ($path.StartsWith("skills/$skill/")) { $sources[$path.Substring('skills/'.Length)] = $path }
            }
            if (-not $sources.Contains("$skill/SKILL.md")) { throw '公开清单缺少 SKILL.md。' }
            $sources["$skill/LICENSE"] = 'LICENSE'
            $info.Version = $SkillVersion
            $info.BundledApplicationVersion = $Version
            $info.BundledExeSHA256 = $binary.Hash
            $info.Engine = $binary.Identity.Engine
            $info.SourceSHA256 = $expected
        }
        foreach ($entry in $sources.Keys) {
            $dest = Join-Path $folder $entry
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($dest))
            Copy-Item -LiteralPath (Join-Path $PSScriptRoot $sources[$entry]) -Destination $dest
            $expected[$entry] = $publicHashes[$sources[$entry]]
        }
        # 只使用已验证的 build/bin 成品，忽略开发目录里可能残留的副本。
        $dest = Join-Path $folder $exeName
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($dest))
        Copy-Item -LiteralPath $binary.Path -Destination $dest
        $expected[$exeName] = $binary.Hash
        [IO.Compression.ZipFile]::CreateFromDirectory($folder, $zip)
        Test-PackageArchive $zip $expected
        $info.Files = @($expected.Keys)
        $info.ArchiveReadBackVerified = $true
        $info.ZipSHA256 = (Get-FileHash -LiteralPath $zip).Hash
        $info | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath ($folder + '.json') -Encoding utf8
    }
    # 两包全部校验完成后才交付。Move 遇到同名结果会报错并保留旧文件。
    foreach ($name in $packages.Values) {
        $source = Join-Path $stage $name
        $dest = Join-Path $dist $name
        [IO.Directory]::Move($source, $dest)
        [IO.File]::Move($source + '.zip', $dest + '.zip')
        [IO.File]::Move($source + '.json', $dest + '.json')
        $prefix = if ($name -eq $packages.Gui) { 'PACKAGE_CREATED' } else { 'SKILL_PACKAGE_CREATED' }
        Write-Output ("{0}: dist/{1}.zip" -f $prefix, $name)
    }
} finally {
    $resolved = [IO.Path]::GetFullPath($stage)
    if ([IO.Path]::GetDirectoryName($resolved) -ne $dist) { throw '打包临时目录越界。' }
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
