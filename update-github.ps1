#requires -Version 7.0
# 只有默认的 Source 模式联网。检查、预览和整理正式附件均在本机完成。
[CmdletBinding(DefaultParameterSetName = 'Source')]
param(
    [Parameter(ParameterSetName = 'Source')]
    [Parameter(ParameterSetName = 'Check')]
    [string]$Message = ('更新源码 ' + (Get-Date -Format 'yyyy-MM-dd HH:mm')),
    [Parameter(ParameterSetName = 'Check')][switch]$CheckOnly,
    [Parameter(ParameterSetName = 'Preview')][switch]$Preview,
    [Parameter(ParameterSetName = 'Prepare')][switch]$PrepareRelease
)
$mode = $PSCmdlet.ParameterSetName
$ErrorActionPreference='Stop'
$root=$PSScriptRoot
$repository='https://github.com/yuxmic/DocxMathTypeBatch.git'
$publicName='yuxmic'
$publicEmail='159784959+yuxmic@users.noreply.github.com'

function Invoke-ProjectGit {
    & git -C $root @args
    if($LASTEXITCODE -ne 0){throw ('Git 操作失败：'+$args[0]+'。未继续推送。')}
}

if((Invoke-ProjectGit rev-parse --show-toplevel).Replace('/','\') -ne $root.Replace('/','\')){throw '请将脚本放在 DocxMathTypeBatch 仓库根目录。'}
$head = Invoke-ProjectGit rev-parse HEAD
# 预览按工作区清单建立独立快照，可在未关联远端的开发分支使用。
if ($mode -ne 'Preview') {
    if((Invoke-ProjectGit branch --show-current) -ne 'main'){throw '请先切回 main 分支。'}
    foreach($direction in @(@('remote','get-url','--all','origin'),@('remote','get-url','--push','--all','origin'))){
        $urls=@(Invoke-ProjectGit @direction)
        if($urls.Count -ne 1 -or $urls[0] -cne $repository){throw 'origin 必须只指向公开的 DocxMathTypeBatch 仓库。'}
    }
    & git -C $root diff --cached --quiet
    if($LASTEXITCODE -eq 1){throw '暂存区已有改动，请先取消暂存后再使用一键更新；文件内容不会丢失。'}
    if($LASTEXITCODE -ne 0){throw '无法检查暂存区。'}
    if ($mode -eq 'Source') { Invoke-ProjectGit fetch --no-tags origin main }
    $baseline=Invoke-ProjectGit rev-parse refs/remotes/origin/main
    if($head -ne $baseline){throw '本地与 origin/main 不一致。请先同步远程改动，或处理未推送提交；脚本不会自动合并、重置或强推。'}
}
$names=@(Get-Content -LiteralPath (Join-Path $root 'upload-files.txt') -Encoding utf8|Where-Object {$_ -and -not $_.StartsWith('#')})
$previous=@(Invoke-ProjectGit show HEAD:upload-files.txt|Where-Object {$_ -and -not $_.StartsWith('#')})
$removed=@($previous|Where-Object {$_ -cnotin $names})

$sandbox=Join-Path $root ('临时文件夹/github-update-'+[Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $sandbox|Out-Null
$originalIndex=$env:GIT_INDEX_FILE
try{
    # 独立索引只收集清单文件，不改用户暂存区；移出清单的旧文件仅取消跟踪。
    $env:GIT_INDEX_FILE=Join-Path $sandbox 'index'
    Invoke-ProjectGit read-tree HEAD
    if($removed.Count){Invoke-ProjectGit rm --cached --ignore-unmatch -- @removed|Out-Null}
    & (Join-Path $root 'check-upload.ps1')
    # 使用 NUL 分隔的字面路径，深层目录增多后仍不受命令行长度和通配符影响。
    $paths = Join-Path $sandbox 'files.nul'
    [IO.File]::WriteAllText($paths, ($names -join [char]0) + [char]0, [Text.UTF8Encoding]::new($false))
    Invoke-ProjectGit --literal-pathspecs add "--pathspec-from-file=$paths" --pathspec-file-nul
    $tree=Invoke-ProjectGit write-tree
    $committedNames=@(Invoke-ProjectGit -c core.quotePath=false ls-tree -r --name-only $tree)
    if(Compare-Object -ReferenceObject $names -DifferenceObject $committedNames -CaseSensitive){throw '实际提交文件与白名单不一致。'}
    # 从 Git 对象回读实际上传字节，过滤器或暂存内容也必须通过同一隐私检查。
    $archive=Join-Path $sandbox 'source.zip'
    $snapshot=Join-Path $sandbox 'source'
    Invoke-ProjectGit archive --format=zip "--output=$archive" $tree
    [IO.Compression.ZipFile]::ExtractToDirectory($archive,$snapshot)
    $snapshotNames=@(Get-Content -LiteralPath (Join-Path $snapshot 'upload-files.txt') -Encoding utf8|Where-Object {$_ -and -not $_.StartsWith('#')})
    if(Compare-Object -ReferenceObject $names -DifferenceObject $snapshotNames -CaseSensitive){throw 'Git 中的白名单与已检查清单不一致。'}
    & (Join-Path $root 'check-upload.ps1') -ProjectDirectory $snapshot -PrivacyDirectory $root
    $matchesHead = $tree -eq (Invoke-ProjectGit rev-parse 'HEAD^{tree}')
    Write-Output ("公开文件 {0} 个，移出白名单 {1} 个，源码树 {2}" -f $names.Count, $removed.Count, $tree)
    if ($mode -in 'Preview', 'Prepare') {
        if ($mode -eq 'Prepare' -and -not $matchesHead) {
            throw '公开源码与 HEAD 不一致。请先预览，确认并更新源码后再整理正式附件。'
        }
        . (Join-Path $snapshot 'release/inputs.ps1')
        $versions = Get-ReleaseVersions
        $tag = 'v' + $versions.Version
        if ($mode -eq 'Prepare' -and (Invoke-ProjectGit tag --list $tag)) {
            throw "本地已存在标签 $tag，不能用同一版本重做正式附件。"
        }
        $previousTag = @(Invoke-ProjectGit tag --merged $head --list 'v[0-9]*' --sort=-version:refname)[0]
        $provenance = @{
            SourceTree = $tree
            SourceCommit = if ($matchesHead) { $head }
            PreviousReleaseTag = $previousTag
            PreviousSourceCommit = if ($previousTag) { Invoke-ProjectGit rev-list -1 $previousTag }
        }
        # 只在经回读检查的公开快照内编译，不读取工作区的旧程序和打包记录。
        $env:GIT_INDEX_FILE = $originalIndex
        Push-Location -LiteralPath $snapshot
        try {
            & (Join-Path $snapshot 'release/prepare-assets.ps1') -ProjectDirectory $root -Provenance $provenance -Preview:($mode -eq 'Preview')
        } finally { Pop-Location }
        return
    }
    $metadata=Join-Path $sandbox 'metadata'
    New-Item -ItemType Directory -Path $metadata|Out-Null
    'commit.txt'|Set-Content -LiteralPath (Join-Path $metadata 'upload-files.txt') -Encoding utf8
    $Message|Set-Content -LiteralPath (Join-Path $metadata 'commit.txt') -Encoding utf8
    & (Join-Path $root 'check-upload.ps1') -ProjectDirectory $metadata -PrivacyDirectory $root
    Write-Output ('源码目标 '+$repository)
    Invoke-ProjectGit diff --cached --stat
    if($mode -eq 'Check'){Write-Output 'CHECK_ONLY_PASSED：未联网、未提交、未推送；远程状态以本地缓存为准。';return}
    if($matchesHead){Write-Output '源码没有变化，无需推送。';return}
    # 直接用已检查的树创建提交，避免提交钩子再次修改文件；固定公开身份。
    $identityVariables=@('GIT_AUTHOR_NAME','GIT_AUTHOR_EMAIL','GIT_COMMITTER_NAME','GIT_COMMITTER_EMAIL')
    $savedIdentity=@{}
    try{
        foreach($variable in $identityVariables){
            $savedIdentity[$variable]=[Environment]::GetEnvironmentVariable($variable,'Process')
            $value=if($variable.EndsWith('_EMAIL')){$publicEmail}else{$publicName}
            [Environment]::SetEnvironmentVariable($variable,$value,'Process')
        }
        $commit=Invoke-ProjectGit commit-tree $tree -p $head -m $Message
    }finally{
        foreach($variable in $identityVariables){
            if($null -eq $savedIdentity[$variable]){Remove-Item -LiteralPath ('Env:'+$variable)}
            else{[Environment]::SetEnvironmentVariable($variable,$savedIdentity[$variable],'Process')}
        }
    }
    # 只发送本次已检查的提交与 main，不附带标签；失败时本地分支保持原位，修复后可重试。
    Invoke-ProjectGit push --no-follow-tags --recurse-submodules=no $repository ($commit+':refs/heads/main')
    Invoke-ProjectGit update-ref refs/heads/main $commit $head
    $env:GIT_INDEX_FILE=$originalIndex
    Invoke-ProjectGit read-tree $commit
    Invoke-ProjectGit update-ref refs/remotes/origin/main $commit $baseline
    Write-Output ('GITHUB_SOURCE_UPDATED：'+$commit)
    Write-Output '仅更新了源码。需要整理正式附件时运行 .\update-github.ps1 -PrepareRelease。'
}finally{
    $env:GIT_INDEX_FILE=$originalIndex
    # 只清理本次创建的临时副本，删除前确认目标位于项目临时目录。
    $resolved=[IO.Path]::GetFullPath($sandbox)
    $temporaryRoot=[IO.Path]::GetFullPath((Join-Path $root '临时文件夹'))+[IO.Path]::DirectorySeparatorChar
    if(-not $resolved.StartsWith($temporaryRoot,[StringComparison]::OrdinalIgnoreCase)){throw '临时目录清理越界。'}
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
