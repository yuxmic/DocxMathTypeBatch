#requires -Version 7.0
# 原生 C++ 构建：工具链来自系统安装，源码与生成物全部位于当前项目。
param([ValidateSet('All','Native','Scan','Convert','Gui','Agent','Release','Prototype')][string]$Target='All')
$ErrorActionPreference='Stop'
$projectRoot=$PSScriptRoot
. (Join-Path $projectRoot 'release/inputs.ps1')
$bin=Join-Path $projectRoot 'build/bin'
$objectRoot=Join-Path $projectRoot 'build/obj'
$objects=Join-Path $objectRoot ([Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $bin,$objects -Force | Out-Null
$vswhere=Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$vsRoot=(& $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath)
if(-not $vsRoot){throw '未找到 MSVC 编译工具。'}
$toolset=[IO.File]::ReadAllText((Join-Path $vsRoot.Trim() 'VC/Auxiliary/Build/Microsoft.VCToolsVersion.default.txt')).Trim()
$tools=Join-Path $vsRoot.Trim() ('VC/Tools/MSVC/'+$toolset)
$sdk=(Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots').KitsRoot10
$sdkVersion=Get-ChildItem -LiteralPath (Join-Path $sdk 'Include') -Directory | Where-Object {Test-Path -LiteralPath (Join-Path $_.FullName 'um/msopc.h')} | Sort-Object {[version]$_.Name} -Descending | Select-Object -First 1 -ExpandProperty Name
if(-not $sdkVersion){throw '未找到 Windows SDK。'}
$previousInclude,$previousLib,$previousPath=$env:INCLUDE,$env:LIB,$env:PATH
try{
    $env:INCLUDE=@((Join-Path $tools 'include'))+@('ucrt','shared','um','winrt','cppwinrt'|ForEach-Object {Join-Path $sdk ('Include/'+$sdkVersion+'/'+$_)}) -join ';'
    $env:LIB=@((Join-Path $tools 'lib/x64'))+@('ucrt','um'|ForEach-Object {Join-Path $sdk ('Lib/'+$sdkVersion+'/'+$_+'/x64')}) -join ';'
    $env:PATH=(Join-Path $tools 'bin/Hostx64/x64')+';'+(Join-Path $sdk ('bin/'+$sdkVersion+'/x64'))+';'+$previousPath
    $compiler=Join-Path $tools 'bin/Hostx64/x64/cl.exe'
    $resource=Join-Path $objects 'app.res'
    # 两个产品使用同一组文档处理模块。原生 XML 验收也直接链接实际的编号和转换代码。
    $packageSources=@(
        'src/ultra_conversion.cpp','src/omml_adapter.cpp','src/conversion/package_xml.cpp','src/conversion/ultra_source.cpp'
        'src/numbering/field_index.cpp','src/numbering/heading_recognition.cpp','src/numbering/equation_numbering.cpp'
        'src/numbering/cross_reference.cpp','src/numbering/number_cleanup.cpp','src/numbering/number_package.cpp'
    )
    $core=$packageSources+@(
        'src/core/task_options.cpp','src/core/task_workspace.cpp','src/core/task_publisher.cpp'
        'src/core/task_controller.cpp','src/core/preference_recovery.cpp'
        'src/convert_docx.cpp','src/body_conversion.cpp','src/experimental_conversion.cpp'
        'src/conversion/body_scan.cpp','src/conversion/body_snapshot.cpp','src/conversion/body_recovery.cpp'
        'src/conversion/formula_cache.cpp','src/conversion/formula_executor.cpp','src/conversion/body_finalize.cpp'
        'src/numbering/numbering_checkpoint.cpp'
        'src/conversion/standard_conversion.cpp','src/conversion/reverse_conversion.cpp','src/conversion/report.cpp'
        'src/validation/document_validation.cpp','src/validation/equation_validation.cpp'
    )
    # 无界面引擎直接使用文档包执行独立编号，无需桌面端的 Word 菜单操作。
    $wordTools=$core+@('src/numbering/instant_task.cpp')
    # 界面、批次和文件管理仅用于桌面程序。消息解析供原生进度测试复用。
    $worker=@('src/worker_client.cpp','src/gui/worker_state.cpp','src/gui/worker_progress.cpp','src/gui/worker_messages.cpp','src/gui/log_view.cpp')
    $desktop=@(
        'src/gui.cpp','src/gui/about.cpp','src/gui/language.cpp','src/gui/main_window.cpp','src/gui/settings.cpp','src/gui/advanced_settings.cpp'
        'src/gui/drawing.cpp','src/gui/icons.cpp','src/gui/queue_view.cpp','src/gui/batch_runner.cpp'
        'src/core/batch_controller.cpp','src/core/document_session.cpp','src/core/result_publisher.cpp'
    )
    $programs=@(
        @{Target='Prototype';Source=@('src/ultra_equation_worker.cpp')+$packageSources;Name='ultra-equation-worker';Info='ultra-build-info.json'},
        @{Target='Native';Source=@('tests/native/native_api_probe.cpp','src/omml_adapter.cpp');Name='native-api-probe';Info='build-info.json'},
        @{Target='Native';Source=@('tests/native/test_worker_client.cpp')+$worker;Name='worker-client-tests';Info='worker-test-build-info.json'},
        @{Target='Scan';Source=@('src/scan_docx.cpp');Name='docx-math-scan';Info='scan-build-info.json'},
        @{Target='Convert';Source=$wordTools;Name='docx-math-convert';Info='convert-build-info.json'},
        @{Target='Agent';Source=@('src/agent_main.cpp','src/agent_requests.cpp')+$core;Name='DocxMathTypeEngine';Info='agent-build-info.json'},
        @{Target='Gui';Source=$desktop+$worker+$wordTools;Name='DocxMathTypeBatch';Info='gui-build-info.json'}
    )
    # 发布只编译两个交付目标，共用一次工具链初始化。
    $targets = if ($Target -eq 'Release') { @('Gui', 'Agent') } else { @($Target) }
    foreach ($program in $programs) {
        if ($Target -ne 'All' -and $program.Target -notin $targets) { continue }
        $isProduct = $program.Target -in @('Gui', 'Agent')
        if ($isProduct) { $inputHash = Get-BuildInputHash $program.Target $program.Source }
        $exe=Join-Path $bin ($program.Name+'.exe')
        $extra=@();$links=@();$sources=@($program.Source|ForEach-Object {Join-Path $projectRoot $_})
        if($program.Target -in @('Prototype','Convert')){$links=@('gdi32.lib')}
        if($program.Target -eq 'Agent'){
            # 专用控制台只嵌入版本信息。JSON 使用系统 Windows.Data.Json，无需额外运行库。
            $agentResource=Join-Path $objects 'agent.res'
            & (Join-Path $sdk ('bin/'+$sdkVersion+'/x64/rc.exe')) /nologo /c65001 /d DOCX_MATH_AGENT /fo $agentResource (Join-Path $projectRoot 'assets/app.rc')
            if($LASTEXITCODE -ne 0){throw 'Agent 资源编译失败。'}
            $versions = Get-ReleaseVersions
            $extra=@('/DDOCX_MATH_AGENT',('/DDMTB_SKILL_VERSION='+$versions.SkillVersion),'/Gy','/Gw','/GL')
            $sources+=$agentResource
            $links=@('/SUBSYSTEM:CONSOLE','/LTCG','/OPT:REF,ICF','gdi32.lib','runtimeobject.lib')
        }
        if($program.Target -eq 'Prototype'){$extra+='/DDOCX_MATH_XML_TESTS'}
        if($program.Target -eq 'Gui'){
            & (Join-Path $sdk ('bin/'+$sdkVersion+'/x64/rc.exe')) /nologo /c65001 /i (Join-Path $projectRoot 'assets') /fo $resource (Join-Path $projectRoot 'assets/app.rc')
            if($LASTEXITCODE -ne 0){throw '图标资源编译失败。'}
            # 与命令行引擎共用按体积优化的链接方式，合并重复代码并剔除未使用的函数和常量。
            $extra=@('/DDOCX_MATH_GUI','/Gy','/Gw','/GL');$sources+=$resource
            $links=@('/SUBSYSTEM:WINDOWS','/LTCG','/OPT:REF,ICF','/MANIFEST:EMBED','comctl32.lib','comdlg32.lib','shell32.lib','shlwapi.lib','gdi32.lib','gdiplus.lib','d2d1.lib','dwrite.lib','advapi32.lib','uxtheme.lib','uuid.lib')
        }
        & $compiler /nologo /MP4 /EHsc /std:c++17 /utf-8 /MT /W4 /WX /O1 /DUNICODE /D_UNICODE /I (Join-Path $projectRoot 'src') /I (Join-Path $projectRoot 'tests/native') @extra ('/Fe'+$exe) ('/Fo'+$objects+'\') @sources /link ole32.lib oleaut32.lib user32.lib advapi32.lib xmllite.lib crypt32.lib @links
        if($LASTEXITCODE -ne 0){throw ('编译失败：'+$program.Name)}
        if($program.Target -eq 'Gui'){
            # 单文件分发必须自带控件依赖清单，不能依赖开发目录中的旁挂文件。
            $manifest=Join-Path $objects 'gui.manifest'
            & (Join-Path $sdk ('bin/'+$sdkVersion+'/x64/mt.exe')) /nologo ('-inputresource:'+$exe+';#1') ('-out:'+$manifest)
            if($LASTEXITCODE -ne 0){throw 'GUI 成品缺少嵌入清单。'}
            [xml]$manifestXml=Get-Content -LiteralPath $manifest -Raw
            if(-not $manifestXml.SelectSingleNode("//*[local-name()='assemblyIdentity' and @name='Microsoft.Windows.Common-Controls' and @version='6.0.0.0']")){throw 'GUI 清单缺少 Common-Controls 6 依赖。'}
        }
        $imports=& (Join-Path $tools 'bin/Hostx64/x64/dumpbin.exe') /nologo /dependents $exe
        if($LASTEXITCODE -ne 0){throw 'PE 依赖读取失败。'}
        $dlls=@([regex]::Matches(($imports -join "`n"),'(?im)^\s+([a-z0-9_.-]+\.dll)\s*$')|ForEach-Object {$_.Groups[1].Value})
        if(-not $dlls -or ($dlls|Where-Object {$_ -match '^(mscoree|coreclr|clr|vcruntime.*|msvcp.*|concrt.*|ucrtbase|api-ms-win-crt.*)\.dll$'})){throw '成品包含额外运行库依赖。'}
        $peBytes=[IO.File]::ReadAllBytes($exe);$pe=[BitConverter]::ToInt32($peBytes,0x3c);$optional=$pe+24;$clr=$optional+112+14*8
        if([BitConverter]::ToUInt16($peBytes,$pe+4) -ne 0x8664 -or [BitConverter]::ToUInt16($peBytes,$optional) -ne 0x20b -or [BitConverter]::ToUInt32($peBytes,$clr) -ne 0 -or [BitConverter]::ToUInt32($peBytes,$clr+4) -ne 0){throw '成品必须为原生 x64 PE。'}
        $buildInfo=[ordered]@{Executable=('build/bin/'+$program.Name+'.exe');ExecutableSHA256=(Get-FileHash -LiteralPath $exe).Hash;ExeBytes=$peBytes.Length;Machine='x64';ImportedDlls=$dlls;ClrDirectory=0}
        if($program.Target -eq 'Gui'){$buildInfo.EmbeddedGuiManifest=$true}
        if ($isProduct) {
            if ($inputHash -ne (Get-BuildInputHash $program.Target $program.Source)) {
                throw '编译期间源文件已变化，请重新构建。'
            }
            $buildInfo.SourceFiles = $program.Source
            $buildInfo.BuildInputSHA256 = $inputHash
        }
        $buildInfo|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $bin $program.Info) -Encoding utf8
        if($program.Target -eq 'Agent'){
            # 桌面版与 Skill 分别构建，GUI 构建不得覆盖专用引擎。
            $skillBin=Join-Path $projectRoot 'skills/docx-latex-to-mathtype/bin'
            New-Item -ItemType Directory -Path $skillBin -Force|Out-Null
            Copy-Item -LiteralPath $exe -Destination (Join-Path $skillBin 'DocxMathTypeEngine.exe') -Force
        }
        Write-Output ('BUILD_PASSED: build/bin/'+$program.Name+'.exe')
    }
}finally{
    $env:INCLUDE,$env:LIB,$env:PATH=$previousInclude,$previousLib,$previousPath
    # 仅删除本轮创建的编译临时目录，先核对其绝对路径边界。
    $resolved=[IO.Path]::GetFullPath($objects);$allowedRoot=[IO.Path]::GetFullPath($objectRoot)
    if(-not $resolved.StartsWith($allowedRoot+[IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase)){throw '编译临时目录越界。'}
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
