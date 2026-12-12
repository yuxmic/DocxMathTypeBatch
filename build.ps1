#requires -Version 7.0
# 原生 C++ 构建：工具链来自系统安装，源码与生成物全部位于当前项目。
param([ValidateSet('All','Native','Scan','Convert','Gui','Prototype')][string]$Target='All')
$ErrorActionPreference='Stop'
$projectRoot=$PSScriptRoot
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
    $env:INCLUDE=@((Join-Path $tools 'include'))+@('ucrt','shared','um','winrt'|ForEach-Object {Join-Path $sdk ('Include/'+$sdkVersion+'/'+$_)}) -join ';'
    $env:LIB=@((Join-Path $tools 'lib/x64'))+@('ucrt','um'|ForEach-Object {Join-Path $sdk ('Lib/'+$sdkVersion+'/'+$_+'/x64')}) -join ';'
    $env:PATH=(Join-Path $tools 'bin/Hostx64/x64')+';'+(Join-Path $sdk ('bin/'+$sdkVersion+'/x64'))+';'+$previousPath
    $compiler=Join-Path $tools 'bin/Hostx64/x64/cl.exe'
    $resource=Join-Path $objects 'app.res'
    if($Target -in @('All','Gui')){
        & (Join-Path $sdk ('bin/'+$sdkVersion+'/x64/rc.exe')) /nologo /c65001 /i (Join-Path $projectRoot 'assets') /fo $resource (Join-Path $projectRoot 'assets/app.rc')
        if($LASTEXITCODE -ne 0){throw '图标资源编译失败。'}
    }
    $programs=@(
        @{Target='Prototype';Source=@('src/ultra_equation_worker.cpp','src/ultra_conversion.cpp','src/omml_adapter.cpp');Name='ultra-equation-worker';Info='ultra-build-info.json'},
        @{Target='Native';Source=@('tests/native/native_api_probe.cpp','src/omml_adapter.cpp');Name='native-api-probe';Info='build-info.json'},
        @{Target='Native';Source=@('tests/native/test_worker_client.cpp','src/worker_client.cpp');Name='worker-client-tests';Info='worker-test-build-info.json'},
        @{Target='Scan';Source=@('src/scan_docx.cpp');Name='docx-math-scan';Info='scan-build-info.json'},
        @{Target='Convert';Source=@('src/convert_docx.cpp','src/body_conversion.cpp','src/experimental_conversion.cpp','src/ultra_conversion.cpp','src/omml_adapter.cpp');Name='docx-math-convert';Info='convert-build-info.json'},
        @{Target='Gui';Source=@('src/gui.cpp','src/worker_client.cpp','src/convert_docx.cpp','src/body_conversion.cpp','src/experimental_conversion.cpp','src/ultra_conversion.cpp','src/omml_adapter.cpp');Name='DocxMathTypeBatch';Info='gui-build-info.json'}
    )
    foreach($program in ($programs|Where-Object {$Target -eq 'All' -or $_.Target -eq $Target})){
        $exe=Join-Path $bin ($program.Name+'.exe')
        $extra=@();$links=@();$sources=@($program.Source|ForEach-Object {Join-Path $projectRoot $_})
        if($program.Target -in @('Prototype','Convert')){$links=@('gdi32.lib')}
        if($program.Target -eq 'Prototype'){$extra+='/DDOCX_MATH_XML_TESTS'}
        if($program.Target -eq 'Gui'){
            $extra=@('/DDOCX_MATH_GUI');$sources+=$resource
            $links=@('/SUBSYSTEM:WINDOWS','/MANIFEST:EMBED','comctl32.lib','comdlg32.lib','shell32.lib','gdi32.lib','gdiplus.lib','d2d1.lib','dwrite.lib','advapi32.lib','uxtheme.lib','uuid.lib')
        }
        & $compiler /nologo /EHsc /std:c++17 /utf-8 /MT /W4 /WX /O1 /DUNICODE /D_UNICODE /I (Join-Path $projectRoot 'src') /I (Join-Path $projectRoot 'tests/native') @extra ('/Fe'+$exe) ('/Fo'+$objects+'\') @sources /link ole32.lib oleaut32.lib user32.lib advapi32.lib xmllite.lib crypt32.lib @links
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
        $buildInfo|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $bin $program.Info) -Encoding utf8
        if($program.Target -eq 'Gui'){
            # Skill 的运行程序是构建产物，放在忽略目录中；源码清单不提交二进制。
            $skillBin=Join-Path $projectRoot 'skills/docx-latex-to-mathtype/bin'
            New-Item -ItemType Directory -Path $skillBin -Force|Out-Null
            Copy-Item -LiteralPath $exe -Destination (Join-Path $skillBin 'DocxMathTypeBatch.exe') -Force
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
