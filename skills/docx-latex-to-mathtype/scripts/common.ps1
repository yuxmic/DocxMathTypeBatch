# 连接与转换共用的协议检查；只使用 Windows 自带的 PowerShell/.NET。
function Throw-ConverterError([string]$Code,[string]$Message) {
    $failure=[InvalidOperationException]::new($Message)
    $failure.Data['Code']=$Code
    throw $failure
}

function Write-ConverterJson($Value) {
    $Value['SkillVersion']='0.3.1'
    $Value|ConvertTo-Json -Depth 8 -Compress|Write-Output
}

function Write-ConverterFailure($Record) {
    $code=$Record.Exception.Data['Code']
    if(-not $code){$code='CALL_FAILED'}
    Write-ConverterJson ([ordered]@{SchemaVersion=1;Event='FINISHED';Status='FAILED';VerificationMode='NOT_COMPLETED';ErrorCode=$code;Reason=$code;Stage='WRAPPER';Message=$Record.Exception.Message})
}

function Get-ConverterPath([string]$ExePath) {
    # 直接使用随 Skill 分发的程序，不读取注册表或搜索外部安装位置。
    $bundled=-not $ExePath
    if($bundled){$ExePath=Join-Path $PSScriptRoot '../bin/DocxMathTypeEngine.exe'}
    $path=[IO.Path]::GetFullPath($ExePath)
    if(-not [IO.File]::Exists($path)){Throw-ConverterError 'EXECUTABLE_NOT_FOUND' '程序文件缺失。请重新解压包含 bin/DocxMathTypeEngine.exe 的完整 Skill 包。'}
    # 确认随包文件的原始组件名，避免把桌面版误当作专用引擎。
    $identity=[Diagnostics.FileVersionInfo]::GetVersionInfo($path)
    if($identity.ProductName -ne 'DocxMathTypeBatch' -or ($bundled -and $identity.OriginalFilename -ne 'DocxMathTypeEngine.exe')){Throw-ConverterError 'UNSUPPORTED_EXECUTABLE' '包内程序身份不符，请重新解压完整 Skill 包。'}
    return $path
}

function Get-ConverterConnection([string]$ExePath) {
    $path=Get-ConverterPath $ExePath
    $start=[Diagnostics.ProcessStartInfo]::new();$start.FileName=$path;$start.Arguments='--describe --json'
    $start.UseShellExecute=$false;$start.CreateNoWindow=$true;$start.RedirectStandardOutput=$true;$start.RedirectStandardError=$true
    $start.StandardOutputEncoding=[Text.UTF8Encoding]::new($false);$start.StandardErrorEncoding=[Text.UTF8Encoding]::new($false)
    $process=[Diagnostics.Process]::new();$process.StartInfo=$start
    try{
        [void]$process.Start();$stdout=$process.StandardOutput.ReadToEndAsync();$stderr=$process.StandardError.ReadToEndAsync()
        if(-not $process.WaitForExit(5000)){$process.Kill();$process.WaitForExit();Throw-ConverterError 'QUERY_TIMEOUT' '程序能力查询超时，未开始转换。'}
        $json=$stdout.GetAwaiter().GetResult();$null=$stderr.GetAwaiter().GetResult()
        if($process.ExitCode -ne 0){Throw-ConverterError 'QUERY_FAILED' '包内程序未能返回调用能力，请更新完整 Skill 包后重试。'}
        try{$description=$json|ConvertFrom-Json}catch{Throw-ConverterError 'INVALID_DESCRIPTION' '程序未返回有效的 JSON 能力说明。'}
        if($description.Application -ne 'DocxMathTypeBatch' -or $description.Engine -ne 'DocxMathTypeEngine' -or $description.CliContractVersion -ne 1 -or $description.ReportSchemaVersion -ne 1){Throw-ConverterError 'INCOMPATIBLE_CONTRACT' 'EXE 与 Skill 的调用接口不兼容，请安装匹配版本。'}
        return [pscustomobject]@{Path=$path;Description=$description}
    }finally{$process.Dispose()}
}

# 兼容已有脚本调用。通过管道传入 UTF-8 JSON，转换、选择和错误处理由引擎统一完成。
function Invoke-ConverterRequest($Request,[ref]$ExitCode) {
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName=Get-ConverterPath
    $start.Arguments='--request -'
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardInput=$true
    $start.RedirectStandardOutput=$true
    $start.StandardOutputEncoding=[Text.UTF8Encoding]::new($false)
    $process=[Diagnostics.Process]::new()
    $process.StartInfo=$start
    $stop=$null
    try{
        $bytes=[Text.Encoding]::UTF8.GetBytes(($Request|ConvertTo-Json -Depth 6 -Compress))
        [void]$process.Start()
        $process.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $process.StandardInput.Close()
        while($null -ne ($line=$process.StandardOutput.ReadLine())){
            $event=$line|ConvertFrom-Json
            if($event.Event -eq 'STARTED'){$stop=$event.StopFile}
            Write-Output $line
        }
        $process.WaitForExit()
        # 沿用旧 PowerShell 入口的参数错误退出码，原生接口的具体原因在 JSON 中。
        $ExitCode.Value=if($process.ExitCode -eq 2){1}else{$process.ExitCode}
    }finally{
        if($stop -and -not $process.HasExited){
            [IO.File]::WriteAllText($stop,'stop')
            [void]$process.WaitForExit(30000)
        }
        $process.Dispose()
    }
}
