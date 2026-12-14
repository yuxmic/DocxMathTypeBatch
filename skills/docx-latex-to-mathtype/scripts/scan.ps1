#requires -Version 5.1
# 只读扫描正文公式。完整清单留在本机，标准输出只返回统计和路径。
param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [string]$TaskDirectory,
    [ValidateRange(5,3600)][int]$TimeoutSeconds=120
)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot 'common.ps1')
$exitCode=1
try{
    $request=@{action='scan';input=[IO.Path]::GetFullPath($InputPath);timeout=$TimeoutSeconds}
    if($TaskDirectory){$request.task_dir=[IO.Path]::GetFullPath($TaskDirectory)}
    Invoke-ConverterRequest $request ([ref]$exitCode)
}catch{Write-ConverterFailure $_}
exit $exitCode
