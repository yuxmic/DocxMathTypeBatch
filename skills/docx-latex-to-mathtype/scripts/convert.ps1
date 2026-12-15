#requires -Version 5.1
# 将旧版调用参数映射到专用引擎的 JSON 请求。
param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [ValidateSet('ToMathType','ToLatex')][string]$Direction='ToMathType',
    [ValidateSet('all','inline','display')][string]$Scope='all',
    [Nullable[double]]$FontSize,
    [switch]$RightNumbers,
    [ValidateSet('smart','rebuild')][string]$NumberingMode,
    [string]$NumberFormat='(#E1)',
    [ValidateRange(1,999999)][int]$NumberStart=1,
    [ValidateRange(1,999999)][int]$NumberChapter=1,
    [ValidateRange(1,999999)][int]$NumberSection=1,
    [switch]$CustomNumber,
    [string]$InlineSpacing='follow',
    [string]$DisplaySpacing='follow',
    [ValidateSet('bracket','dollar')][string]$DisplayDelimiter='bracket',
    [switch]$Tables,[switch]$Textboxes,[switch]$Headers,[switch]$Notes,
    [switch]$SkipOmml,
    [switch]$FastConversion,
    [string]$TaskDirectory,
    [ValidateRange(5,3600)][int]$TimeoutSeconds=120,
    [switch]$UltraConversion,
    [string]$ScanReportPath,
    [int[]]$TargetId,
    [switch]$KeepRightNumbers
)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot 'common.ps1')
$exitCode=1
try{
    if(($FastConversion -and $UltraConversion) -or ($RightNumbers -and $NumberingMode)){
        Throw-ConverterError 'INVALID_OPTIONS' '请选择一种转换方式和一种编号方式。'
    }
    # 显式指定但不会传给引擎的选项要及时告知调用者。
    if($Direction -ne 'ToLatex' -and $PSBoundParameters.ContainsKey('DisplayDelimiter')){
        Throw-ConverterError 'INVALID_OPTIONS' '行外定界符只适用于反向导出。'
    }
    $manualValues=$NumberStart -ne 1 -or $NumberChapter -ne 1 -or $NumberSection -ne 1 -or $CustomNumber
    if(!$RightNumbers -and !$NumberingMode -and ($manualValues -or $PSBoundParameters.ContainsKey('NumberFormat'))){
        Throw-ConverterError 'INVALID_OPTIONS' '使用编号设置时请指定 -RightNumbers 或 -NumberingMode。'
    }
    $request=@{
        action=$(if($Direction -eq 'ToLatex'){'reverse'}else{'convert'})
        input=[IO.Path]::GetFullPath($InputPath)
        output=[IO.Path]::GetFullPath($OutputPath)
        mode=$(if($UltraConversion){'ultra'}elseif($FastConversion){'fast'}else{'standard'})
        scope=$Scope.ToLowerInvariant()
        timeout=$TimeoutSeconds
    }
    if($TaskDirectory){$request.task_dir=[IO.Path]::GetFullPath($TaskDirectory)}
    if($null -ne $FontSize){$request.font_size=$FontSize}
    if($request.action -eq 'reverse'){$request.delimiter=$DisplayDelimiter.ToLowerInvariant()}
    if($KeepRightNumbers){$request.keep_numbers=$true}
    if($SkipOmml){$request.skip_omml=$true}
    if($InlineSpacing -ne 'follow'){$request.inline_spacing=$InlineSpacing}
    if($DisplaySpacing -ne 'follow'){$request.display_spacing=$DisplaySpacing}
    if($NumberingMode){
        if($manualValues){
            Throw-ConverterError 'INVALID_OPTIONS' '智能分章和重建编号从文档读取起点。'
        }
        $request.numbering=@{mode=$NumberingMode.ToLowerInvariant()}
        if($PSBoundParameters.ContainsKey('NumberFormat')){$request.numbering.format=$NumberFormat}
    }elseif($RightNumbers){
        $request.numbering=@{mode='manual';format=$NumberFormat;start=$NumberStart;chapter=$NumberChapter;section=$NumberSection;custom=[bool]$CustomNumber}
    }
    $regions=@(if($Tables){'tables'};if($Textboxes){'textboxes'};if($Headers){'headers'};if($Notes){'notes'})
    if($regions.Count){$request.regions=$regions}
    if($ScanReportPath){$request.scan_report=[IO.Path]::GetFullPath($ScanReportPath)}
    if($PSBoundParameters.ContainsKey('TargetId')){$request.ids=@($TargetId)}
    Invoke-ConverterRequest $request ([ref]$exitCode)
}catch{Write-ConverterFailure $_}
exit $exitCode
