#requires -Version 7.2
# 用两个章节和真实的 Word、MathType 对象验证转换、编号及正文交叉引用。
param([switch]$SkipBuild)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
if(-not $SkipBuild){& (Join-Path $root 'build.ps1') -Target Agent}
$exe=Join-Path $root 'skills\docx-latex-to-mathtype\bin\DocxMathTypeEngine.exe'
$dir=Join-Path $PSScriptRoot ('output\agent-numbering-'+[guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $dir)

function Invoke-NumberTest($request){
    $events=$request | ConvertTo-Json -Depth 6 -Compress | & $exe --request -
    if($LASTEXITCODE){throw ($events -join [Environment]::NewLine)}
    $events | ForEach-Object {$_ | ConvertFrom-Json} | Where-Object Event -ne 'STARTED'
}

# 检查行内公式不加号，独立的 LaTeX 和 Word 公式按标题分章。
$doc=Join-Path $dir '论文 原件.docx'
$xml=@'
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:o="urn:schemas-microsoft-com:office:office">
<w:body>
<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>第一章 模型</w:t></w:r></w:p>
<w:p><w:r><w:t>电压 $U_i$ 与电流。</w:t></w:r></w:p>
<w:p><w:r><w:t>\[a^2+b^2\]</w:t></w:r></w:p>
<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>1.1 参数</w:t></w:r></w:p>
<w:p><m:oMath><m:r><m:t>y=2</m:t></m:r></m:oMath></w:p>
<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>第二章 结果</w:t></w:r></w:p>
<w:p><w:r><w:t>$$z=3$$</w:t><w:tab/><w:t>(2.1)</w:t></w:r></w:p>
<w:p><w:r><w:t>见式</w:t></w:r><w:r><w:t>(2.1)</w:t></w:r><w:r><w:t>。图(2.1)不改。</w:t></w:r></w:p>
<w:p><w:r><w:t>export PATH=$JAVA_HOME/bin:$PATH</w:t></w:r></w:p>
<w:p><w:r><w:t>保留普通文字。</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr></w:body></w:document>
'@
$files=@{
    '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Target="word/document.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/></Relationships>'
    'word/document.xml'=$xml
}
$zip=[IO.Compression.ZipFile]::Open($doc,'Create')
try{foreach($key in $files.Keys){
    $writer=[IO.StreamWriter]::new($zip.CreateEntry($key).Open())
    $writer.Write($files[$key]);$writer.Dispose()
}}finally{$zip.Dispose()}
$hash=(Get-FileHash -LiteralPath $doc).Hash
# 关闭编号后应继续检查实际行距冲突，在启动工作进程前给出具体字段。
$conflict=@{action='convert';input=$doc;output=(Join-Path $dir '不应生成.docx');task_dir=(Join-Path $dir 'invalid-scope')
            scope='inline';numbering=@{enabled=$false};display_spacing='exact:24'}
$rejection=@($conflict | ConvertTo-Json -Depth 4 -Compress | & $exe --request - | ForEach-Object {$_ | ConvertFrom-Json})
if($rejection.Count -ne 1 -or $rejection[0].Event -ne 'FINISHED' -or $rejection[0].ErrorCode -ne 'INVALID_OPTIONS' -or
   $rejection[0].Reason -notmatch 'display_spacing' -or (Test-Path -LiteralPath $conflict.output)){
    throw '已关闭的编号掩盖了行距冲突，或错误请求进入了转换流程。'
}
$job=@{action='convert';input=$doc;output=(Join-Path $dir '已编号.docx');numbering=@{mode='smart';link_text_references=$true};task_dir=(Join-Path $dir 'standard')}
$converted=Invoke-NumberTest $job
$details=Get-Content -LiteralPath $converted.ReportPath -Raw | ConvertFrom-Json
if($converted.Status -ne 'COMPLETE' -or $converted.Succeeded -ne 4 -or $converted.Numbering.RecognizedHeadings -ne 2 -or
   ($details.Numbering.Items.After -join ',') -ne '(1-1),(1-2),(2-1)'){throw '智能分章、行内公式或混合转换有误'}
if((Get-FileHash -LiteralPath $doc).Hash -ne $hash){throw '原文有变化'}

# 从已有真实对象构造错号、漏号、可更新引用和仍需转换的独立 LaTeX。
$bad=Join-Path $dir '待修复.docx'
$zip=[IO.Compression.ZipFile]::OpenRead((Join-Path $dir '已编号.docx'))
try{
    $entry=$zip.GetEntry('word/document.xml')
    $reader=[IO.StreamReader]::new($entry.Open())
    [xml]$xml=$reader.ReadToEnd()
    $reader.Dispose()
    $ns=[System.Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace('w','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $numbers=$xml.SelectNodes('//w:instrText[contains(.,"MTPlaceRef")]',$ns)
    if($numbers.Count -ne 3){throw '应有三个独立编号'}
    # 编号随右编号样式变更，手打公式引用转为 REF，图号和命令行保持原文。
    $linked=$xml.SelectSingleNode('//w:fldSimple[contains(@w:instr,"REF MTEquationRef")]',$ns)
    if($linked.InnerText -ne '(2-1)' -or $converted.Numbering.TextReferencesLinked -ne 1 -or
       !$xml.DocumentElement.InnerText.Contains('图(2.1)不改') -or !$xml.DocumentElement.InnerText.Contains('export PATH=$JAVA_HOME/bin:$PATH')){
        throw '手打引用、图号或路径变量未正确处理'
    }
    $first=$numbers[0].ParentNode.ParentNode
    $boundary=$numbers[0].ParentNode.PreviousSibling.PreviousSibling
    while($boundary){$run=$boundary;$boundary=$boundary.NextSibling;[void]$first.RemoveChild($run)}
    $marker=$numbers[1].ParentNode.PreviousSibling
    $second=$marker.ParentNode
    $slot=$second.SelectSingleNode('./w:fldSimple[contains(@w:instr,"MTEqn")]//w:instrText',$ns)
    $slot.InnerText='9'
    $book=$xml.CreateDocumentFragment()
    $book.InnerXml='<w:bookmarkStart xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:id="21" w:name="eqSecond"/>'
    [void]$second.InsertBefore($book,$marker)
    $book=$xml.CreateDocumentFragment()
    $book.InnerXml='<w:bookmarkEnd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:id="21"/>'
    [void]$second.AppendChild($book)
    $add=$xml.CreateDocumentFragment()
    $add.InnerXml='<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>\[w=1\]</w:t></w:r></w:p>'
    [void]$second.ParentNode.InsertAfter($add,$second)
    $reference=$xml.CreateDocumentFragment()
    $reference.InnerXml='<w:fldSimple xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:instr=" REF eqSecond \h "><w:r><w:t>(1-9)</w:t></w:r></w:fldSimple>'
    [void]$xml.SelectSingleNode('/w:document/w:body/w:p[last()]',$ns).AppendChild($reference)
    $new=[IO.Compression.ZipFile]::Open($bad,'Create')
    try{
        foreach($part in $zip.Entries){
            $dst=$new.CreateEntry($part.FullName).Open()
            try{
                if($part.FullName -eq 'word/document.xml'){$xml.Save($dst)}
                else{$src=$part.Open();try{$src.CopyTo($dst)}finally{$src.Dispose()}}
            }finally{$dst.Dispose()}
        }
    }finally{$new.Dispose()}
}finally{$zip.Dispose()}

# 核对同一份输入在只读审查与实际重建时的统计及结果。
$fixed=Join-Path $dir '仅编号.docx'
$jobs=@(
    @{action='audit';input=$bad;task_dir=(Join-Path $dir 'audit')},
    @{action='number';input=$bad;output=$fixed;task_dir=(Join-Path $dir 'number')},
    @{action='query';report=(Join-Path $dir 'audit\result.json');list='numbers';problems_only=$true}
)
$hash=(Get-FileHash -LiteralPath $bad).Hash
$results=@(Invoke-NumberTest @{action='batch';jobs=$jobs})
if($results[-1].Status -ne 'COMPLETE' -or $results[2].Matched -ne 2 -or !$results[0].ReadOnly -or $results[0].Output){
    throw '编号预演、问题筛选或批量状态有误'
}
foreach($item in $results[0,1]){
    $n=$item.Numbering
    if($item.WordStarted -or $n.Checked -ne 3 -or $n.Missing -ne 1 -or $n.Renumbered -ne 1 -or $n.References -ne 1){
        throw '独立编号检查或重排不符合预期'
    }
}
if($hash -ne (Get-FileHash -LiteralPath $bad).Hash){throw '输入已被修改'}
function Read-NumberedDocument([string]$file){
    $archive=[IO.Compression.ZipFile]::OpenRead($file)
    try{
        $assets=foreach($asset in $archive.Entries|Where-Object FullName -like 'word/embeddings/*'|Sort-Object FullName){
            $stream=$asset.Open()
            try{[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream))}finally{$stream.Dispose()}
        }
        $reader=[IO.StreamReader]::new($archive.GetEntry('word/document.xml').Open())
        [xml]$doc=$reader.ReadToEnd()
        $reader.Dispose()
        return @{Assets=@($assets);Doc=$doc}
    }finally{$archive.Dispose()}
}
$a=Read-NumberedDocument $bad
$b=Read-NumberedDocument $fixed
if($a.Assets.Count -ne 4 -or (Compare-Object $a.Assets $b.Assets)){throw '对象数据不符'}
$ref=$b.Doc.SelectSingleNode('//*[local-name()="fldSimple" and contains(@*[local-name()="instr"],"REF eqSecond")]')
if($ref.InnerText -ne '(1-2)' -or -not $b.Doc.DocumentElement.InnerText.Contains('\[w=1\]')){throw '引用或原文本有误'}

# 在已有交叉引用的文档上进行“全部转换并按章编号”。
$out=Join-Path $dir '转换加编号.docx'
$job=@{action='convert';input=$bad;output=$out;numbering=@{mode='smart'};task_dir=(Join-Path $dir 'combo')}
$end=Invoke-NumberTest $job
$c=Read-NumberedDocument $out
$updated=$c.Doc.SelectNodes('//*[local-name()="instrText" and contains(.,"REF eqSecond")]/../.. | //*[local-name()="fldSimple" and contains(@*[local-name()="instr"],"REF eqSecond")]')
if($end.Status -ne 'COMPLETE' -or $end.Succeeded -ne 1 -or $end.Numbering.Checked -ne 4 -or $end.Numbering.References -ne 1 -or
   $updated.Count -ne 1 -or !$updated[0].InnerText.Contains('(1-2)') -or $c.Assets.Count -ne 5){throw '混合文档转换、编号或引用更新有误'}
if((Get-FileHash -LiteralPath $bad).Hash -ne $hash){throw '混合文档原件有变化'}
Write-Host '通过智能分章、独立编号和交叉引用检查。'
