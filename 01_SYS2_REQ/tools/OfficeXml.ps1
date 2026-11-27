$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$enc=New-Object Text.UTF8Encoding($false,$true)
# 读取过程中的提示（不中断处理，写入快照与概览，供 AI 和评审人参考）
$Sys2Warnings=New-Object 'System.Collections.Generic.List[string]'
function Warn($msg){if(!$Sys2Warnings.Contains($msg)){$Sys2Warnings.Add($msg)}}
function JsonText($obj){ConvertTo-Json -InputObject $obj -Depth 24}
function LoadJson($p){ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($p,$enc))}
function PutText($p,$s){[IO.File]::WriteAllText($p,$s,$enc)}
function HashText($s){$sha=[Security.Cryptography.SHA256]::Create();try{([BitConverter]::ToString($sha.ComputeHash($enc.GetBytes($s)))).Replace('-','').ToLowerInvariant()}finally{$sha.Dispose()}}
# 以共享方式只读打开：文件正被 Excel／Word 打开时也能读取，且不加锁、不修改
function OpenShared($path){[IO.File]::Open($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))}
function OpenZip($path){New-Object IO.Compression.ZipArchive((OpenShared $path),[IO.Compression.ZipArchiveMode]::Read,$false)}
function FileHash($path){
    $fs=OpenShared $path
    try{$sha=[Security.Cryptography.SHA256]::Create();try{([BitConverter]::ToString($sha.ComputeHash($fs))).Replace('-','')}finally{$sha.Dispose()}}finally{$fs.Dispose()}
}
function ReadPart($zip,$name,[switch]$Optional){
    $entry=$zip.GetEntry($name);if(!$entry){if($Optional){return $null};throw "缺少 Office 部件：$name"}
    $xml=New-Object Xml.XmlDocument;$xml.XmlResolver=$null
    $opt=New-Object Xml.XmlReaderSettings;$opt.DtdProcessing='Prohibit';$opt.XmlResolver=$null
    $stream=$entry.Open();$reader=[Xml.XmlReader]::Create($stream,$opt)
    try{$xml.Load($reader)}finally{$reader.Dispose();$stream.Dispose()};return ,$xml
}
function ColumnName([int]$i){
    $s='';while($i -gt 0){$i--;$s=[char](65+$i%26)+$s;$i=[math]::Floor($i/26)};$s
}

# ---------- Excel 读取：公式取缓存值，图形与图表页给出提示后跳过 ----------
function ReadSheets($path,$only=''){
    $file=[IO.Path]::GetFileName($path)
    $z=OpenZip $path
    try{
        $wb=ReadPart $z 'xl/workbook.xml';$rels=ReadPart $z 'xl/_rels/workbook.xml.rels'
        $str=@();$ssx=ReadPart $z 'xl/sharedStrings.xml' -Optional
        if($ssx){$str=@(foreach($v in $ssx.DocumentElement.ChildNodes){($v.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")|ForEach-Object InnerText)-join ''})}
        $found=$false
        foreach($sh in $wb.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")){
            $name=$sh.GetAttribute('name');if($only -and $name -cne $only){continue};$found=$true
            $rid=$sh.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $rel=@($rels.DocumentElement.ChildNodes|Where-Object {$_.Id -ceq $rid})[0]
            if(!$rel -or $rel.Type -notlike '*/worksheet'){
                if($only){throw "$file 的「$name」不是普通工作表"}
                Warn "$file：「$name」是图表页或非普通工作表，未读取";continue
            }
            $part=([uri]::new([uri]'http://local/xl/workbook.xml',[string]$rel.Target)).AbsolutePath.TrimStart('/')
            $sheet=ReadPart $z $part
            if($sheet.SelectSingleNode("//*[local-name()='drawing' or local-name()='oleObjects']")){Warn "$file：工作表「$name」含图片、图形或嵌入对象，其中内容未读取"}
            foreach($row in $sheet.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")){
                $cells=[ordered]@{}
                foreach($cell in $row.SelectNodes("./*[local-name()='c']")){
                    $addr=$cell.GetAttribute('r');if($addr -notmatch '^([A-Z]+)[0-9]+$'){continue}
                    $col=$Matches[1];$type=$cell.GetAttribute('t')
                    $v=$cell.SelectSingleNode("./*[local-name()='v']");$txt=if($v){$v.InnerText}else{''}
                    $isFormula=[bool]$cell.SelectSingleNode("./*[local-name()='f']")
                    if($isFormula -and !$v){Warn "$file：工作表「$name」$addr 为公式但没有计算结果，已跳过";continue}
                    if($type -eq 's'){$txt=$str[[int]$txt]}
                    elseif($type -eq 'inlineStr'){$txt=($cell.SelectNodes(".//*[local-name()='t']")|ForEach-Object InnerText)-join ''}
                    elseif($type -eq 'b'){$txt=if($txt -eq '1'){'TRUE'}else{'FALSE'}}
                    elseif($type -eq 'e'){Warn "$file：工作表「$name」$addr 为错误值 $txt"}
                    if(![string]::IsNullOrWhiteSpace($txt)){$cells[$col]=[string]$txt}
                }
                if($cells.Count){[pscustomobject]@{sheet=$name;row=[int]$row.GetAttribute('r');cells=$cells}}
            }
        };if(!$found){throw "$file 中找不到工作表：$only"}
    }finally{$z.Dispose()}
}

# ---------- Word 读取：按接受修订后的内容；段落一段一条、表格一行一条；标注标题层级 ----------
function WordText($node){
    (@($node.SelectNodes(".//*[local-name()='t' or local-name()='tab' or local-name()='br' or local-name()='cr' or local-name()='noBreakHyphen']")|ForEach-Object {
        $x=$_
        switch($x.LocalName){'t'{$x.InnerText}'noBreakHyphen'{'-'}default{' '}}
    }) -join '') -replace '\s+',' '
}
function ReadWord($path,$fileKey,$display=''){
    if(!$display){$display=[IO.Path]::GetFileName($path)}
    $z=OpenZip $path
    try{
        $doc=ReadPart $z 'word/document.xml';$body=$doc.SelectSingleNode("//*[local-name()='body']")
        if(!$body){throw "$display 不是标准 Word 文档"}
        $styles=@{}
        $st=ReadPart $z 'word/styles.xml' -Optional
        if($st){foreach($s in $st.SelectNodes("//*[local-name()='style']")){
            $id=$s.GetAttribute('styleId','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
            $nm=$s.SelectSingleNode("./*[local-name()='name']");$ol=$s.SelectSingleNode(".//*[local-name()='outlineLvl']")
            $styles[$id]=@{name=if($nm){$nm.GetAttribute('val','http://schemas.openxmlformats.org/wordprocessingml/2006/main')}else{''};outline=if($ol){[int]$ol.GetAttribute('val','http://schemas.openxmlformats.org/wordprocessingml/2006/main')}else{-1}}
        }}
        $w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        $rev=@($body.SelectNodes(".//*[local-name()='ins' or local-name()='del' or local-name()='moveFrom' or local-name()='moveTo']"))
        if($rev.Count){
            foreach($x in @($body.SelectNodes(".//*[local-name()='del' or local-name()='moveFrom']"))){if($x.ParentNode){$null=$x.ParentNode.RemoveChild($x)}}
            Warn "$($display)：含未接受的修订，已按接受全部修订后的内容读取"
        }
        if($body.SelectSingleNode(".//*[local-name()='altChunk']")){Warn "$($display)：含嵌入的文档片段（altChunk），其中内容未读取"}
        $script:wSeq=0;$script:wPara=0;$script:wTbl=0;$script:wHead='';$script:wGraphic=0
        function Seg($text,$loc){
            $script:wSeq++
            [ordered]@{ref=('{0}-P{1:d4}' -f $fileKey,$script:wSeq);file=$display;locator=$loc;text=$text}
        }
        function HeadingLevel($p){
            $ps=$p.SelectSingleNode("./*[local-name()='pPr']/*[local-name()='pStyle']")
            $ol=$p.SelectSingleNode("./*[local-name()='pPr']/*[local-name()='outlineLvl']")
            if($ol){$v=[int]$ol.GetAttribute('val',$w);if($v -ge 0 -and $v -lt 9){return $v+1}}
            if($ps){
                $sid=$ps.GetAttribute('val',$w);$info=$styles[$sid]
                $name=if($info){$info.name}else{$sid}
                if($name -match '^(heading|标题)\s*([1-9])$'){return [int]$Matches[2]}
                if($info -and $info.outline -ge 0 -and $info.outline -lt 9){return $info.outline+1}
            }
            0
        }
        function Walk($parent){
            foreach($n in @($parent.ChildNodes)){
                switch($n.LocalName){
                    'p'{
                        $t=(WordText $n).Trim()
                        if($n.SelectSingleNode(".//*[local-name()='drawing' or local-name()='pict' or local-name()='object']")){$script:wGraphic++;$t=($t+' [此处有图形或嵌入对象，内容未读取]').Trim()}
                        if(!$t){continue}
                        $lv=HeadingLevel $n
                        if($lv){$script:wHead=$t;$script:wPara=0;Seg "〔标题 $lv〕$t" "标题「$(if($t.Length -gt 20){$t.Substring(0,20)+'…'}else{$t})」";continue}
                        $script:wPara++
                        $ctx=if($script:wHead){"「$(if($script:wHead.Length -gt 16){$script:wHead.Substring(0,16)+'…'}else{$script:wHead})」下"}else{''}
                        Seg $t "$($ctx)第 $($script:wPara) 段"
                    }
                    'tbl'{
                        $script:wTbl++;$r=0
                        foreach($tr in @($n.SelectNodes("./*[local-name()='tr']"))){
                            $r++
                            $cells=@(foreach($tc in @($tr.SelectNodes("./*[local-name()='tc']"))){(@($tc.SelectNodes(".//*[local-name()='p']")|ForEach-Object {(WordText $_).Trim()}|Where-Object {$_}) -join ' ')})
                            if($tr.SelectSingleNode(".//*[local-name()='drawing' or local-name()='pict' or local-name()='object']")){$script:wGraphic++;$cells+='[此处有图形或嵌入对象，内容未读取]'}
                            $t=(@($cells|Where-Object {$_}) -join ' | ').Trim()
                            if(!$t){continue}
                            Seg $t "表 $($script:wTbl) 第 $r 行"
                        }
                    }
                    'sdt'{$c=$n.SelectSingleNode("./*[local-name()='sdtContent']");if($c){Walk $c}}
                    'customXml'{Walk $n}
                    default{}
                }
            }
        }
        Walk $body
        if($script:wGraphic){Warn "$($display)：有 $($script:wGraphic) 处图形或嵌入对象未读取；若其中含需求信息，AI 会提 PR"}
    }finally{$z.Dispose()}
}

function EscapeXml($s){[Security.SecurityElement]::Escape([string]$s)}
function ZipText($zip,$p,$txt){$e=$zip.CreateEntry($p);$s=$e.Open();$w=[IO.StreamWriter]::new($s,$enc);try{$w.Write($txt)}finally{$w.Dispose()}}
function SheetXml($s){
    $headers=$s.headers;$widths=$s.widths;$rows=$s.rows;$keyBold=$s.keyBold
    $ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $xml=[Text.StringBuilder]::new();[void]$xml.Append("<worksheet xmlns=`"$ns`"><sheetViews><sheetView workbookViewId=`"0`"><pane ySplit=`"1`" topLeftCell=`"A2`" activePane=`"bottomLeft`" state=`"frozen`"/></sheetView></sheetViews><cols>")
    for($i=0;$i -lt $headers.Count;$i++){$n=$i+1;[void]$xml.Append("<col min=`"$n`" max=`"$n`" width=`"$($widths[$i])`" customWidth=`"1`"/>")}
    [void]$xml.Append('</cols><sheetData>');$j=0
    $all=New-Object 'System.Collections.Generic.List[object]';$all.Add($headers);foreach($r in $rows){$all.Add($r)}
    foreach($row in $all){
        $j++;[void]$xml.Append("<row r=`"$j`">")
        for($i=0;$i -lt $headers.Count;$i++){
            $style=if($j -eq 1){1}elseif($keyBold -and $i -eq 0){3}else{2}
            $v=[string]$row[$i];if($v.Length -gt 32767){throw "Excel 单元格超限：行 $j 列 $($i+1)"}
            $a=(ColumnName ($i+1))+$j;[void]$xml.Append("<c r=`"$a`" s=`"$style`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$(EscapeXml $v)</t></is></c>")
        };[void]$xml.Append('</row>')
    };[void]$xml.Append('</sheetData>')
    if(!$keyBold){[void]$xml.Append("<autoFilter ref=`"A1:$(ColumnName $headers.Count)$j`"/>")}
    # 高亮：@{col=列序号;values=@{'低'=0;'中'=1}}，值为 dxf 序号（0 红、1 黄）
    $p=1
    foreach($h in @($s.highlight)){
        if(!$h){continue};$c=ColumnName $h.col
        [void]$xml.Append("<conditionalFormatting sqref=`"${c}2:${c}5000`">")
        foreach($k in $h.values.Keys){[void]$xml.Append("<cfRule type=`"cellIs`" dxfId=`"$($h.values[$k])`" priority=`"$p`" operator=`"equal`"><formula>`"$(EscapeXml $k)`"</formula></cfRule>");$p++}
        [void]$xml.Append('</conditionalFormatting>')
    }
    # 下拉列表：@{col=列序号;list=@('采纳','修改后采纳','退回')}
    $dv=@($s.dropdown|Where-Object {$_})
    if($dv.Count){
        [void]$xml.Append("<dataValidations count=`"$($dv.Count)`">")
        foreach($d in $dv){$c=ColumnName $d.col;[void]$xml.Append("<dataValidation type=`"list`" allowBlank=`"1`" showErrorMessage=`"1`" errorTitle=`"$(EscapeXml $headers[$d.col-1])`" error=`"请从下拉列表中选择`" sqref=`"${c}2:${c}5000`"><formula1>`"$(EscapeXml ($d.list -join ','))`"</formula1></dataValidation>")}
        [void]$xml.Append('</dataValidations>')
    }
    [void]$xml.Append('</worksheet>');$xml.ToString()
}
function ColumnIndex([string]$c){$n=0;foreach($ch in $c.ToCharArray()){$n=$n*26+([int]$ch-64)};$n}
# 在已有工作簿中重写指定工作表的数据行：保留表头行、样式、列宽、条件格式、其他工作表等，其余单元格按列沿用原有样式。
# $dataRows 为第 2 行起的各行，每行是「列字母 → 文本」的有序字典。返回需要提示的事项。
function RewriteSheet($src,$dst,$sheetName,$dataRows){
    if(Test-Path -LiteralPath $dst){throw "拒绝覆盖：$dst"}
    $file=[IO.Path]::GetFileName($src);$notes=@()
    $ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $z=OpenZip $src
    try{
        $wb=ReadPart $z 'xl/workbook.xml';$rels=ReadPart $z 'xl/_rels/workbook.xml.rels'
        $sh=@($wb.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")|Where-Object {$_.GetAttribute('name') -ceq $sheetName})[0]
        if(!$sh){throw "$file 中找不到工作表：$sheetName"}
        $rid=$sh.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $rel=@($rels.DocumentElement.ChildNodes|Where-Object {$_.Id -ceq $rid})[0]
        $part=([uri]::new([uri]'http://local/xl/workbook.xml',[string]$rel.Target)).AbsolutePath.TrimStart('/')
        $sheet=ReadPart $z $part
        $nm=New-Object Xml.XmlNamespaceManager($sheet.NameTable);$nm.AddNamespace('m',$ns)
        $bad=@{mergeCells='合并单元格';hyperlinks='超链接';legacyDrawing='批注';tableParts='表格对象（套用表格格式）'}
        foreach($k in $bad.Keys){if($sheet.SelectSingleNode("/m:worksheet/m:$k",$nm)){throw "$file 的「$sheetName」含$($bad[$k])，标准格式不支持（插入行后位置会错乱）。请去掉后重试。"}}
        $sd=$sheet.SelectSingleNode('/m:worksheet/m:sheetData',$nm)
        if($sd.SelectSingleNode('.//m:f',$nm)){$notes+="$file：原工作表中的公式已按计算结果转为文本"}
        # 各列样式：取原数据行中该列第一个有样式的单元格；没有时用列定义的样式
        $style=@{}
        foreach($c in $sheet.SelectNodes('/m:worksheet/m:cols/m:col',$nm)){
            if($c.GetAttribute('style')){for($k=[int]$c.GetAttribute('min');$k -le [int]$c.GetAttribute('max') -and $k -le 200;$k++){$style[(ColumnName $k)]=$c.GetAttribute('style')}}
        }
        $seen=@{}
        foreach($c in $sd.SelectNodes('m:row[@r!="1"]/m:c[@s]',$nm)){if($c.GetAttribute('r') -match '^([A-Z]+)'){$col=$Matches[1];if(!$seen.ContainsKey($col)){$seen[$col]=$true;$style[$col]=$c.GetAttribute('s')}}}
        $head=$sd.SelectSingleNode('m:row[@r="1"]',$nm)
        $maxCol=0;if($head){foreach($c in $head.SelectNodes('m:c',$nm)){if($c.GetAttribute('r') -match '^([A-Z]+)'){$maxCol=[math]::Max($maxCol,(ColumnIndex $Matches[1]))}}}
        $sd.RemoveAll();if($head){$null=$sd.AppendChild($head)}
        $r=1
        foreach($d in $dataRows){
            $r++;$row=$sheet.CreateElement('row',$ns);$row.SetAttribute('r',[string]$r)
            foreach($col in @($d.Keys|Sort-Object {ColumnIndex $_})){
                $v=[string]$d[$col];if(!$v){continue}
                if($v.Length -gt 32767){throw "Excel 单元格超限：$col$r"}
                $maxCol=[math]::Max($maxCol,(ColumnIndex $col))
                $c=$sheet.CreateElement('c',$ns);$c.SetAttribute('r',"$col$r");if($style.ContainsKey($col)){$c.SetAttribute('s',$style[$col])};$c.SetAttribute('t','inlineStr')
                $is=$sheet.CreateElement('is',$ns);$t=$sheet.CreateElement('t',$ns);$null=$t.SetAttribute('space','http://www.w3.org/XML/1998/namespace','preserve');$t.InnerText=$v
                $null=$is.AppendChild($t);$null=$c.AppendChild($is);$null=$row.AppendChild($c)
            }
            $null=$sd.AppendChild($row)
        }
        if($maxCol -lt 1){$maxCol=1}
        $dim=$sheet.SelectSingleNode('/m:worksheet/m:dimension',$nm);if($dim){$dim.SetAttribute('ref',"A1:$(ColumnName $maxCol)$r")}
        $af=$sheet.SelectSingleNode('/m:worksheet/m:autoFilter',$nm)
        if($af -and $af.GetAttribute('ref') -match '^([A-Z]+1):([A-Z]+)([0-9]+)$' -and [int]$Matches[3] -gt 1){$af.SetAttribute('ref',"$($Matches[1]):$($Matches[2])$r")}
        $calc=[bool]$z.GetEntry('xl/calcChain.xml')
        $out=[IO.Compression.ZipFile]::Open($dst,[IO.Compression.ZipArchiveMode]::Create)
        try{
            foreach($e in $z.Entries){
                if($e.FullName -ceq 'xl/calcChain.xml'){continue}
                $ne=$out.CreateEntry($e.FullName,[IO.Compression.CompressionLevel]::Optimal)
                $ws=$ne.Open()
                try{
                    if($e.FullName -ceq $part){
                        $xs=New-Object Xml.XmlWriterSettings;$xs.Encoding=New-Object Text.UTF8Encoding($false)
                        $xw=[Xml.XmlWriter]::Create($ws,$xs);try{$sheet.Save($xw)}finally{$xw.Dispose()}
                    }elseif($calc -and ($e.FullName -ceq '[Content_Types].xml' -or $e.FullName -ceq 'xl/_rels/workbook.xml.rels')){
                        $rs=New-Object IO.StreamReader($e.Open(),$enc);$txt=$rs.ReadToEnd();$rs.Dispose()
                        $txt=$txt -replace '<Override[^>]*PartName="/xl/calcChain.xml"[^>]*/>','' -replace '<Relationship[^>]*Target="calcChain.xml"[^>]*/>',''
                        $b=$enc.GetBytes($txt);$ws.Write($b,0,$b.Length)
                    }else{$rs=$e.Open();try{$rs.CopyTo($ws)}finally{$rs.Dispose()}}
                }finally{$ws.Dispose()}
            }
        }finally{$out.Dispose()}
    }catch{if(Test-Path -LiteralPath $dst){[IO.File]::Delete($dst)};throw}
    finally{$z.Dispose()}
    ,$notes
}
# 写多工作表工作簿：$sheets 为 @{name;headers;widths;rows;keyBold;highlight;dropdown} 的数组
function WriteWorkbook($path,$sheets){
    if(Test-Path -LiteralPath $path){throw "拒绝覆盖：$path"}
    $ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';$rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $over='';$wbSheets='';$wbRels=''
    for($k=1;$k -le $sheets.Count;$k++){
        $over+="<Override PartName=`"/xl/worksheets/sheet$k.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>"
        $wbSheets+="<sheet name=`"$(EscapeXml $sheets[$k-1].name)`" sheetId=`"$k`" r:id=`"rId$k`"/>"
        $wbRels+="<Relationship Id=`"rId$k`" Type=`"$rel/worksheet`" Target=`"worksheets/sheet$k.xml`"/>"
    }
    $sid=$sheets.Count+1
    $z=[IO.Compression.ZipFile]::Open($path,[IO.Compression.ZipArchiveMode]::Create)
    try{
        ZipText $z '[Content_Types].xml' "<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml`"/>$over<Override PartName=`"/xl/styles.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml`"/></Types>"
        ZipText $z '_rels/.rels' "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
        ZipText $z 'xl/workbook.xml' "<workbook xmlns=`"$ns`" xmlns:r=`"$rel`"><sheets>$wbSheets</sheets></workbook>"
        ZipText $z 'xl/_rels/workbook.xml.rels' "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$wbRels<Relationship Id=`"rId$sid`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
        ZipText $z 'xl/styles.xml' "<styleSheet xmlns=`"$ns`"><fonts count=`"3`"><font><sz val=`"11`"/><name val=`"Microsoft YaHei`"/></font><font><b/><color rgb=`"FFFFFFFF`"/><sz val=`"11`"/><name val=`"Microsoft YaHei`"/></font><font><b/><sz val=`"11`"/><name val=`"Microsoft YaHei`"/></font></fonts><fills count=`"3`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill><fill><patternFill patternType=`"solid`"><fgColor rgb=`"FF155765`"/><bgColor indexed=`"64`"/></patternFill></fill></fills><borders count=`"1`"><border/></borders><cellStyleXfs count=`"1`"><xf/></cellStyleXfs><cellXfs count=`"4`"><xf xfId=`"0`"/><xf xfId=`"0`" fontId=`"1`" fillId=`"2`" applyFill=`"1`" applyFont=`"1`"/><xf xfId=`"0`" applyAlignment=`"1`"><alignment vertical=`"top`" wrapText=`"1`"/></xf><xf xfId=`"0`" fontId=`"2`" applyFont=`"1`" applyAlignment=`"1`"><alignment vertical=`"top`" wrapText=`"1`"/></xf></cellXfs>        <cellStyles count=`"1`"><cellStyle name=`"Normal`" xfId=`"0`" builtinId=`"0`"/></cellStyles><dxfs count=`"2`"><dxf><font><color rgb=`"FF9C0006`"/></font><fill><patternFill><bgColor rgb=`"FFFFC7CE`"/></patternFill></fill></dxf><dxf><font><color rgb=`"FF9C5700`"/></font><fill><patternFill><bgColor rgb=`"FFFFEB9C`"/></patternFill></fill></dxf></dxfs></styleSheet>"
                for($k=1;$k -le $sheets.Count;$k++){ZipText $z "xl/worksheets/sheet$k.xml" (SheetXml $sheets[$k-1])}
    }finally{$z.Dispose()}
}
function WriteBook($path,$sheetName,$headers,$widths,$rows){WriteWorkbook $path @(@{name=$sheetName;headers=$headers;widths=$widths;rows=$rows})}
