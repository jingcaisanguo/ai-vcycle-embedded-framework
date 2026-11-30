# 客户输入归一化：各种格式统一切分为带编号、带位置的文字段落，供 AI 分析与追溯
$Sys2InputFormats='.docx .docm .doc .rtf .pdf .xlsx .xlsm .xls .csv .txt .md'

function DecodeText([byte[]]$b){
    if($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF){return [Text.Encoding]::UTF8.GetString($b,3,$b.Length-3)}
    if($b.Length -ge 2 -and $b[0] -eq 0xFF -and $b[1] -eq 0xFE){return [Text.Encoding]::Unicode.GetString($b,2,$b.Length-2)}
    if($b.Length -ge 2 -and $b[0] -eq 0xFE -and $b[1] -eq 0xFF){return [Text.Encoding]::BigEndianUnicode.GetString($b,2,$b.Length-2)}
    try{(New-Object Text.UTF8Encoding($false,$true)).GetString($b)}
    catch{[Text.Encoding]::GetEncoding(54936).GetString($b)}   # 非 UTF-8 时按 GB18030（兼容 GBK）读取
}
function ReadAllBytesShared($path){$fs=OpenShared $path;try{$ms=New-Object IO.MemoryStream;$fs.CopyTo($ms);$ms.ToArray()}finally{$fs.Dispose()}}

function ReadTextFile($path,$key,$display){
    $lines=(DecodeText (ReadAllBytesShared $path)) -split "\r\n|\n|\r"
    $i=0
    foreach($l in $lines){
        $i++;$t=$l.Trim()
        if($t){[ordered]@{ref=('{0}-L{1:d4}' -f $key,$i);file=$display;locator="第 $i 行";text=$t}}
    }
}
function ParseCsv($text){
    $rows=New-Object 'System.Collections.Generic.List[object]';$row=New-Object 'System.Collections.Generic.List[string]'
    $sb=New-Object Text.StringBuilder;$q=$false;$i=0
    while($i -lt $text.Length){
        $c=$text[$i]
        if($q){
            if($c -eq '"'){if($i+1 -lt $text.Length -and $text[$i+1] -eq '"'){[void]$sb.Append('"');$i++}else{$q=$false}}
            else{[void]$sb.Append($c)}
        }elseif($c -eq '"'){$q=$true}
        elseif($c -eq ','){$row.Add($sb.ToString());[void]$sb.Clear()}
        elseif($c -eq "`r" -or $c -eq "`n"){
            if($c -eq "`r" -and $i+1 -lt $text.Length -and $text[$i+1] -eq "`n"){$i++}
            $row.Add($sb.ToString());[void]$sb.Clear();$rows.Add($row.ToArray());$row=New-Object 'System.Collections.Generic.List[string]'
        }else{[void]$sb.Append($c)}
        $i++
    }
    if($sb.Length -or $row.Count){$row.Add($sb.ToString());$rows.Add($row.ToArray())}
    ,$rows
}
# 表格类输入（Excel／CSV）：每个工作表前 10 行中第一个至少两格有值的行作表头，表头以上的行作「表格上方」说明，
# 其余每行以「表头：值」组成一段；隐藏行、隐藏工作表照常读取并加标注
function StripMarks($t){[string]$t -replace '〔(删除线|标色)：(.*?)〕','$2'}
function TableSegments($rows,$key,$display,$prefix){
    $k=0
    $groups=New-Object 'System.Collections.Generic.List[object]';$cur=$null
    foreach($r in $rows){if(!$cur -or $r.sheet -cne $cur.sheet){$cur=@{sheet=$r.sheet;rows=New-Object 'System.Collections.Generic.List[object]'};$groups.Add($cur)};$cur.rows.Add($r)}
    foreach($g in $groups){
        $h=-1;for($i=0;$i -lt [math]::Min(10,$g.rows.Count);$i++){if($g.rows[$i].cells.Count -ge 2){$h=$i;break}}
        $hdr=@{};if($h -ge 0){foreach($c in $g.rows[$h].cells.Keys){$hdr[$c]=(StripMarks $g.rows[$h].cells[$c]).Trim()}}
        $nHidden=0;$sheetHidden=$false
        for($i=0;$i -lt $g.rows.Count;$i++){
            $r=$g.rows[$i];$k++
            $vals=@($r.cells.Keys|ForEach-Object {$r.cells[$_]})
            if($h -lt 0){$t=$vals -join ' | '}
            elseif($i -lt $h){$t='表格上方：'+($vals -join ' | ')}
            elseif($i -eq $h){$t='表头：'+($vals -join ' | ')}
            else{$t=(@($r.cells.Keys)|ForEach-Object {$n=if($hdr[$_]){$hdr[$_]}else{"$_ 列"};"$n：$($r.cells[$_])"}) -join ' | '}
            if($r.hidden){$t="〔隐藏行〕$t";$nHidden++}
            if($r.sheetHidden){$t="〔隐藏工作表〕$t";$sheetHidden=$true}
            $loc=if($prefix){"工作表「$($r.sheet)」第 $($r.row) 行"}else{"第 $($r.row) 行"}
            [ordered]@{ref=('{0}-R{1:d4}' -f $key,$k);file=$display;locator=$loc;text=$t}
        }
        if($sheetHidden){Warn "$($display)：工作表「$($g.sheet)」是隐藏工作表，内容已读取并标注〔隐藏工作表〕，请确认是否有效"}
        if($nHidden){Warn "$($display)：工作表「$($g.sheet)」有 $nHidden 个隐藏行，已读取并标注〔隐藏行〕，请确认是否有效"}
    }
}function ReadCsvFile($path,$key,$display){
    $n=0
    $rows=@(foreach($cells in (ParseCsv (DecodeText (ReadAllBytesShared $path)))){
        $n++;$o=[ordered]@{};for($i=0;$i -lt $cells.Count;$i++){if(![string]::IsNullOrWhiteSpace($cells[$i])){$o[(ColumnName ($i+1))]=$cells[$i].Trim()}}
        if($o.Count){[pscustomobject]@{sheet='csv';row=$n;cells=$o}}
    })
    TableSegments $rows $key $display $false
}
# 旧格式（.doc/.rtf/.xls）和 PDF 借助本机 Office 转为新格式后读取。转换在后台进程中进行并限时，
# 遇到 Office 弹窗或卡住时只结束本次启动的 Office 进程，不影响用户已打开的 Office
function ConvertWithOffice($path,$kind){
    $tmp=Join-Path ([IO.Path]::GetTempPath()) ('sys2-conv-'+[guid]::NewGuid().ToString('N')+$(if($kind -eq 'word'){'.docx'}else{'.xlsx'}))
    $copy=Join-Path ([IO.Path]::GetTempPath()) ('sys2-src-'+[guid]::NewGuid().ToString('N')+[IO.Path]::GetExtension($path))
    $pidFile="$tmp.pid"
    [IO.File]::WriteAllBytes($copy,(ReadAllBytesShared $path))
    $job=Start-Job -ArgumentList $kind,$copy,$tmp,$pidFile -ScriptBlock {
        param($kind,$copy,$tmp,$pidFile)
        $ErrorActionPreference='Stop'
        $name=if($kind -eq 'word'){'WINWORD'}else{'EXCEL'}
        $before=@(Get-Process $name -ErrorAction SilentlyContinue|ForEach-Object Id)
        $app=if($kind -eq 'word'){New-Object -ComObject Word.Application}else{New-Object -ComObject Excel.Application}
        [IO.File]::WriteAllText($pidFile,(@(Get-Process $name -ErrorAction SilentlyContinue|Where-Object {$before -notcontains $_.Id}|ForEach-Object Id) -join ','))
        $m=[Type]::Missing
        try{
            $app.Visible=$false
            # 打开 PDF 时 Word 会弹出「将转换为可编辑文档」提示：转换期间临时关闭该提示，结束后恢复原设置
            $opt=$null;$had=$false;$old=$null
            if($kind -eq 'word' -and $copy -like '*.pdf'){
                $opt="HKCU:\Software\Microsoft\Office\$($app.Version)\Word\Options"
                if(!(Test-Path $opt)){$null=New-Item -Path $opt -Force}
                $p=Get-ItemProperty -Path $opt -Name DisableConvertPdfWarning -ErrorAction SilentlyContinue
                if($p){$had=$true;$old=$p.DisableConvertPdfWarning}
                $null=New-ItemProperty -Path $opt -Name DisableConvertPdfWarning -Value 1 -PropertyType DWord -Force
            }
            try{
                # 密码参数传空字符串：加密文档直接报错而不是弹出密码框
                if($kind -eq 'word'){$app.DisplayAlerts=0;$d=$app.Documents.Open($copy,$false,$true,$false,'','',$false,'','',0,$m,$false,$false,$m,$true);$d.SaveAs2($tmp,16);$d.Close($false);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($d)}
                else{$app.DisplayAlerts=$false;$b=$app.Workbooks.Open($copy,0,$true,$m,'',$m,$true,$m,$m,$false,$false,$m,$false);$b.SaveAs($tmp,51);$b.Close($false);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($b)}
            }finally{
                if($opt){if($had){$null=New-ItemProperty -Path $opt -Name DisableConvertPdfWarning -Value $old -PropertyType DWord -Force}else{Remove-ItemProperty -Path $opt -Name DisableConvertPdfWarning -ErrorAction SilentlyContinue}}
            }
        }finally{$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app);[GC]::Collect();[GC]::WaitForPendingFinalizers()}
    }
    $file=[IO.Path]::GetFileName($path)
    # 只结束本次启动的 Office 进程（转换卡住，或 Quit 后进程未退出时）
    $cleanup={if(Test-Path -LiteralPath $pidFile){foreach($id in ([IO.File]::ReadAllText($pidFile) -split ',')){if($id){$pr=Get-Process -Id ([int]$id) -ErrorAction SilentlyContinue;if($pr){if(!$pr.WaitForExit(5000)){Stop-Process -Id ([int]$id) -Force -ErrorAction SilentlyContinue}}}}}}
    try{
        if(!(Wait-Job $job -Timeout 180)){
            if(Test-Path -LiteralPath $pidFile){foreach($id in ([IO.File]::ReadAllText($pidFile) -split ',')){if($id){Stop-Process -Id ([int]$id) -Force -ErrorAction SilentlyContinue}}}
            throw '转换超时（Office 可能弹出了对话框）'
        }
        $null=Receive-Job $job -ErrorAction Stop
        if(!(Test-Path -LiteralPath $tmp)){throw '未生成转换结果'}
    }catch{
        if(Test-Path -LiteralPath $tmp){[IO.File]::Delete($tmp)}
        throw "无法读取 $($file)：旧格式和 PDF 需要本机安装的 Office 自动转换，转换失败（$($_.Exception.Message)）。请用 Office 另存为 .docx／.xlsx 后放回输入目录。"
    }finally{
        & $cleanup
        Remove-Job $job -Force -ErrorAction SilentlyContinue
        foreach($f in $copy,$pidFile){if(Test-Path -LiteralPath $f){try{[IO.File]::Delete($f)}catch{}}}
    }
    $tmp
}
# 读取一份客户输入，返回段落数组；$display 为相对客户输入目录的路径
function ReadCustomerFile($path,$key,$display){
    $segs=@(ReadCustomerFileCore $path $key $display)
    if(@($segs|Where-Object {$_.text -match '〔(删除线|标色)：'}).Count){Warn "$($display)：含删除线或标色文字，已标为〔删除线：…〕〔标色：…〕，AI 会按其含义处理（删除线通常表示删除，标色通常表示变更），无法判断时提 PR"}
    $segs
}
function ReadCustomerFileCore($path,$key,$display){
    $ext=[IO.Path]::GetExtension($path).ToLowerInvariant()
    switch($ext){
        {$_ -in '.docx','.docm'}{return @(ReadWord $path $key $display)}
        {$_ -in '.doc','.rtf'}{
            $t=ConvertWithOffice $path 'word'
            try{Warn "$($display)：旧格式，已用本机 Word 转换后读取";return @(ReadWord $t $key $display)}finally{[IO.File]::Delete($t)}
        }
        '.pdf'{
            $t=ConvertWithOffice $path 'word'
            try{Warn "$($display)：PDF 已用本机 Word 转换后读取，段落、表格和编号可能与原版式有偏差；如有客户的 Word／Excel 原件，优先使用原件";return @(ReadWord $t $key $display)}finally{[IO.File]::Delete($t)}
        }
        {$_ -in '.xlsx','.xlsm'}{return @(TableSegments @(ReadSheets $path -Customer) $key $display $true)}
        '.xls'{
            $t=ConvertWithOffice $path 'excel'
            try{Warn "$($display)：旧格式，已用本机 Excel 转换后读取";return @(TableSegments @(ReadSheets $t -Customer) $key $display $true)}finally{[IO.File]::Delete($t)}
        }
        '.csv'{return @(ReadCsvFile $path $key $display)}
        {$_ -in '.txt','.md'}{return @(ReadTextFile $path $key $display)}
        default{throw "不支持的客户输入格式：$display。支持 $Sys2InputFormats；其他格式请先另存为 Word、Excel 或文本。"}
    }
}