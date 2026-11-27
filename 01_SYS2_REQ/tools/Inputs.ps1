# 客户输入归一化：各种格式统一切分为带编号、带位置的文字段落，供 AI 分析与追溯
$Sys2InputFormats='.docx .docm .doc .rtf .xlsx .xlsm .xls .csv .txt .md'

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
# 表格类输入（Excel／CSV）：每个工作表首个非空行作表头，其余每行以「表头：值」组成一段
function TableSegments($rows,$key,$display,$prefix){
    $k=0;$sheet=$null;$hdr=@{}
    foreach($r in $rows){
        $k++
        if($r.sheet -cne $sheet){
            $sheet=$r.sheet;$hdr=@{}
            foreach($c in $r.cells.Keys){$hdr[$c]=$r.cells[$c].Trim()}
            $t='表头：'+((@($r.cells.Keys)|ForEach-Object {$r.cells[$_]}) -join ' | ')
        }else{
            $t=(@($r.cells.Keys)|ForEach-Object {$h=if($hdr[$_]){$hdr[$_]}else{"$_ 列"};"$h：$($r.cells[$_])"}) -join ' | '
        }
        $loc=if($prefix){"工作表「$($r.sheet)」第 $($r.row) 行"}else{"第 $($r.row) 行"}
        [ordered]@{ref=('{0}-R{1:d4}' -f $key,$k);file=$display;locator=$loc;text=$t}
    }
}
function ReadCsvFile($path,$key,$display){
    $n=0
    $rows=@(foreach($cells in (ParseCsv (DecodeText (ReadAllBytesShared $path)))){
        $n++;$o=[ordered]@{};for($i=0;$i -lt $cells.Count;$i++){if(![string]::IsNullOrWhiteSpace($cells[$i])){$o[(ColumnName ($i+1))]=$cells[$i].Trim()}}
        if($o.Count){[pscustomobject]@{sheet='csv';row=$n;cells=$o}}
    })
    TableSegments $rows $key $display $false
}
# 旧格式（.doc/.rtf/.xls）借助本机 Office 转为新格式后读取。转换在后台进程中进行并限时，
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
            # 密码参数传空字符串：加密文档直接报错而不是弹出密码框
            if($kind -eq 'word'){$app.DisplayAlerts=0;$d=$app.Documents.Open($copy,$false,$true,$false,'','',$false,'','',0,$m,$false,$false,$m,$true);$d.SaveAs2($tmp,16);$d.Close($false);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($d)}
            else{$app.DisplayAlerts=$false;$b=$app.Workbooks.Open($copy,0,$true,$m,'',$m,$true,$m,$m,$false,$false,$m,$false);$b.SaveAs($tmp,51);$b.Close($false);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($b)}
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
        throw "无法读取 $($file)：旧格式需要本机安装的 Office 自动转换，转换失败（$($_.Exception.Message)）。请用 Office 另存为 .docx／.xlsx 后放回 input\customer。"
    }finally{
        & $cleanup
        Remove-Job $job -Force -ErrorAction SilentlyContinue
        foreach($f in $copy,$pidFile){if(Test-Path -LiteralPath $f){try{[IO.File]::Delete($f)}catch{}}}
    }
    $tmp
}
# 读取一份客户输入，返回段落数组；$display 为相对 input\customer 的路径
function ReadCustomerFile($path,$key,$display){
    $ext=[IO.Path]::GetExtension($path).ToLowerInvariant()
    switch($ext){
        {$_ -in '.docx','.docm'}{return @(ReadWord $path $key $display)}
        {$_ -in '.doc','.rtf'}{
            $t=ConvertWithOffice $path 'word'
            try{Warn "$($display)：旧格式，已用本机 Word 转换后读取";return @(ReadWord $t $key $display)}finally{[IO.File]::Delete($t)}
        }
        {$_ -in '.xlsx','.xlsm'}{return @(TableSegments @(ReadSheets $path) $key $display $true)}
        '.xls'{
            $t=ConvertWithOffice $path 'excel'
            try{Warn "$($display)：旧格式，已用本机 Excel 转换后读取";return @(TableSegments @(ReadSheets $t) $key $display $true)}finally{[IO.File]::Delete($t)}
        }
        '.csv'{return @(ReadCsvFile $path $key $display)}
        {$_ -in '.txt','.md'}{return @(ReadTextFile $path $key $display)}
        default{throw "不支持的客户输入格式：$display。支持 $Sys2InputFormats；PDF 等请先另存为 Word 或文本。"}
    }
}
