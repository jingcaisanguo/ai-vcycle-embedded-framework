function ImportTestResults($dataRoot,$spec,$caseId,$runName,$source,$version,$tester,$execDate){
    if(!$source -or $source -notlike '*.xml' -or !(Test-Path -LiteralPath $source -PathType Leaf)){throw '请用 -Results 指定 JUnit XML 文件'}
    if([string]::IsNullOrWhiteSpace($version) -or [string]::IsNullOrWhiteSpace($tester)){throw '请指定实际执行的软件版本 -Version 和执行人或执行系统 -Tester'}
    $dt=[datetime]::MinValue
    if(![datetime]::TryParseExact($execDate,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$dt)){throw '-Date 须为实际执行日期（yyyy-MM-dd）'}
    $caseDir=Join-Path $dataRoot "runs\$caseId"
    $last=@(RunDirs)|Select-Object -Last 1
    if(!$last -or ($runName -and $runName -cne $last.Name)){throw '只能向本 CR 最新、已合入的一轮导入结果'}
    $runName=$last.Name;$rd=$last.FullName
    $book=Join-Path $rd "合入\测试结果_${caseId}_$runName.xlsx"
    if(!(Test-Path -LiteralPath $book -PathType Leaf)){throw "没有已合入的测试结果表：$book"}
    $before=FileHash $book
    $execution=(LoadJson (Join-Path $rd 'meta\execution.json')).rows
    $headers=@($spec.id_col,'标题','基线文档',$spec.up_col,'本 CR 变化','执行结果','实际结果','软件版本','执行日期','执行人','备注')
    $rows=@(RecordRows $book '测试结果' $headers);$ids=@{}
    if($rows.Count -ne $execution.Count){throw '测试结果记录表行数与合入记录不一致'}
    $output=New-Object 'System.Collections.Generic.List[object]'
    for($i=0;$i -lt $rows.Count;$i++){
        $v=$rows[$i].data;$e=$execution[$i];$id=$v[$spec.id_col]
        if($ids.ContainsKey($id) -or $id -cne $e.id -or $v['标题'] -cne $e.title -or $v['基线文档'] -cne $e.doc -or $v[$spec.up_col] -cne $e.up -or $v['本 CR 变化'] -cne $e.chg){throw "测试结果表第 $($i+2) 行工具列与合入记录不一致"}
        $cells=[ordered]@{};for($j=0;$j -lt $headers.Count;$j++){$cells[(ColumnName ($j+1))]=$v[$headers[$j]]}
        $output.Add($cells);$ids[$id]=$cells
    }
    $bytes=[IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $source).Path)
    $xml=New-Object Xml.XmlDocument;$xml.XmlResolver=$null
    $opt=New-Object Xml.XmlReaderSettings;$opt.DtdProcessing='Prohibit';$opt.XmlResolver=$null
    $stream=[IO.MemoryStream]::new($bytes);$reader=[Xml.XmlReader]::Create($stream,$opt)
    try{$xml.Load($reader)}finally{$reader.Dispose();$stream.Dispose()}
    if($xml.DocumentElement.LocalName -cnotin @('testsuite','testsuites')){throw '不是 JUnit testsuite/testsuites XML'}
    $cases=@($xml.SelectNodes("//*[local-name()='testsuite']/*[local-name()='testcase']"))
    if(!$cases.Count){throw 'JUnit 文件没有测试用例结果'}
    if($xml.SelectNodes("//*[local-name()='failure' or local-name()='error' or local-name()='skipped'][not(parent::*[local-name()='testcase'])]").Count){throw 'JUnit 中存在未关联到 testcase 的结果，不据此判定通过'}
    foreach($suite in $xml.SelectNodes("//*[local-name()='testsuite' or local-name()='testsuites']")){
        foreach($counter in 'failures','errors'){
            if(!$suite.HasAttribute($counter)){continue}
            $tag=if($counter -ceq 'failures'){'failure'}else{'error'}
            $count=0
            if(![int]::TryParse($suite.GetAttribute($counter),[ref]$count) -or $count -ne $suite.SelectNodes(".//*[local-name()='testcase'][*[local-name()='$tag']]").Count){throw "JUnit 的 $counter 汇总与逐用例结果不一致，拒绝导入"}
        }
    }
    $seen=@{}
    foreach($test in $cases){
        $id=$test.GetAttribute('name')
        if($seen.ContainsKey($id) -or !$ids.ContainsKey($id)){throw "JUnit testcase.name 重复或不在本轮执行范围：$id"}
        $seen[$id]=$true;$cells=$ids[$id]
        if($cells['A'] -cne $id){throw "JUnit 用例 ID 大小写不符：$id"}
        foreach($col in 'F','G','H','I','J','K'){if($cells[$col]){throw "$id 已有执行记录或备注，不覆盖；请人工核对重测结果"}}
        $issues=@($test.SelectNodes("./*[local-name()='failure' or local-name()='error' or local-name()='skipped']"))
        $flags=@($test.GetAttribute('status'),$test.GetAttribute('result'))|Where-Object {$_}
        $outcome=if(@($issues|Where-Object {$_.LocalName -ne 'skipped'}).Count){'失败'}elseif($issues.Count -or @($flags|Where-Object {$_ -in @('notrun','skipped','suppressed','disabled')}).Count){'未执行'}elseif(@($flags|Where-Object {$_ -notin @('run','completed','passed','success')}).Count){throw "$id 的 JUnit 状态无法识别：$($flags -join '、')"}else{'通过'}
        $messages=@(foreach($issue in $issues){(@($issue.GetAttribute('message'),$issue.InnerText)|Where-Object {$_}) -join '：'})
        $actual=($messages -join "`n").Trim()
        if($outcome -ceq '失败' -and !$actual){$actual="JUnit 记录 $($issues[0].LocalName)，未提供详细消息；见归档原始 XML"}
        $cells['F']=$outcome;$cells['G']=$actual;$cells['H']=$version.Trim();$cells['I']=$execDate;$cells['J']=$tester.Trim()
    }
    $audit=Join-Path $rd ('执行证据\'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($audit);$saved=$false
    try{
        $updated=Join-Path $audit '导入稿.xlsx'
        $notes=RewriteSheet $book $updated '测试结果' $output
        if($notes.Count){throw "不能无损填写执行表：$($notes -join '；')"}
        [IO.File]::WriteAllBytes((Join-Path $audit 'junit.xml'),$bytes)
        PutText (Join-Path $audit 'import.json') (JsonText ([ordered]@{case=$caseId;run=$runName;source=[IO.Path]::GetFileName($source);version=$version;tester=$tester;date=$execDate;ids=@($seen.Keys|Sort-Object);before=$before;after=(FileHash $updated)}))
        if((FileHash $book) -cne $before){throw '导入期间执行表发生变化；请关闭 Excel 后重试'}
        [IO.File]::Replace($updated,$book,(Join-Path $audit '导入前.xlsx'));$saved=$true
    }finally{if(!$saved -and [IO.Directory]::Exists($audit)){[IO.Directory]::Delete($audit,$true)}}
    "已导入 $($seen.Count) 条 JUnit 结果。未在 XML 中出现的用例保持原样；原始结果与导入前执行表已留档在 $audit。请运行 report。"
}
