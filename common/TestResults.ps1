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
    $snapshot=LoadJson (Join-Path $rd 'meta\snapshot.json')
    if($snapshot.tool -cne $spec.version){throw '历史执行集未按新版规则审核，请重新分析并审核本轮再导入；保留原始历史记录'}
    if($snapshot.project.engineering -and $snapshot.project.engineering.build -cne $version.Trim()){throw 'JUnit 指定软件版本不等于本轮冻结构建，不导入'}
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
    if($cases.Count -ne $xml.SelectNodes("//*[local-name()='testcase']").Count){throw 'JUnit 有不属于 testsuite 的 testcase，拒绝导入'}
    $tallies=@{}
    $seen=@{}
    foreach($test in $cases){
        $id=$test.GetAttribute('name')
        if($seen.ContainsKey($id) -or !$ids.ContainsKey($id)){throw "JUnit testcase.name 重复或不在本轮执行范围：$id"}
        $seen[$id]=$true;$cells=$ids[$id]
        if($cells['A'] -cne $id){throw "JUnit 用例 ID 大小写不符：$id"}
        foreach($col in 'F','G','H','I','J','K'){if($cells[$col]){throw "$id 已有执行记录或备注，不覆盖；请人工核对重测结果"}}
        $issues=@($test.SelectNodes("./*[local-name()='failure' or local-name()='error' or local-name()='skipped']"))
        $flags=@($test.GetAttribute('status'),$test.GetAttribute('result'))|Where-Object {$_}
        $disabled=@($flags|Where-Object {$_ -in @('suppressed','disabled')}).Count -gt 0
        $notRun=$disabled -or @($flags|Where-Object {$_ -in @('notrun','skipped')}).Count -gt 0 -or @($issues|Where-Object LocalName -ceq 'skipped').Count -gt 0
        $failed=@($issues|Where-Object LocalName -ceq 'failure').Count -gt 0
        $errored=@($issues|Where-Object LocalName -ceq 'error').Count -gt 0
        if(($failed -or $errored) -and $notRun){throw "$id 同时标记为失败和未执行，拒绝导入"}
        $outcome=if($failed -or $errored){'失败'}elseif($notRun){'未执行'}elseif(@($flags|Where-Object {$_ -notin @('run','completed','passed','success')}).Count){throw "$id 的 JUnit 状态无法识别：$($flags -join '、')"}else{'通过'}
        for($node=$test.ParentNode;$node -is [Xml.XmlElement];$node=$node.ParentNode){
            if($node.LocalName -cnotin @('testsuite','testsuites')){throw "$id 的 JUnit 用例祖先须为 testsuite 或 testsuites"}
            if(!$tallies.ContainsKey($node)){$tallies[$node]=@{tests=0;failures=0;errors=0;skipped=0;disabled=0}}
            $t=$tallies[$node];$t.tests++;if($failed){$t.failures++};if($errored){$t.errors++}
            if($disabled){$t.disabled++}elseif($notRun){$t.skipped++}
        }
        $messages=@(foreach($issue in $issues){(@($issue.GetAttribute('message'),$issue.InnerText)|Where-Object {$_}) -join '：'})
        $actual=($messages -join "`n").Trim()
        if($outcome -ceq '失败' -and !$actual){$actual="JUnit 记录 $($issues[0].LocalName)，未提供详细消息；见归档原始 XML"}
        $cells['F']=$outcome;$cells['G']=$actual;$cells['H']=$version.Trim();$cells['I']=$execDate;$cells['J']=$tester.Trim()
    }
    foreach($suite in $xml.SelectNodes("//*[local-name()='testsuite' or local-name()='testsuites']")){
        foreach($counter in 'tests','failures','errors','skipped','disabled'){
            if(!$suite.HasAttribute($counter)){continue}
            $expected=0;if($tallies.ContainsKey($suite)){$expected=$tallies[$suite][$counter]}
            if($counter -ceq 'skipped' -and !$suite.HasAttribute('disabled') -and $tallies.ContainsKey($suite)){$expected+=$tallies[$suite].disabled}
            $count=0
            if(![int]::TryParse($suite.GetAttribute($counter),[ref]$count) -or $count -ne $expected){throw "JUnit 的 $counter 汇总与逐用例结果不一致，拒绝导入"}
        }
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
