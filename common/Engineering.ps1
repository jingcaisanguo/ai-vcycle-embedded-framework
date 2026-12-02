function StringList($value,$where,[switch]$AllowEmpty){
    if($value -isnot [array] -or (!$AllowEmpty -and !$value.Count)){throw "$where 须为字符串数组"}
    $seen=@{};foreach($s in $value){if($s -isnot [string] -or !$s.Trim() -or $s -cne $s.Trim() -or $seen.ContainsKey($s)){throw "$where 含空白或重复值"};$seen[$s]=$true}
}

function EngineeringConfig($path,$code){
    if($code -cnotin @('SWE1','SWE2','SWE3','SWE4','SWE5','SWE6')){throw "工程清单只用于 SWE 步骤：$path"}
    $e=LoadJson $path;Need $e @('build') $path
    $allowed=@('build','risk_ids')
    if($code -in 'SWE2','SWE3','SWE5'){$allowed+='interfaces'}
    if($code -in 'SWE3','SWE4'){$allowed+='implementations'}
    if($code -eq 'SWE4'){$allowed+=@('changed_files','coverage_gate')}
    if($code -in 'SWE4','SWE6'){$allowed+='points'}
    foreach($p in $e.PSObject.Properties){if($allowed -cnotcontains $p.Name){throw "$path 中 $code 不支持字段 $($p.Name)"}}
    foreach($n in 'risk_ids','changed_files'){if($e.PSObject.Properties[$n]){StringList $e.$n $n}}
    foreach($n in 'interfaces','implementations','points'){if($e.PSObject.Properties[$n] -and $e.$n -isnot [array]){throw "$n 须为数组"}}
    $ids=@{}
    foreach($i in $e.interfaces){
        Need $i @('id','writer','trigger','validity','timeout','source','version') '接口契约'
        StringList $i.readers '接口使用方'
        if($ids.ContainsKey($i.id)){throw "接口契约 ID 重复：$($i.id)"};$ids[$i.id]=$true
    }
    foreach($i in $e.implementations){Need $i @('unit','file','symbol','kind') '单元实现映射'}
    foreach($file in $e.changed_files){if(!@($e.implementations|Where-Object {$_.file -ceq $file}).Count){throw "变更文件没有单元映射：$file；不能判断为无影响"}}
    $ids=@{};foreach($p in $e.points){
        Need $p @('id','upstream','criterion','testcase') '判定点'
        if($ids.ContainsKey($p.id)){throw "判定点 ID 重复：$($p.id)"};$ids[$p.id]=$true
    }
    if($e.PSObject.Properties['coverage_gate']){
        Need $e.coverage_gate @('metric') '结构覆盖目标'
        AssertPercent $e.coverage_gate.target '结构覆盖目标'
    }
    $e
}

function AssertPercent($value,$where){
    if(($value -isnot [int] -and $value -isnot [long] -and $value -isnot [double] -and $value -isnot [decimal]) -or $value -lt 0 -or $value -gt 100){throw "$where 须为 0 至 100 的数值"}
}

function CheckEngineeringScope($e,$upMap,$baseline,$code){
    foreach($id in @($e.risk_ids)+@($e.points|Where-Object {$_}|ForEach-Object upstream)){
        if($id -and (!$upMap.ContainsKey($id) -or $upMap[$id].obsolete -or $upMap[$id].nontrace)){throw "工程清单的上游 $id 不在本步有效范围"}
    }
    if($code -in 'SWE3','SWE5'){
        foreach($i in $e.interfaces){
            $item=$upMap[$i.id]
            if(!$item -or $item.obsolete -or $item.type -cnotin @('接口','动态行为') -or $item.fields.提供方 -cne $i.writer){throw "契约 $($i.id) 的类型或提供方与已审 SWE.2 架构不一致"}
            if($item.type -ceq '接口' -and (IdKey @(SplitIds $item.fields.使用方)) -cne (IdKey $i.readers)){throw "契约 $($i.id) 的使用方与已审架构不一致"}
            foreach($id in @($i.writer)+@($i.readers)){if(!$upMap[$id] -or $upMap[$id].obsolete -or $upMap[$id].type -cne '软件组件'){throw "契约 $($i.id) 的端点 $id 不是当前软件组件"}}
        }
    }
    if($code -eq 'SWE4'){
        foreach($i in $e.implementations){if(!$upMap.ContainsKey($i.unit) -or $upMap[$i.unit].obsolete){throw "实现映射引用不存在或废止的单元：$($i.unit)"}}
    }elseif($code -eq 'SWE3'){
        $units=@{};foreach($b in $baseline){if(!$b.obsolete){$units[$b.id]=$true}}
        foreach($i in $e.implementations){if(!$units.ContainsKey($i.unit)){throw "实现映射引用不存在或废止的单元：$($i.unit)"}}
    }
}

function FeedbackItems($reply,$step){
    foreach($q in $reply.questions){
        if(!$q.PSObject.Properties['feedback_to']){continue}
        $allowed=@{SWE1=@('SYS2','SYS3','SWE2');SWE2=@('SWE1');SWE3=@('SWE1','SWE2');SWE4=@('SWE3');SWE5=@('SWE1','SWE2');SWE6=@('SWE1')}
        if($allowed[$step] -cnotcontains $q.feedback_to){throw "PR $($q.key) 的反馈步骤不合法：$($q.feedback_to)"}
        [ordered]@{key=$q.key;to=$q.feedback_to;question=$q.question;refs=@($q.refs)}
    }
}

# CI 只向本轮证据目录交付清单及原件；报告记录内容指纹，而不是信任一个可变路径。
function EngineeringArtifact($rd,$relative){
    if(!$relative -or [IO.Path]::IsPathRooted($relative) -or $relative -match '[:*?"<>|]' -or @($relative -split '[/\\]'|Where-Object {$_ -in @('','.','..')}).Count){throw "工程证据须为本轮工程证据目录下的相对文件：$relative"}
    $dir=Join-Path $rd '工程证据';$path=Join-Path $dir $relative
    if(![IO.File]::Exists($path)){throw [IO.FileNotFoundException]::new("工程证据文件不存在：$relative",$path)}
    $node=Get-Item -LiteralPath $path
    if(!$node.Length){throw "工程证据文件为空：$relative"}
    while($node -and $node.FullName -ine $rd){
        if($node.Attributes -band [IO.FileAttributes]::ReparsePoint){throw "工程证据不跟随重解析点：$relative"}
        $node=if($node -is [IO.DirectoryInfo]){$node.Parent}else{$node.Directory}
    }
    if(!$node){throw "工程证据不在本轮目录：$relative"}
    FileHash $path
}

function ReadEngineeringEvidence($rd){
    $path=Join-Path $rd '工程证据\manifest.json'
    if(![IO.File]::Exists($path)){return}
    $hashes=[ordered]@{'manifest.json'=(EngineeringArtifact $rd 'manifest.json')}
    $ev=LoadJson $path;Need $ev @('build') '工程证据'
    foreach($n in 'points','integrations'){if($ev.PSObject.Properties[$n] -and $ev.$n -isnot [array]){throw "工程证据 $n 须为数组"}}
    foreach($row in @(Arr $ev.coverage)+@(Arr $ev.points)+@(Arr $ev.integrations)){
        Need $row @('artifact') '工程证据'
        if($row.artifact -ieq 'manifest.json'){throw '工程证据清单不能作为自身的原始观测或覆盖率附件'}
        if(!$hashes.Contains($row.artifact)){$hashes[$row.artifact]=EngineeringArtifact $rd $row.artifact}
    }
    @{data=$ev;fingerprint=(HashText (CJ $hashes))}
}

function EngineeringStampCurrent($rd,$expected){
    try{return (ReadEngineeringEvidence $rd).fingerprint -ceq $expected}
    catch [IO.FileNotFoundException]{return $false}
}

function EngineeringPointPlan($points,$accepted,$executionRows){
    foreach($p in $points){
        $id=$p.testcase
        $candidate=@($accepted|Where-Object key -CEQ $id)
        if($candidate.Count){
            if($candidate[0].id -cne $id -and @($executionRows|Where-Object id -CEQ $id).Count){throw "判定点 $($p.id) 的用例标识同时对应另一行的草案键与正式 ID：$id"}
            $id=$candidate[0].id
        }
        $row=@($executionRows|Where-Object id -CEQ $id)
        if($row.Count -ne 1 -or @(SplitIds $row[0].up) -cnotcontains $p.upstream){throw "判定点 $($p.id) 未映射到实际采纳且追溯 $($p.upstream) 的本轮执行用例：$id"}
        [ordered]@{id=$p.id;upstream=$p.upstream;criterion=$p.criterion;testcase=$id}
    }
}

function EngineeringSheet($e,$impacts){
    $rows=@(
        if($e){,@('构建',$e.build,'用指定构建核对工程输入和执行结果','')}
        foreach($i in $e.interfaces){,@('接口契约',$i.id,"$($i.writer) → $(IdList $i.readers)；$($i.trigger)；有效性：$($i.validity)；超时：$($i.timeout)","$($i.source) / $($i.version)")}
        foreach($i in $e.implementations){,@('单元实现',$i.unit,"$($i.kind)：$($i.symbol)",$i.file)}
        foreach($p in $e.points){,@('验收点',$p.id,"$($p.upstream)：$($p.criterion)",$p.testcase)}
        if($e.coverage_gate){,@('结构覆盖',$e.coverage_gate.metric,"目标 $($e.coverage_gate.target)%",'由项目 CI 提供报告')}
        foreach($i in $impacts){,@('接口影响',$i.interface,"相关组件：$(IdList $i.components)","候选单元：$(IdList $i.candidate_units)")}
    )
    @{name='工程交接';headers=@('类别','标识','内容','位置或关联');widths=@(16,25,70,42);rows=$rows;protect=$true}
}

function EngineeringVerdicts($code,$eng,$bundle,$results,$pointPlan){
    $ev=$bundle.data;$cases=@{};foreach($r in $results){$cases[$r.id]=$r}
    $issues=@();$lines=@();$pointMap=@{};$perUp=@{};$wrongBuild=$false
    if(!$eng){
        if($ev){throw '本轮没有已冻结的工程清单，不能事后追加无对应构建的工程证据'}
        $lines+='仅统计本 CR 的用例执行与 ID 追溯；未验证结构覆盖率、集成组成或逐项验收判据。'
    }else{
        if($ev -and $ev.build -cne $eng.build){$wrongBuild=$true;$issues+="工程证据构建 $($ev.build) 与本轮指定构建 $($eng.build) 不符"}
        if(@($results|Where-Object {$_.result -in '通过','失败' -and $_.ver -cne $eng.build}).Count){$wrongBuild=$true;$issues+="执行记录不属于指定构建 $($eng.build)"}
        $lines+="指定构建：$($eng.build)；执行用例 $(@($results|Where-Object {$_.result -in '通过','失败'}).Count)/$($results.Count)"
        if($eng.coverage_gate){
            $g=$eng.coverage_gate
            if(!$ev.coverage){$issues+="缺少结构覆盖报告：$($g.metric)"}else{
                AssertPercent $ev.coverage.actual '实际结构覆盖率'
                $lines+="结构覆盖：$($ev.coverage.metric) $($ev.coverage.actual)%／目标 $($g.target)%（$($ev.coverage.artifact)）"
                if($ev.coverage.metric -cne $g.metric -or $ev.coverage.actual -lt $g.target){$issues+='结构覆盖证据不符合本轮目标'}
            }
        }elseif($code -ceq 'SWE4'){$lines+='结构覆盖：未配置目标，不作达标结论。'}
        foreach($p in $pointPlan){$pointMap[$p.id]=$p}
        $seen=@{}
        foreach($p in $ev.points){
            Need $p @('id','testcase','observation','outcome','artifact') '验收点证据'
            if($p.outcome -cnotin @('通过','失败','未执行','阻塞')){throw "未知判定点结论：$($p.outcome)"}
            $point=$pointMap[$p.id];$case=$cases[$p.testcase]
            if(!$point -or $point.id -cne $p.id -or !$case -or $case.id -cne $p.testcase -or $point.testcase -cne $case.id -or $case.up -cnotcontains $point.upstream -or $seen.ContainsKey($p.id)){throw "验收点与本轮用例追溯不符、未知或重复：$($p.id) / $($p.testcase)"}
            $seen[$p.id]=$true
            if($p.outcome -ceq '失败' -and !$wrongBuild){$perUp[$point.upstream]='不通过';$issues+="判定点失败：$($p.id)"}
            elseif($p.outcome -cne '通过' -and $perUp[$point.upstream] -cne '不通过'){$perUp[$point.upstream]='未完成';$issues+="判定点未完成：$($p.id)"}
            $lines+="判定点 $($p.id)（$($point.criterion)）→ $($case.id)；用例 $($case.result)，判定点 $($p.outcome)：$($p.observation)；$($p.artifact)"
        }
        foreach($p in $pointPlan){if(!$seen.ContainsKey($p.id)){$issues+="未观察判定点 $($p.id)：$($p.criterion)";if($perUp[$p.upstream] -cne '不通过'){$perUp[$p.upstream]='未完成'}}}
        if($code -ceq 'SWE4'){$lines+="设计分支判定点：已声明 $($pointMap.Count) 项，带观测证据 $($seen.Count) 项；未声明不等于已覆盖。"}
        if($code -ceq 'SWE6'){foreach($id in @($results|ForEach-Object {$_.up}|Sort-Object -Unique)){if(!@($pointPlan|Where-Object upstream -CEQ $id).Count){$issues+="软件需求 $id 没有已声明的关键验收点";$perUp[$id]='未完成'}}}
        if($code -ceq 'SWE6' -and $results.Count -and !$pointMap.Count){$issues+='指定构建的软件验收缺少关键判定点清单'}
        if($code -ceq 'SWE5'){
            $seen=@{}
            foreach($i in $ev.integrations){
                Need $i @('testcase','stimulus','observe','boundary','artifact') '集成证据'
                StringList $i.real '实际组件';StringList $i.stubs '桩组件' -AllowEmpty
                $case=$cases[$i.testcase]
                if(!$case -or $case.id -cne $i.testcase -or $case.up -cnotcontains $i.boundary -or $seen.ContainsKey("$($case.id)|$($i.boundary)")){throw "集成边界与用例不符或重复：$($i.testcase) / $($i.boundary)"}
                if(@($i.real|Where-Object {$i.stubs -contains $_}).Count){throw '同一组件不能既是实件又是桩'}
                $contract=@($eng.interfaces|Where-Object id -CEQ $i.boundary)
                if($contract.Count -ne 1 -or $i.real -cnotcontains $contract[0].writer -or @($contract[0].readers|Where-Object {$i.real -cnotcontains $_}).Count){$issues+="用例 $($case.id) 未证明被测边界 $($i.boundary) 的真实发送与接收组件";$perUp[$i.boundary]='未完成'}
                $seen["$($case.id)|$($i.boundary)"]=$true
                $lines+="集成 $($case.id)/$($i.boundary)：实件 $($i.real -join '、')；桩 $($i.stubs -join '、')；施加 $($i.stimulus) → 观察 $($i.observe)；$($i.artifact)"
            }
            foreach($case in $results){foreach($u in $case.up){if(!$seen.ContainsKey("$($case.id)|$u")){$issues+="缺少集成组成与观测证据：$($case.id) / $u";$perUp[$u]='未完成'}}}
        }
    }
    @{lines=$lines;issues=$issues;upstream=$perUp;wrongBuild=$wrongBuild}
}
