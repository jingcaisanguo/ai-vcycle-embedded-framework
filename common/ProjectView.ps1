function GetCaseStatus($work,$specs,$stepCode,$caseId){
    foreach($s in $specs){
        if($stepCode -and $s.code -ne $stepCode){continue}
        $data=Join-Path $work $s.dir
        if(!(Test-Path -LiteralPath $data -PathType Container)){continue}
        $caseDir=Join-Path $data "runs\$caseId"
        $round=@(RunDirs)|Select-Object -Last 1
        $state='未运行';$pending=0;$feedback=@()
        if($round){
            $r=$round.FullName;$n=$round.Name;$book="CR_${caseId}_$n.xlsx"
            if(!(Test-Path -LiteralPath (Join-Path $r '合入\合入说明.md')) -and (RoundTool $r) -and (RoundTool $r) -cne $s.version){$state='旧任务，待重打包'}
            elseif(!(IsExported $r)){
                $state=if(Test-Path -LiteralPath (Join-Path $r 'reply.json')){'待导入回复'}elseif(Test-Path -LiteralPath (Join-Path $r 'task.md')){'待 AI 回复'}else{'轮次不完整'}
            }else{
                $reg=LoadJson (Join-Path $r 'meta\register.json')
                $feedback=@(Arr $reg.feedback)
                if(@(Arr $reg.questions).Count){
                    $answers=@(RecordRows (Join-Path $r "PR_${caseId}_$n.xlsx") 'PR' @('项目方答复','答复人'))
                    $pending=@($answers|Where-Object {!$_.data['项目方答复'].Trim() -or !$_.data['答复人'].Trim()}).Count
                    $state=if($pending){'待澄清'}else{'已答复，待续轮'}
                }elseif(Test-Path -LiteralPath (Join-Path $r '合入\合入说明.md')){
                    $state=if(Test-Path -LiteralPath (Join-Path $r 'meta\published.json')){'已发布（有发布记录）'}else{'已生成基线（不等于已发布）'}
                    if($s.kind -ceq 'test'){
                        $state='待执行或生成报告'
                        $report=Join-Path $r "报告\测试报告_${caseId}_$n.xlsx"
                        if(Test-Path -LiteralPath $report){
                            $verdict=@(RecordRows $report '概览' @('项目','内容')|Where-Object {$_.data['项目'] -ceq '结论'})
                            if($verdict.Count -ne 1){throw "$report 缺少唯一的报告结论"}
                            $state="已有报告：$($verdict[0].data['内容'])"
                            $stamp=Join-Path $r '报告\evidence.json';$book=Join-Path $r "合入\测试结果_${caseId}_$n.xlsx"
                            $proof=if([IO.File]::Exists($stamp)){LoadJson $stamp}
                            if(!(Test-Path -LiteralPath $stamp -PathType Leaf)){$state+='（旧报告，未核对执行表版本）'}
                            elseif(!(Test-Path -LiteralPath $book -PathType Leaf) -or $proof.execution_sha256 -cne (FileHash $book)){$state='报告待更新：执行表已变化或缺失'}
                            elseif(!(EngineeringStampCurrent $r $proof.engineering_sha256)){$state='报告待更新：工程证据已变化或缺失'}
                            elseif($proof.policy -ne 2){$state+='（历史报告，未按新版证据规则核对）'}
                            elseif($proof.report_sha256 -cne (FileHash $report)){$state='报告待更新：生成后的报告已被修改'}
                        }
                    }
                }else{
                    $pending=@(RecordRows (Join-Path $r $book) 'CR' @('评审结论','评审人')|Where-Object {$_.data['评审结论'] -cnotin @('采纳','修改后采纳','退回') -or !$_.data['评审人'].Trim()}).Count
                    $state=if($pending){'待审核'}else{'待合入校验'}
                    if(!$pending -and $reg.exceptions.Count){
                        $snap=LoadJson (Join-Path $r 'meta\snapshot.json');$path=Join-Path $r $book
                        $pending=@(ExceptionReview $path $reg.exceptions @(ReviewGaps $snap $path $s)|Where-Object {$_.pending}).Count
                        if($pending){$state='待例外审核'}
                    }
                }
            }
        }
        [pscustomobject]@{step=$s.code;case=$caseId;round=$round.Name;state=$state;pending=$pending;feedback=$feedback}
    }
}

function PublishedProofs($root,$cfg){
    $proofs=@{};$runs=Join-Path $root 'runs'
    if(!(Test-Path -LiteralPath $runs -PathType Container)){return $proofs}
    $published=@(foreach($cd in Get-ChildItem -LiteralPath $runs -Directory -Filter 'CR-*'){
        $caseDir=$cd.FullName
        foreach($r in RunDirs){
            $mark=Join-Path $r.FullName 'meta\published.json'
            if([IO.File]::Exists($mark)){[pscustomobject]@{rd=$r.FullName;run=$r.Name;case=$cd.Name;mark=(LoadJson $mark)}}
        }
    })
    foreach($p in @($published|Sort-Object {$_.mark.published_utc},rd)){
        $f=Join-Path $p.rd '合入\release.json';$m=LoadJson $f
        if((FileHash $f) -cne $p.mark.manifest -or $m.case -cne $p.case -or $m.run -cne $p.run){throw "发布记录与归档清单不一致：$f"}
        if(!$m.trace_proofs){continue}
        $sp=Join-Path $p.rd 'meta\snapshot.json';$cr=Join-Path $p.rd "CR_$($p.case)_$($p.run).xlsx"
        if((FileHash $sp) -cne $m.snapshot -or (FileHash $cr) -cne $m.review){throw "发布时的评审依据已改变：$($p.rd)"}
        if($m.reply -and (FileHash (Join-Path $p.rd 'reply.json')) -cne $m.reply){throw "发布时的回复依据已改变：$($p.rd)"}
        $project=(LoadJson $sp).project
        if($project.project -cne $cfg.project -or $project.variant -cne $cfg.variant){continue}
        foreach($proof in $m.trace_proofs){$proofs[$proof.id]=$proof}
    }
    $proofs
}

function GetProjectTrace($work,$specs,$stepCode,$id,$workspace,$caseId){
    $nodes=@{};$links=New-Object 'System.Collections.Generic.List[object]';$files=@{}
    foreach($s in $specs){
        $root=Join-Path $work $s.dir
        if(!(Test-Path -LiteralPath $root -PathType Container)){continue}
        $cfg=ReadStepConfig $root $workspace $caseId
        $names=@($cfg.modules|ForEach-Object baseline_file|Select-Object -Unique)
        $own=SourceConfig ([pscustomobject]@{dir=$cfg.baseline_dir;files=$names}) 'baseline' $s.title $s
        $data=ReadSourceEdition $own -RowHashes
        $proofs=PublishedProofs $root $cfg
        foreach($doc in $data.docs){$files["$($s.code)|$($doc.file)"]=$doc.sha256}
        $external=@{}
        if($s.upstream -and @($data.items|Where-Object {!$_.obsolete -and $_.upstream.Count}).Count){
            $source=SourceConfig $cfg.upstream 'upstream' $s.upstream.name (StepSpec $s.upstream.format)
            $actual=ReadSourceEdition $source
            $fingerprints=@{};foreach($doc in $actual.docs){$fingerprints[$doc.file]=$doc.sha256}
            foreach($it in $actual.items){$external[$it.id]=@{file=$it.file;hash=$fingerprints[$it.file];obsolete=$it.obsolete}}
        }
        foreach($it in $data.items){
            if($it.obsolete){continue}
            $key="$($s.code):$($it.id)";$nodes[$key]=$it
            foreach($u in $it.upstream){
                $sourceStep=$s.upstream.format;$from="${sourceStep}:$u";$ref=$external[$u]
                $state=if(!$ref){'配置的上游缺少此 ID'}elseif($ref.obsolete){'上游已废止'}else{'待核对'}
                $proof=$proofs[$it.id]
                $basis=@($proof.upstream|Where-Object {$_.id -ceq $u})|Select-Object -First 1
                $review=if(!$basis){'缺少发布审核依据'}elseif($it.row_hash -cne $proof.row_hash){'下游条目已变，待复核'}elseif(!$ref -or $basis.file -cne $ref.file -or $basis.hash -cne $ref.hash){'上游已变，待复核'}else{'与审核依据一致'}
                $links.Add([pscustomobject]@{from=$from;to=$key;state=$state;sourceFile="$sourceStep|$($ref.file)";hash=$ref.hash;review=$review})
            }
        }
    }
    $selected=@($nodes.Keys|Where-Object {(!$stepCode -or $_.StartsWith("${stepCode}:")) -and (!$id -or $nodes[$_].id -ceq $id)})
    if($id -and !$selected.Count){throw "基线中没有有效条目 $id"}
    if($id -and $selected.Count -gt 1){throw "多个步骤存在 ID $id，请用 -Step 限定起点"}
    $wanted=@{}
    foreach($direction in 'from','to'){
        $adjacent=@{};foreach($edge in $links){
            $k=$edge.$direction;if(!$adjacent.ContainsKey($k)){$adjacent[$k]=New-Object 'System.Collections.Generic.List[object]'};$adjacent[$k].Add($edge)
        }
        $seen=@{};$q=New-Object 'System.Collections.Generic.Queue[string]'
        foreach($k in $selected){$q.Enqueue($k);$seen[$k]=$true}
        while($q.Count){
            $k=$q.Dequeue()
            foreach($edge in $adjacent[$k]){
                $wanted["$($edge.from)|$($edge.to)"]=$true
                $other=if($direction -eq 'from'){$edge.to}else{$edge.from}
                if(!$seen.ContainsKey($other)){$seen[$other]=$true;$q.Enqueue($other)}
            }
        }
    }
    $connected=@{}
    foreach($edge in $links){
        if(!$wanted.ContainsKey("$($edge.from)|$($edge.to)")){continue}
        $connected[$edge.from]=$true;$connected[$edge.to]=$true
        if($edge.state -ceq '待核对'){
            $edge.state=if(!$nodes.ContainsKey($edge.from)){'上游节点未纳入工作区'}elseif($files[$edge.sourceFile] -cne $edge.hash){'当前上游版本不同'}else{'当前上游内容一致'}
        }
        [pscustomobject]@{upstream=$edge.from;downstream=$edge.to;state=$edge.review;current=$edge.state}
    }
    foreach($k in @($selected|Sort-Object)){if(!$connected.ContainsKey($k)){[pscustomobject]@{upstream='';downstream=$k;state='无直接追溯边'}}}
}

function GetCaseExceptions($work,$specs,$stepCode,$caseId){
    $relevant=@{}
    foreach($entry in (GetCaseStatus $work $specs $null $caseId)){
        if(!$entry.round){continue}
        $s=@($specs|Where-Object code -CEQ $entry.step)[0]
        $rd=Join-Path $work "$($s.dir)\runs\$caseId\$($entry.round)"
        if(!(IsExported $rd)){continue}
        $reg=LoadJson (Join-Path $rd 'meta\register.json')
        foreach($q in $reg.questions){
            $owner=if($q.feedback_to){$q.feedback_to}else{$s.code}
            if(!$stepCode -or $stepCode -ceq $owner -or $stepCode -ceq $s.code){
                [pscustomobject]@{step=$s.code;owner=$owner;kind='澄清';id=$q.key;detail=$q.question;location=$rd}
            }
        }
        $book=Join-Path $rd "CR_${caseId}_$($entry.round).xlsx"
        if([IO.File]::Exists((Join-Path $rd 'meta\published.json'))){
            foreach($row in (RecordRows $book 'CR' @($s.cr_id_col,'评审结论'))){
                if($row.data['评审结论'] -cin @('采纳','修改后采纳')){$relevant["$($s.code):$($row.data[$s.cr_id_col])"]=$rd}
            }
        }
        if($stepCode -and $stepCode -cne $s.code){continue}
        foreach($q in $reg.resolved){if($q.quote){
            [pscustomobject]@{step=$s.code;owner=$s.code;kind='修订条款关闭';id=$q.key;detail="$(IdList $q.refs)：$($q.quote)";location=$rd}
        }}
        $snap=LoadJson (Join-Path $rd 'meta\snapshot.json')
        foreach($i in $snap.interface_impacts){
            [pscustomobject]@{step=$s.code;owner=$s.code;kind='接口影响';id=$i.interface;detail="组件 $(IdList $i.components)；候选单元 $(IdList $i.candidate_units)";location=$book}
        }
        if($reg.exceptions.Count){
            foreach($x in (ExceptionReview $book $reg.exceptions @(ReviewGaps $snap $book $s))){
                [pscustomobject]@{step=$s.code;owner=$s.code;kind='审核例外';id=$x.id;detail=$(if($x.pending){'待实名确认'}else{"$($x.decision)：$($x.evidence)"});location=$book}
            }
        }
        foreach($c in $reg.changes){if($c.fields.类型 -ceq '接口' -or ($c.attention -and $c.confidence -ceq '低')){
            [pscustomobject]@{step=$s.code;owner=$s.code;kind='重点审核';id=$c.key;detail="$($c.title) $($c.attention)";location=$book}
        }}
        if($s.kind -ceq 'test' -and $entry.state -match '待执行|待更新|未完成|不通过'){
            [pscustomobject]@{step=$s.code;owner=$s.code;kind='测试证据';id=$caseId;detail=$entry.state;location=$rd}
        }
    }
    if($relevant.Count){foreach($edge in (GetProjectTrace $work $specs $null $null $work $caseId)){
        if(($relevant.ContainsKey($edge.downstream) -or $relevant.ContainsKey($edge.upstream)) -and $edge.state -notin @('与审核依据一致','无直接追溯边')){
            $owner=$edge.downstream.Split(':')[0]
            if(!$stepCode -or $stepCode -ceq $owner){
                $location=if($relevant.ContainsKey($edge.downstream)){$relevant[$edge.downstream]}else{$relevant[$edge.upstream]}
                [pscustomobject]@{step=$owner;owner=$owner;kind='追溯依据';id=$edge.downstream;detail="$($edge.upstream)：$($edge.state)";location=$location}
            }
        }
    }}
}

function InvokeCaseAdvance($work,$specs,$stepCode,$caseId,$kit){
    . (Join-Path $kit 'common\Release.ps1')
    foreach($s in $specs){
        if($stepCode -and $s.code -ne $stepCode){continue}
        $root=Join-Path $work $s.dir
        if(!(Test-Path -LiteralPath $root -PathType Container)){continue}
        $entry=GetCaseStatus $work @($s) $s.code $caseId
        $cmd=switch($entry.state){
            '旧任务，待重打包'{'run'}
            '待导入回复'{
                $packed=LoadJson (Join-Path $root "runs\$caseId\$($entry.round)\meta\snapshot.json")
                $config=ReadStepConfig $root $work $caseId
                if($packed.tool -cne $s.version -or (ProjectSig $packed.project) -cne (ProjectSig $config)){'run'}else{'export'}
            }

            '已答复，待续轮'{'run'}
            '待合入校验'{'merge'}
            '未运行'{
                $cfg=ReadStepConfig $root $work $caseId
                if(!$s.upstream){if(@(CustomerFiles (Join-Path $root "input\$caseId")).Count){'run'};break}
                $basis=[bool]$cfg.engineering.changed_files.Count;$blocked=$false
                foreach($key in 'upstream','context','architecture'){
                    $c=$cfg.$key
                    if(!$c.dir){continue}
                    if($c.previous_dir){$basis=$true;continue}
                    if(!$c.cr_dir){continue}
                    $caseDir=Join-Path (FullPath $c.cr_dir $root) $caseId;$upRound=@(RunDirs)|Select-Object -Last 1
                    if(!$upRound){if($key -ceq 'architecture'){$blocked=$true};continue}
                    $record=Join-Path $upRound.FullName '合入\release.json'
                    if(!(Test-Path -LiteralPath $record -PathType Leaf)){$blocked=$true;break}
                    $upSnap=LoadJson (Join-Path $upRound.FullName 'meta\snapshot.json')
                    if($upSnap.project.project -cne $cfg.project -or $upSnap.project.variant -cne $cfg.variant){throw "$($s.code) 上游 $key 不属于同一项目或变体"}
                    $fmt=if($key -ceq 'architecture'){StepSpec 'SYS3'}else{StepSpec $s.$key.format}
                    $src=SourceConfig $c $key $key $fmt
                    $manifest=LoadJson $record
                    # 没发布时等待，不因为同名目录存在就读取旧版项目基线。
                    foreach($name in $src.docs.Keys){
                        $row=@($manifest.files|Where-Object {$_.file -ceq $name})
                        if($row.Count -ne 1 -or ![IO.File]::Exists($src.docs[$name]) -or (FileHash $src.docs[$name]) -cne $row[0].after){$blocked=$true;break}
                    }
                    $basis=$true
                }
                if($basis -and !$blocked){'run'}
            }
        }
        if(!$cmd){"$($s.code)：$($entry.state)$(if($entry.state -eq '未运行'){'，等待本 CR 输入或已发布的上游版本'})";continue}
        try{& (Join-Path (Join-Path $kit $s.dir) $s.script) $cmd -Case $caseId -Workspace $work}
        catch{if($_.Exception.Data['AIVF.NoImpact']){"$($s.code)：$($_.Exception.Message)";continue};throw}
    }
}
