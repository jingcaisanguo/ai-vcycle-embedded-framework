function WriteReleaseRecord($rd,$snap,$crFile,$reviewHash,$selfSpec,$accepted){
    if((FileHash $crFile) -cne $reviewHash){throw '生成合入结果期间 CR 表被修改，请重新合入'}
    $dir=Join-Path $rd '合入'
    $files=@(foreach($b in $snap.baselines){
        $p=Join-Path $dir $b.file
        $updated=[IO.File]::Exists($p)
        [ordered]@{file=$b.file;before=$b.sha256;after=$(if($updated){FileHash $p}else{$b.sha256});updated=$updated}
    })
    $record=[ordered]@{case=$snap.project.case;run=$snap.run;snapshot=(FileHash (Join-Path $rd 'meta\snapshot.json'));review=$reviewHash;reply=(FileHash (Join-Path $rd 'reply.json'));files=$files}
    if($selfSpec -and $selfSpec.upstream){
        $sourceFiles=@{};foreach($u in $snap.upstream){$sourceFiles[$u.file]=$u.sha256}
        $sourceIds=@{};foreach($u in @(Arr $snap.system)+@(Arr $snap.up_items)){$sourceIds[$u.id]=$u.file}
        $record.trace_proofs=@(foreach($group in @($accepted|Where-Object {$_}|Group-Object doc)){
            $approved=@{};foreach($item in $group.Group){$approved[$item.id]=$true}
            $src=SourceConfig ([pscustomobject]@{dir=$dir;files=@($group.Name)}) 'review' $selfSpec.title $selfSpec
            foreach($item in (ReadSourceEdition $src -RowHashes).items){
                if(!$approved.ContainsKey($item.id)){continue}
                [ordered]@{id=$item.id;row_hash=$item.row_hash;upstream=@(foreach($id in $item.upstream){
                    $file=$sourceIds[$id];if($file){[ordered]@{id=$id;file=$file;hash=$sourceFiles[$file]}}
                })}
            }
        })
    }
    PutText (Join-Path $dir 'release.json') (JsonText $record)
}

function AssertHandoff($upRound,$docs,$project){
    $path=Join-Path $upRound '合入\release.json'
    if(![IO.File]::Exists($path)){return} # 旧轮次仍由原有的条目与废止状态检查兼容读取
    $manifest=LoadJson $path
    $r=Split-Path $upRound -Leaf;$caseId=Split-Path (Split-Path $upRound) -Leaf
    $approved=Join-Path $upRound "CR_${caseId}_$r.xlsx"
    if($manifest.case -cne $caseId -or $manifest.run -cne $r -or (FileHash $approved) -cne $manifest.review){throw '上游 CR 表或轮次与合入记录不一致，不使用该交接版本'}
    $snapshotPath=Join-Path $upRound 'meta\snapshot.json'
    if((FileHash $snapshotPath) -cne $manifest.snapshot){throw '上游快照与合入记录不一致，不使用该交接版本'}
    if($manifest.reply -and (FileHash (Join-Path $upRound 'reply.json')) -cne $manifest.reply){throw '上游已审核的回复依据发生变化，不使用该交接版本'}
    $owner=(LoadJson $snapshotPath).project
    if($owner.project -cne $project.project -or $owner.variant -cne $project.variant){throw '上游交接版本与当前项目或变体不一致'}
    foreach($name in $docs.Keys){
        $entry=@($manifest.files|Where-Object {$_.file -ceq $name})
        if($entry.Count -ne 1 -or (FileHash $docs[$name]) -cne $entry[0].after){throw "$name 与上游已审核的合入版本不一致，请先发布对应版本或核对基线配置"}
    }
}

# 发布为显式动作；只写工作区内配置的基线，逐文件原子替换并保留旧版。
function PublishBaseline($work,$spec,$caseId,[switch]$Apply){
    $root=Join-Path $work $spec.dir;$cfg=ReadStepConfig $root $work $caseId
    $caseDir=Join-Path $root "runs\$caseId";$round=@(RunDirs)|Select-Object -Last 1
    if(!$round){throw "$caseId 没有可发布的轮次"}
    $rd=$round.FullName;$n=$round.Name;$dir=Join-Path $rd '合入';$manifestPath=Join-Path $dir 'release.json'
    if(![IO.File]::Exists($manifestPath)){throw "$n 尚未合入或没有新版发布清单；历史轮次请按原方式人工发布"}
    $guard=$null
    if($Apply){$guard=[IO.File]::Open((Join-Path $work '.aivf-publish.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)}
    try{
        $manifest=LoadJson $manifestPath;$snapPath=Join-Path $rd 'meta\snapshot.json';$snap=LoadJson $snapPath
        $mark=Join-Path $rd 'meta\published.json'
        if($snap.tool -cne $spec.version -and ![IO.File]::Exists($mark)){throw '旧轮次未经新版范围与例外审核，不自动发布；请基于当前版本重新分析或由项目处理历史交接'}
        if([IO.File]::Exists($mark) -and (LoadJson $mark).manifest -cne (FileHash $manifestPath)){throw '该轮已有不同版本的发布记录，请在新轮次处理，不覆盖历史发布'}
        if($manifest.case -cne $caseId -or $manifest.run -cne $n -or (FileHash $snapPath) -cne $manifest.snapshot -or (FileHash (Join-Path $rd "CR_${caseId}_$n.xlsx")) -cne $manifest.review -or (ProjectSig $snap.project) -cne (ProjectSig $cfg)){throw '配置、已审核 CR 或快照与合入记录不一致，不发布'}
        $sources=@{}
        if($manifest.reply -and (FileHash (Join-Path $rd 'reply.json')) -cne $manifest.reply){throw '已审核轮次的回复依据发生变化，不发布'}
        foreach($key in 'upstream','context','architecture'){
            if(!$cfg.$key.dir){continue}
            $fmt=if($key -ceq 'architecture'){StepSpec 'SYS3'}else{StepSpec $spec.$key.format}
            $sources[$key]=SourceConfig $cfg.$key $key $key $fmt
            CheckSourceDocs $snap.$key $sources[$key]
        }
        CheckEditionEvidence $snap $sources
        CheckClauseInputs $root $rd $snap
        $base=FullPath $cfg.baseline_dir $root;$docs=@{}
        foreach($m in $cfg.modules){
            $target=FullPath $m.baseline_file $base
            if(!$target.StartsWith($work.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)){throw "自动发布只支持工作区内的基线：$target"}
            $node=Get-Item -LiteralPath $target
            while($node -and $node.FullName -ine $work){
                if($node.Attributes -band [IO.FileAttributes]::ReparsePoint){throw "自动发布不跟随重解析点：$($node.FullName)"}
                $node=if($node -is [IO.DirectoryInfo]){$node.Parent}else{$node.Directory}
            }
            $docs[[IO.Path]::GetFileName($target)]=$target
        }
        $pending=@();$seen=@{}
        foreach($b in $manifest.files){
            if(!$docs.ContainsKey($b.file) -or $seen.ContainsKey($b.file)){throw "发布清单中的文档未配置或重复：$($b.file)"}
            $seen[$b.file]=$true;$target=$docs[$b.file];$actual=FileHash $target
            $original=@($snap.baselines|Where-Object {$_.file -ceq $b.file})
            if($original.Count -ne 1 -or $original[0].sha256 -cne $b.before -or (!$b.updated -and $b.after -cne $b.before)){throw "无效的发布清单：$($b.file)"}
            if($b.updated -and (FileHash (Join-Path $dir $b.file)) -cne $b.after){throw "合入输出已改变：$($b.file)"}
            if($actual -ceq $b.after){continue}
            if($actual -cne $b.before){throw "$target 已被其他变更修改，不发布；请基于新基线重跑"}
            $pending+=$b
        }
        if($seen.Count -ne $docs.Count){throw '发布清单缺少配置中的基线'}
        if(!$Apply){"发布预检通过：$($pending.Count) 份待更新。显式加 -Apply 才会写入工作区基线。";return}
        foreach($b in $pending){
            $target=$docs[$b.file];$tmp="$target.$([guid]::NewGuid().ToString('N')).tmp.xlsx"
            $history=Join-Path $rd ('发布备份\'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($history)
            try{
                [IO.File]::Copy((Join-Path $dir $b.file),$tmp)
                if((FileHash $tmp) -cne $b.after -or (FileHash $target) -cne $b.before){throw "$target 在发布过程中被修改，已停止；旧版留存在发布备份中"}
                $backup=Join-Path $history $b.file
                [IO.File]::Replace($tmp,$target,$backup)
                if((FileHash $backup) -cne $b.before){
                    # 不覆盖第三方的新编辑；被替换的实际原件始终保留在备份中。
                    if((FileHash $target) -ceq $b.after){[IO.File]::Copy($backup,$tmp);[IO.File]::Replace($tmp,$target,(Join-Path $history '未发布.tmp.xlsx'))}
                    throw "并发编辑与发布冲突，未登记发布，请核对 $target 与 $backup"
                }
            }finally{if([IO.File]::Exists($tmp)){[IO.File]::Delete($tmp)}}
        }
        AssertHandoff $rd $docs $cfg
        if(![IO.File]::Exists($mark)){
            PutText $mark (JsonText ([ordered]@{case=$caseId;round=$n;manifest=(FileHash $manifestPath);published_utc=[datetime]::UtcNow.ToString('o')}))
        }
        "已核对 $($docs.Count) 份正式基线，本次更新 $($pending.Count) 份。发布记录：$mark"
    }finally{if($guard){$guard.Dispose()}}
}
