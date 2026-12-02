function StepSpec($code){
    $p=Join-Path $PSScriptRoot "steps\$code.json"
    if(!(Test-Path -LiteralPath $p)){throw "找不到步骤定义：common\steps\$code.json"}
    LoadJson $p
}

function FmtCols($fmt){$c=@('章节号','标题',[string]$fmt.id_col)+@($fmt.fields|ForEach-Object {[string]$_.name});if($fmt.up_col){$c+=[string]$fmt.up_col};$c+'来源追溯'}

function SourceConfig($c,$key,$label,$fmt){
    if(!$c -or $c.dir -isnot [string] -or [string]::IsNullOrWhiteSpace($c.dir)){throw "config\project.json 的 $key.dir 未填写：请填$($label)基线（$($fmt.step) 合入后的新版基线）所在目录，可写绝对路径或相对本步骤目录的路径"}
    $dir=FullPath $c.dir.Trim() $root;$docs=[ordered]@{}
    foreach($f in @(Arr $c.files)){
        $f=([string]$f).Trim();if(!$f){continue}
        if($f -notlike '*.xlsx'){throw "config\project.json 的 $key.files 须为 .xlsx 文件：$f"}
        $path=FullPath $f $dir;$name=[IO.Path]::GetFileName($path)
        if($docs.Contains($name)){throw "$key.files 中的文件重名：$name"}
        $docs[$name]=$path
    }
    if(!$docs.Count){throw "config\project.json 的 $key.files 未填写：请列出$($label)基线文档（.xlsx）"}
    if($null -ne $c.prefixes -and ($c.prefixes -isnot [array] -or @($c.prefixes|Where-Object {$_ -isnot [string] -or !($_.Trim())}).Count)){throw "$key.prefixes 须为非空字符串组成的数组；不限制时写 []"}
    $pre=@(Arr $c.prefixes|ForEach-Object {$_.Trim()})
    $previous=''
    if($null -ne $c.previous_dir){
        if($c.previous_dir -isnot [string]){throw "$key.previous_dir 须为目录路径"}
        if($c.previous_dir.Trim()){$previous=FullPath $c.previous_dir.Trim() $root}
    }
    $crDir='';if($c.cr_dir -is [string] -and $c.cr_dir.Trim()){$crDir=FullPath $c.cr_dir.Trim() $root}
    # exclude：按字段取值排除不需要本步骤覆盖的条目（如 BSW 组件），这些条目仍作为上下文提供给 AI，但不列入处理范围和追溯缺口
    $exc=[ordered]@{}
    if($null -ne $c.exclude){
        if($c.exclude -isnot [Management.Automation.PSCustomObject]){throw "config\project.json 的 $key.exclude 须为对象，如 {`"所在层`": [`"BSW`"]}；不排除时写 {}"}
        $names=@($fmt.fields|ForEach-Object {[string]$_.name})
        foreach($p in $c.exclude.PSObject.Properties){
            if($names -cnotcontains $p.Name){throw "config\project.json 的 $key.exclude 中「$($p.Name)」不是$($label)基线的字段（可用：$($names -join '、'))"}
            $exc[$p.Name]=@(Arr $p.Value|ForEach-Object {([string]$_).Trim()}|Where-Object {$_})
        }
    }
    $attributes=@(Arr $fmt.business_attributes)
    if($c.PSObject.Properties['business_attributes']){
        if($c.business_attributes -isnot [array] -or @($c.business_attributes|Where-Object {$_ -isnot [string] -or !($_.Trim())}).Count){throw "$key.business_attributes 须为业务列名数组"}
        $attributes=@($c.business_attributes|ForEach-Object {$_.Trim()})
    }
    if(@($attributes|Select-Object -Unique).Count -ne $attributes.Count -or @($attributes|Where-Object {@(FmtCols $fmt) -contains $_}).Count){throw "$key.business_attributes 不得重复或与固定列同名"}
    [pscustomobject]@{key=$key;label=$label;fmt=$fmt;dir=$dir;docs=$docs;prefixes=$pre;crDir=$crDir;exclude=$exc;previousDir=$previous;businessAttributes=$attributes}
}

function InScope($src,$id){!$src.prefixes.Count -or [bool]@($src.prefixes|Where-Object {$id.StartsWith($_,[StringComparison]::Ordinal)}).Count}

function RowFingerprint($cells){HashText (CJ @($cells.Keys|Sort-Object {ColumnIndex $_}|ForEach-Object {if(([string]$cells[$_]).Length){"$_=$($cells[$_])"}}))}

function ReadSourceEdition($src,[switch]$Previous,[switch]$RowHashes){
    $fmt=$src.fmt;$cols=@(FmtCols $fmt);$items=New-Object 'System.Collections.Generic.List[object]';$list=@();$seen=@{}
    $fnames=@($fmt.fields|ForEach-Object {[string]$_.name});$tf=[string]$fmt.type_field
    $mainName=[string](@($fmt.fields|Where-Object {$_.main})[0].name)
    foreach($name in $src.docs.Keys){
        $path=if($Previous){Join-Path $src.previousDir $name}else{$src.docs[$name]}
        if(!(Test-Path -LiteralPath $path -PathType Leaf)){throw "找不到$($src.label)基线：$path`n请检查 config\project.json 的 $($src.key).dir 与 $($src.key).files（应指向 $($fmt.step) 合入后、项目库中的$($src.label)基线）。"}
        $rows=@(ReadSheets $path $fmt.sheet)
        $hdr=@($rows|Where-Object {$_.row -eq 1})[0]
        for($i=0;$i -lt $cols.Count;$i++){
            $col=ColumnName ($i+1);$got=if($hdr){([string]$hdr.cells[$col]).Trim()}else{''}
            if($got -cne $cols[$i]){throw "$($src.label)基线 $name 不是 $($fmt.step) 标准格式：工作表「$($fmt.sheet)」第 1 行 A–$(ColumnName $cols.Count) 列应依次为 $($cols -join '、')，$($col)1 现为「$got」"}
        }
        $extraCols=[ordered]@{}
        if($src.businessAttributes.Count){
            foreach($col in $hdr.cells.Keys){
                if((ColumnIndex $col) -le $cols.Count){continue}
                $h=([string]$hdr.cells[$col]).Trim()
                if($src.businessAttributes -cnotcontains $h){continue}
                if($extraCols.Contains($h)){throw "$name 的业务属性列重复：$h"}
                $extraCols[$h]=$col
            }
        }
        $n=0
        foreach($r in $rows){
            if($r.row -le 1){continue}
            $v=@(for($i=1;$i -le $cols.Count;$i++){([string]$r.cells[(ColumnName $i)]).Trim()})
            $id=$v[2]
            if(!$id){
                if($src.previousDir -and @($r.cells.Keys|Where-Object {(ColumnIndex $_) -gt 3 -and ([string]$r.cells[$_]).Trim()}).Count){throw "$name 第 $($r.row) 行缺少 $($fmt.id_col)，不能可靠地比较基线"}
                if($v[3]){Warn "$name 第 $($r.row) 行有内容但缺少 $($fmt.id_col)，已跳过"}
                continue
            }
            $fm=[ordered]@{};for($j=0;$j -lt $fnames.Count;$j++){$fm[$fnames[$j]]=$v[3+$j]}
            if(!$fm[$mainName]){
                if($src.previousDir){throw "$name 第 $($r.row) 行 $id 的「$mainName」为空，不能可靠地比较基线"}
                Warn "$($src.label)基线 $name 第 $($r.row) 行：$id 的「$mainName」为空，已跳过";continue
            }
            if(!(InScope $src $id) -and !($src.impactInterfaces -and $fm[$tf] -ceq '接口')){continue}
            if($seen.ContainsKey($id)){throw "$($src.label) ID 重复：$id（$name 第 $($r.row) 行；另见 $($seen[$id])）"}
            $seen[$id]="$name 第 $($r.row) 行";$n++
            $it=[ordered]@{id=$id;file=$name;chapter=$v[0];title=$v[1]}
            if($RowHashes){$it.row_hash=RowFingerprint $r.cells}
            if($tf){$it.type=$fm[$tf]}
            $it.fields=$fm
            if($extraCols.Count){
                $extra=[ordered]@{};foreach($h in @($extraCols.Keys|Sort-Object)){$value=([string]$r.cells[$extraCols[$h]]).Trim();if($value){$extra[$h]=$value}}
                if($extra.Count){$it.attributes=$extra}
            }
            if($fmt.up_col){$it.upstream=@(SplitIds $v[3+$fnames.Count])}
            if($fm[$mainName].StartsWith($ObsoleteMark)){$it.obsolete=$true}
            $items.Add($it)
        }
        $list+=[ordered]@{file=$name;sha256=(FileHash $path);count=$n}
    }
    @{items=$items;docs=$list}
}

function SourceState($it){
    [ordered]@{file=$it.file;chapter=$it.chapter;title=$it.title;fields=$it.fields;upstream=(IdKey $it.upstream);attributes=$it.attributes}
}

# previous_dir 必须是同一文件清单的完整旧版。只有显式选择这种模式才把消失的 ID 视为废止。
function ReadSource($src){
    $current=ReadSourceEdition $src
    if(!$src.previousDir){return $current}
    $old=ReadSourceEdition $src -Previous
    $oldMap=@{};foreach($it in $old.items){$oldMap[$it.id]=$it}
    $seenNow=@{};$delta=[ordered]@{}
    $origin="$($src.fmt.step) $($src.key) 基线差异"
    foreach($it in $current.items){
        $seenNow[$it.id]=$true;$prior=$oldMap[$it.id]
        if($prior -and $prior.id -cne $it.id){throw "$origin 中 ID 大小写不同：$($prior.id) / $($it.id)"}
        if(!$prior){if(!$it.obsolete){$delta[$it.id]=[ordered]@{op='新增';before='';source=$origin}};continue}
        if($prior.obsolete -and !$it.obsolete){throw "$origin 中已废止的 ID 不得复用：$($it.id)"}
        if($prior.obsolete -or (CJ (SourceState $prior)) -ceq (CJ (SourceState $it))){continue}
        $delta[$it.id]=[ordered]@{op=$(if($it.obsolete){'废止'}else{'变更'});before=(CJ (SourceState $prior));source=$origin}
    }
    foreach($prior in $old.items){
        if($seenNow.ContainsKey($prior.id) -or $prior.obsolete){continue}
        $retired=[ordered]@{};foreach($k in $prior.Keys){$retired[$k]=$prior[$k]}
        $retired.obsolete=$true
        $current.items.Add($retired)
        $delta[$prior.id]=[ordered]@{op='废止';before=(CJ (SourceState $prior));source=$origin}
    }
    $current.delta=$delta;$current.prior=$old;$current.origin=$origin
    $current
}

function EditionEvidence($src,$data){
    foreach($doc in $data.prior.docs){
        [ordered]@{key='';name="$($data.origin)：旧版\$($doc.file)";sha256=$doc.sha256;edition=$src.key;file=$doc.file}
    }
}

function CheckEditionEvidence($snap,$sourceMap){
    foreach($file in @($snap.files|Where-Object {$_.edition})){
        $src=$sourceMap[$file.edition]
        if(!$src -or !$src.previousDir){throw "缺少比对时使用的旧版 $($file.edition) 基线配置"}
        $path=Join-Path $src.previousDir $file.file
        if(!(Test-Path -LiteralPath $path -PathType Leaf) -or (FileHash $path) -cne $file.sha256){throw "旧版依据 $($file.name) 已变化或缺失，请重新分析后再合入"}
    }
}

function CheckSourceDocs($documents,$src){
    foreach($doc in @($documents|Where-Object {$_})){
        $path=$src.docs[$doc.file]
        if(!$path -or !(Test-Path -LiteralPath $path -PathType Leaf) -or (FileHash $path) -cne $doc.sha256){throw "$($src.label)基线 $($doc.file) 在本轮分析之后已被修改或缺失，请重新分析后再合入"}
    }
}

# 仅压缩发送给模型的视图，ID 分配、覆盖检查、合入始终用原始快照。
function GetTaskIndex($view,$project,$refColumns){
    $upKey=if($view.Contains('system_requirements')){'system_requirements'}else{'upstream_items'}
    $sets=@($upKey,'baseline','context_items')|Where-Object {$view.Contains($_)}
    $keep=@{};$focus=@{};$chapters=@{}
    foreach($set in $sets){foreach($it in $view[$set]){if($it.focus -or $it.change){$keep[$it.id]=$true;if($set -ceq $upKey){$focus[$it.id]=$true}}}}
    foreach($id in $project.context_ids){$keep[$id]=$true}
    if($view.previous_register){
        foreach($row in @($view.previous_register.changes)+@($view.previous_register.questions)+@($view.previous_register.resolved)){
            foreach($id in @($row.target)+@($row.refs)+@($row.upstream)){if($id){$keep[$id]=$true}}
        }
    }
    foreach($it in $view.baseline){
        if(!$it.obsolete -and (!$it.upstream.Count -or @($it.upstream|Where-Object {$focus.ContainsKey($_)}).Count)){$keep[$it.id]=$true}
    }
    foreach($set in $sets){foreach($it in $view[$set]){
        if($it.chapter -and $keep.ContainsKey($it.id)){$chapters["$set|$($it.file)|$($it.chapter)"]=$true}
    }}
    foreach($set in $sets){foreach($it in $view[$set]){
        if($chapters.ContainsKey("$set|$($it.file)|$($it.chapter)")){$keep[$it.id]=$true}
    }}
    # 先保留被影响条目的直接引用者，再沿上游和端点展开依赖；用队列防止引用环。
    $edges=@{}
    foreach($set in $sets){foreach($it in $view[$set]){
        $links=@(foreach($name in $refColumns[$set]){if($it.fields){SplitIds $it.fields[$name]}})
        $edges[$it.id]=@(Arr $edges[$it.id])+@($links)+@(Arr $it.upstream)
    }}
    $seeds=$keep.Clone()
    foreach($id in $edges.Keys){if(@($edges[$id]|Where-Object {$seeds.ContainsKey($_)}).Count){$keep[$id]=$true}}
    $queue=New-Object 'System.Collections.Generic.Queue[string]'
    foreach($id in $keep.Keys){$queue.Enqueue($id)}
    while($queue.Count){
        $id=$queue.Dequeue()
        foreach($link in $edges[$id]){if(!$keep.ContainsKey($link)){$keep[$link]=$true;$queue.Enqueue($link)}}
    }
    foreach($set in $sets){foreach($it in $view[$set]){if(!$keep.ContainsKey($it.id)){$it.id}}}
}

function TaskSnapshotJson($snap,$refColumns){
    $raw=JsonText $snap
    if($snap.project.context_ids.Count){
        $known=@{}
        foreach($key in 'system','up_items','baseline','ctx_items'){foreach($it in $snap[$key]){$known[$it.id]=$true}}
        foreach($id in $snap.project.context_ids){if(!$known.ContainsKey($id)){throw "context_ids 中的 $id 不在本轮范围内"}}
    }
    if($snap.mode -cne '增量' -or $snap.project.task_context -ceq 'full'){return $raw}
    $view=AiView (ConvertFrom-Json $raw)
    if($snap.project.task_context -cne 'related' -and (CJ $view).Length -le $ai.split_threshold_chars){return $raw}
    $hidden=@(GetTaskIndex $view $snap.project $refColumns)
    if(!$hidden.Count){return $raw}
    $snap.context_index=$hidden
    JsonText $snap
}

function SelectTaskContext($view,$snap){
    if(!$snap.context_index.Count){return $view}
    $hidden=@{};foreach($id in $snap.context_index){$hidden[$id]=$true}
    if($view.revised_clauses){$view.revised_clauses=@($view.revised_clauses|Where-Object {!$hidden.ContainsKey($_.ref)})}
    $sets=@('system_requirements','upstream_items','baseline','context_items')|Where-Object {$view.Contains($_)}
    $short=0
    foreach($set in $sets){
        $view[$set]=@(foreach($it in $view[$set]){
            if(!$hidden.ContainsKey($it.id)){$it;continue}
            $idx=[ordered]@{id=$it.id;title=$it.title;index_only=$true}
            foreach($name in 'type','module','trace','obsolete','allocation'){if($it.Contains($name)){$idx[$name]=$it[$name]}}
            $short++;$idx
        })
    }
    if($short){$view.context_note="$short 条仅列索引（index_only），不能据此起草或判为已覆盖。信息不足可提澄清问题；要作为依据，请在 CR 级配置的 context_ids 中加入 ID 后重新打包。"}
    $view
}

function AssertTaskEvidence($snap,$reply,$refFields){
    if(!$snap.context_index.Count){return}
    $hidden=@{};foreach($id in $snap.context_index){$hidden[$id]=$true}
    foreach($row in @($reply.changes)+@($reply.other)+@($reply.resolved)){
        if(!$row -or $row.kind -ceq 'out_of_scope'){continue}
        $ids=@($row.target)+@($row.refs)+@($row.upstream)
        foreach($f in $refFields){if($row.fields){$ids+=@(SplitIds (@($row.fields.($f.name)) -join '、'))}}
        foreach($id in $ids){if($id -and $hidden.ContainsKey($id)){throw "$id 在本轮仅有索引，不能用作结论依据；请提澄清问题或用 context_ids 展开后再分析"}}
    }
}

# input\<CR>\ 中没有上游 CR 表时，按 cr_dir 在上游步骤的运行记录中查找本 CR 最后一轮的 CR 表（须已合入）
function AutoCr($src){
    if(!$src.crDir){return $null}
    $cd=Join-Path $src.crDir $cfg.case
    if(!(Test-Path -LiteralPath $cd -PathType Container)){return $null}
    $rounds=@(Get-ChildItem -LiteralPath $cd -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}|Sort-Object {[int]$_.Name.Substring(1)})
    if(!$rounds.Count){return $null}
    $last=$rounds[-1];$f=Join-Path $last.FullName "CR_$($cfg.case)_$($last.Name).xlsx"
    if(!(Test-Path -LiteralPath (Join-Path $last.FullName '合入') -PathType Container)){throw "$($src.fmt.step) 的 $($cfg.case) 尚未合入（$cd\$($last.Name) 下没有「合入」目录）。请先在 $($src.fmt.step) 完成审核与合入，并用新版$($src.label)基线替换项目库中的文件后再运行；如确需全量核对，请清空 config\project.json 的 $($src.key).cr_dir。"}
    if(!(Test-Path -LiteralPath $f -PathType Leaf)){throw "找不到 $($src.fmt.step) 的 CR 表：$f"}
    AssertHandoff $last.FullName $src.docs $cfg
    [pscustomobject]@{path=$f;step=[string]$src.fmt.step;name="$($src.fmt.step)：runs\$($cfg.case)\$($last.Name)\$([IO.Path]::GetFileName($f))"}
}
