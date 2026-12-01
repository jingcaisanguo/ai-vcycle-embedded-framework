function Arr($x){$x|Where-Object {$null -ne $_}}

function Need($o,$fields,$where){
    foreach($f in $fields){
        if($o.$f -isnot [string] -or [string]::IsNullOrWhiteSpace($o.$f)){throw "$where 缺少非空文本字段：$f"}
    }
}

function FullPath($p,$base){if([IO.Path]::IsPathRooted($p)){[IO.Path]::GetFullPath($p)}else{[IO.Path]::GetFullPath((Join-Path $base $p))}}

function StepDataRoot($toolRoot,$workspace){
    if(!$workspace){return $toolRoot}
    Join-Path (FullPath $workspace (Get-Location).Path) (Split-Path $toolRoot -Leaf)
}

function ReadStepConfig($dataRoot,$workspace,$caseId){
    $path=Join-Path $dataRoot 'config\project.json'
    if(!(Test-Path -LiteralPath $path -PathType Leaf)){throw "缺少步骤配置：$path"}
    $stepConfig=LoadJson $path
    if($stepConfig -isnot [pscustomobject]){throw "$path 须为 JSON 对象"}
    if($workspace){
        $sharedPath=Join-Path (Split-Path $dataRoot) 'project.json'
        if(!(Test-Path -LiteralPath $sharedPath -PathType Leaf)){throw "缺少工作区配置：$sharedPath"}
        $shared=LoadJson $sharedPath
        if($shared -isnot [pscustomobject]){throw "$sharedPath 须为 JSON 对象"}
        foreach($p in $shared.PSObject.Properties){
            if($p.Name -cnotin @('project','variant','baseline_version','software','ai_environment','ai','review_reuse','task_context')){throw "工作区配置不支持 $($p.Name)，步骤专有字段请放在 $path"}
            $local=$stepConfig.PSObject.Properties[$p.Name]
            if($p.Name -ceq 'ai' -and ($p.Value -isnot [pscustomobject] -or ($local -and $local.Value -isnot [pscustomobject]))){throw 'ai 须为 JSON 对象'}
            if(!$local){$stepConfig|Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value}
            elseif($p.Name -ceq 'ai'){foreach($opt in $p.Value.PSObject.Properties){if(!$local.Value.PSObject.Properties[$opt.Name]){$local.Value|Add-Member -NotePropertyName $opt.Name -NotePropertyValue $opt.Value}}}
        }
    }
    if($caseId){$stepConfig|Add-Member -NotePropertyName case -NotePropertyValue $caseId -Force}
    if($stepConfig.case){
        if($stepConfig.case -isnot [string] -or $stepConfig.case -cnotmatch '^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$'){throw '无效的 CR 编号'}
        $scopePath=Join-Path $dataRoot "config\cases\$($stepConfig.case).json"
        if(Test-Path -LiteralPath $scopePath -PathType Leaf){
            $scope=LoadJson $scopePath
            if($scope -isnot [pscustomobject]){throw "$scopePath 须为 JSON 对象"}
            foreach($p in $scope.PSObject.Properties){
                if($p.Name -cin @('task_context','context_ids')){
                    $stepConfig|Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value -Force
                    continue
                }
                if($p.Name -cnotin @('upstream','context','architecture') -or !$stepConfig.PSObject.Properties[$p.Name] -or $p.Value -isnot [pscustomobject]){throw "$scopePath 中没有可覆盖的来源：$($p.Name)"}
                foreach($opt in $p.Value.PSObject.Properties){
                    if($opt.Name -cnotin @('prefixes','previous_dir') -or ($p.Name -ceq 'architecture' -and $opt.Name -cne 'previous_dir')){throw "CR 级范围不支持 $($p.Name).$($opt.Name)"}
                    $stepConfig.($p.Name)|Add-Member -NotePropertyName $opt.Name -NotePropertyValue $opt.Value -Force
                }
            }
        }
    }
    if($null -ne $stepConfig.review_reuse -and $stepConfig.review_reuse -isnot [bool]){throw 'review_reuse 须为 true 或 false'}
    if($null -ne $stepConfig.task_context -and $stepConfig.task_context -cnotin @('auto','full','related')){throw 'task_context 须为 auto、full 或 related'}
    if($null -ne $stepConfig.context_ids -and ($stepConfig.context_ids -isnot [array] -or @($stepConfig.context_ids|Where-Object {$_ -isnot [string] -or !($_.Trim())}).Count)){throw 'context_ids 须为 ID 数组'}
    $stepConfig
}

function RecordRows($path,$sheet,$columns){
    $rows=@(ReadSheets $path $sheet)
    if(!$rows.Count){throw "表格没有表头：$path"}
    $map=@{}
    foreach($c in $rows[0].cells.Keys){
        $name=$rows[0].cells[$c].Trim()
        if($map.ContainsKey($name)){throw "表头重复：$name（$path）"}
        $map[$name]=$c
    }
    foreach($n in $columns){if(!$map.ContainsKey($n)){throw "表头缺少「$n」列：$path"}}
    foreach($r in @($rows|Select-Object -Skip 1)){
        $v=[ordered]@{}
        foreach($n in $columns){$v[$n]=[string]$r.cells[$map[$n]]}
        [pscustomobject]@{row=$r.row;data=$v}
    }
}

function FileList($files){(@($files)|ForEach-Object {"$($_.name)|$($_.sha256)"}) -join "`n"}

function ProjectSig($p){$o=[ordered]@{};foreach($x in $p.PSObject.Properties){if(@('case','ai','baseline_version') -cnotcontains $x.Name){$o[$x.Name]=$x.Value}};JsonText $o}

function CustomerFiles($dir){
    if(!(Test-Path -LiteralPath $dir -PathType Container)){return}
    $all=@(Get-ChildItem -LiteralPath $dir -File -Recurse|Where-Object {!$_.Name.StartsWith('.') -and !$_.Name.StartsWith('~$') -and $_.Name -cne 'README.md'})
    $rel=@{};foreach($f in $all){$rel[$f.FullName.Substring($dir.Length).TrimStart('\')]=$f}
    [string[]]$names=@($rel.Keys);[Array]::Sort($names,[StringComparer]::Ordinal)
    foreach($n in $names){[pscustomobject]@{rel=$n;file=$rel[$n]}}
}

function StepInputs($caseInput,$dataRoot){
    foreach($f in @(CustomerFiles $caseInput)){
        if($f.rel -match '^(?:_参考资料|_上游CR)(?:\\|$)'){throw "输入使用了归档保留目录：$($f.rel)"}
        $f
    }
    foreach($f in @(CustomerFiles (Join-Path $dataRoot 'references'))){
        [pscustomobject]@{rel="_参考资料\$($f.rel)";file=$f.file;reference=$true}
    }
}

function ChapterKey($ch){
    if(!$ch){return 'ZZZZZZZZ'}
    (@($ch.Split('.')|ForEach-Object {if($_ -match '^[0-9]+$'){'{0:D6}' -f [int]$_}else{$_}}) -join '.')
}

function CJ($x){ConvertTo-Json -InputObject $x -Depth 20 -Compress}

function JsonLines($x,$depth){
    if($depth -lt 2 -and $x -is [Collections.IDictionary]){
        $out=@('{');$ks=@($x.Keys)
        for($i=0;$i -lt $ks.Count;$i++){
            $sub=@(JsonLines $x[$ks[$i]] ($depth+1));$sub[0]="$(CJ ([string]$ks[$i])):$($sub[0])"
            if($i -lt $ks.Count-1){$sub[-1]+=','};$out+=$sub
        }
        $out+'}'
    }elseif($depth -lt 2 -and $x -is [array] -and $x.Count){
        $out=@('[');for($i=0;$i -lt $x.Count;$i++){$l=CJ $x[$i];if($i -lt $x.Count-1){$l+=','};$out+=$l};$out+']'
    }else{,(CJ $x)}
}

function RunDirs{
    if(!(Test-Path -LiteralPath $caseDir)){return}
    Get-ChildItem -LiteralPath $caseDir -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}|Sort-Object {[int]$_.Name.Substring(1)}
}

function IsExported($dir){Test-Path -LiteralPath (Join-Path $dir 'meta\register.json')}

function RoundTool($dir){$f=Join-Path $dir 'meta\snapshot.json';if(!(Test-Path -LiteralPath $f)){return ''};[string](LoadJson $f).tool}

function OutName($kind,$run){"${kind}_$($cfg.case)_$run.xlsx"}

function AttrText($av){(@(foreach($k in $attrs.Keys){if($av -and $av.Contains($k) -and $av[$k]){"$k：$($av[$k])"}})) -join '；'}

function CI($name){$i=[array]::IndexOf($crH,$name);if($i -lt 0){throw "CR 表没有「$name」列"};$i}

function ColNums($headers,$names){@(foreach($n in $names){$i=[array]::IndexOf($headers,$n);if($i -lt 0){throw "表头没有「$n」列"};$i+1})}

function SplitIds($s){([string]$s) -split '[、,，;；\s]+'|ForEach-Object {$_.Trim()}|Where-Object {$_}}

function IdList($ids){(@($ids)|Where-Object {$_}) -join '、'}

function NoImpact($message){
    $exception=[InvalidOperationException]::new($message)
    $exception.Data['AIVF.NoImpact']=$true
    throw $exception
}

function IdKey($ids){[string[]]$a=@(@($ids)|Where-Object {$_}|Select-Object -Unique);[Array]::Sort($a,[StringComparer]::Ordinal);$a -join '、'}

function ParseReply($text){
    try{$r=ConvertFrom-Json -InputObject (ExtractJson $text)}catch{throw "回复不是有效的 JSON：$($_.Exception.Message)"}
    if($r -isnot [pscustomobject]){throw '回复须为一个 JSON 对象'}
    $r
}

function PrSheet($rows){@{name='PR';headers=$prH;widths=$prW;rows=$rows;editable=(ColNums $prH $prEdit);protect=$true}}

function CrSheet($rows){@{name='CR';headers=$crH;widths=$crW;rows=$rows;highlight=@(@{col=(CI 'AI置信度')+1;values=[ordered]@{'低'=0;'中'=1}});dropdown=@(@{col=(CI '评审结论')+1;list=$reviewValues});editable=(ColNums $crH $crEdit);protect=$true}}

function ReviewEvidence($snap){
    $e=[ordered]@{}
    foreach($n in 'tool','project','baselines','upstream','context','architecture','files','prompt_files','context_index'){$e[$n]=$snap.$n}
    HashText (CJ $e)
}

# 对照单独放一个工作表，不改既有 CR 列。没有原始草案指纹的旧轮次只显示差异。
function RoundReview($rd,$snap,$reply,$rows){
    $reviewCols=@('评审结论','评审意见','评审人')
    $cols=@($crH|Where-Object {$_ -cne '轮次' -and $_ -cnotin $reviewCols})
    $indices=@($cols|ForEach-Object {CI $_});$ki=CI '条目键'
    $drafts=[ordered]@{};$notes=New-Object 'System.Collections.Generic.List[object]'
    foreach($row in $rows){$drafts[$row[$ki]]=HashText (CJ @(foreach($idx in $indices){([string]$row[$idx]).Replace("`r`n","`n")}))}
    $set=HashText (CJ @(@($drafts.Keys|Sort-Object|ForEach-Object {$drafts[$_]}),(CJ $reply.changes),(CJ $reply.other)))
    $evidence=ReviewEvidence $snap
    $result=@{drafts=$drafts;set=$set;evidence=$evidence;sheets=@()}
    if(!$snap.previous){return $result}
    $oldDir=Join-Path (Split-Path $rd) $snap.previous
    $oldFile=Join-Path $oldDir (OutName 'CR' $snap.previous)
    $prior=$snap.previous_register;$previousRows=@{}
    $sameEdition=$prior.review_evidence -ceq $evidence -and !$snap.inputs_revised
    $canReuse=$snap.project.review_reuse -eq $true -and $sameEdition -and $prior.review_set -ceq $set -and
        !@(Arr $prior.questions).Count -and !@(Arr $reply.questions).Count -and !@(Arr $reply.resolved).Count
    if((Test-Path -LiteralPath $oldFile -PathType Leaf) -and (RoundTool $oldDir) -ceq $snap.tool){
        foreach($old in (RecordRows $oldFile 'CR' $crH)){
            $key=$old.data['条目键']
            if(!$key -or $previousRows.ContainsKey($key)){throw "上一轮 CR 表条目键为空或重复，不能对照：$oldFile"}
            $previousRows[$key]=$old.data
        }
    }else{
        $notes.Add(@('—','无法对照','旧版格式或上一轮 CR 文件缺失；本轮须独立审核','','',''))
        $canReuse=$false
    }
    foreach($row in $rows){
        $key=$row[$ki];$old=$previousRows[$key]
        if(!$old){$notes.Add(@($key,'本轮新增','','','','待评审'));continue}
        $changed=@(for($i=0;$i -lt $cols.Count;$i++){if(([string]$old[$cols[$i]]).Replace("`r`n","`n") -cne ([string]$row[$indices[$i]]).Replace("`r`n","`n")){$cols[$i]}})
        $conclusion=$old['评审结论'];$who=$old['评审人']
        $reason=if($changed.Count){'内容已变，须重审'}elseif(!$sameEdition){'依据已变或旧轮次无指纹，须重审'}else{'本轮独立审核'}
        $sig=if($prior.review_drafts){$prior.review_drafts.PSObject.Properties[$key]}
        if($canReuse -and !$changed.Count -and $sig -and $sig.Value -ceq $drafts[$key] -and $conclusion -cin @('采纳','退回') -and $who.Trim()){
            foreach($n in $reviewCols){$row[(CI $n)]=$old[$n]}
            $reason="沿用 $($snap.previous) 人工结论"
        }
        $notes.Add(@($key,$(if($changed.Count){'与上轮评审稿不同'}else{'行内容相同'}),($changed -join '、'),$conclusion,$who,$reason))
    }
    foreach($key in @($previousRows.Keys|Sort-Object)){if(!$drafts.Contains($key)){$notes.Add(@($key,'本轮取消','', $previousRows[$key]['评审结论'],$previousRows[$key]['评审人'],'核对取消原因'))}}
    $result.sheets=@(@{name='轮间对照';headers=@('条目键','对照结果','变化列','上轮评审结论','上轮评审人','本轮处理');widths=@(24,22,44,16,16,40);rows=$notes})
    $result
}
