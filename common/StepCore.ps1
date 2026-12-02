. (Join-Path $PSScriptRoot 'Engineering.ps1')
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
        $engPath=Join-Path $dataRoot "config\cases\$($stepConfig.case).engineering.json"
        if($stepConfig.PSObject.Properties['engineering']){throw 'engineering 只从本 CR 的 .engineering.json 读取，以免误用其他构建'}
        if([IO.File]::Exists($engPath)){
            $code=((Split-Path $dataRoot -Leaf) -split '_')[1]
            $stepConfig|Add-Member -NotePropertyName engineering -NotePropertyValue (EngineeringConfig $engPath $code)
        }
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

function CheckClauseInputs($root,$rd,$snap){
    $resolved=@((LoadJson (Join-Path $rd 'reply.json')).resolved|Where-Object {$_.quote})
    if(!$resolved.Count){return}
    $used=@{};foreach($r in $resolved){foreach($id in $r.refs){$used[$id]=$true}}
    $files=@{};foreach($f in $snap.files){if($f.key){$files[$f.name]=$f.sha256}}
    foreach($s in $snap.sources){
        if(!$used.ContainsKey($s.ref) -or !$files.ContainsKey($s.file)){continue}
        $prefix='_参考资料\'
        $path=if($s.file.StartsWith($prefix)){Join-Path $root ('references\'+$s.file.Substring($prefix.Length))}else{Join-Path $root "input\$($snap.project.case)\$($s.file)"}
        if(![IO.File]::Exists($path) -or (FileHash $path) -cne $files[$s.file]){throw "关闭澄清所引用的资料 $($s.file) 在本轮之后已变化或缺失，请重新分析并审核"}
    }
}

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

function ClauseMap($snap){
    $map=@{}
    foreach($s in $snap.sources){
        $family=([string]$s.file) -replace '(?i)([_ -])v\d+(?:\.\d+)*(?=\.)','$1VERSION'
        $identity="source|$family|$($s.locator)"
        $map[$s.ref]=@{identity=$identity;text=[string]$s.text}
    }
    foreach($s in @(Arr $snap.system)+@(Arr $snap.up_items)+@(Arr $snap.ctx_items)){
        $body=@($s.title,$s.text,$s.criterion)
        if($s.fields){$body+=@(if($s.fields -is [Collections.IDictionary]){$s.fields.Values}else{$s.fields.PSObject.Properties|ForEach-Object Value})}
        $map[$s.id]=@{identity="id|$($s.id)";text=(($body|Where-Object {$_}) -join "`n")}
    }
    $map
}

function RevisedClauses($old,$snap){
    if(!$snap.inputs_revised -or !$old -or !@(Arr $snap.previous_register.questions).Count){return}
    $before=ClauseMap $old;$now=ClauseMap $snap;$byLocation=@{}
    foreach($b in $before.Values){$byLocation[$b.identity]=$b.text}
    foreach($q in $snap.previous_register.questions){
        $anchors=@{};foreach($id in $q.refs){if($before.ContainsKey($id)){$anchors[$before[$id].identity]=$true}}
        $tokens=@($q.key)+@($q.refs|Where-Object {$_ -notmatch '^D\d+-'})+@([regex]::Matches("$($q.question) $($q.options)",'\b[A-Za-z][A-Za-z0-9_]{3,}\b')|ForEach-Object Value|Where-Object {$_ -cmatch '[a-z].*[A-Z]|_'})
        foreach($id in @($now.Keys|Sort-Object)){
            $v=$now[$id];$priorText=[string]$byLocation[$v.identity]
            if($v.text -ceq $priorText){continue}
            if(!$anchors.ContainsKey($v.identity) -and !@($tokens|Where-Object {$v.text.Contains($_)}).Count){continue}
            [ordered]@{key=$q.key;ref=$id;text=$v.text;before=$priorText}
        }
    }
}

function AssertClosure($snap,$resolution){
    if(@($snap.pr_answers|Where-Object {$_.key -ceq $resolution.key -and ([string]$_.answer).Trim() -and ([string]$_.author).Trim()}).Count){return}
    if(!$snap.inputs_revised){throw "PR $($resolution.key) 无答复且输入未修订，不能关闭"}
    $quote=([string]$resolution.quote).Trim()
    if($quote -and @($snap.revised_clauses|Where-Object {$_.key -ceq $resolution.key -and $resolution.refs -ccontains $_.ref -and $_.text.Contains($quote) -and !([string]$_.before).Contains($quote)}).Count){return}
    throw "PR $($resolution.key) 缺少与该问题关联的修订依据：refs 须引用本问题的新版条款，quote 须为该条款新增或修改的原文；否则保留问题或由项目方实名答复"
}

function CrSheet($rows){@{name='CR';headers=$crH;widths=$crW;rows=$rows;highlight=@(@{col=(CI 'AI置信度')+1;values=[ordered]@{'低'=0;'中'=1}});dropdown=@(@{col=(CI '评审结论')+1;list=$reviewValues});editable=(ColNums $crH $crEdit);protect=$true}}

function ExceptionItems($snap,$reply){
    $scope=@{};foreach($s in @(Arr $snap.system)+@(Arr $snap.up_items)){if(!$s.obsolete){$scope[$s.id]=$s}}
    $items=[ordered]@{}
    foreach($o in $reply.other){if($o.kind -ceq 'not_applicable'){foreach($id in $o.refs){if($scope.ContainsKey($id)){$items[$id]=[ordered]@{id=$id;kind='排除或替代';why=$o.why}}}}}
    $touched=@{};foreach($c in $reply.changes){if($c.target){$touched[$c.target]=$true}}
    $stable=@{};foreach($b in $snap.baseline){if(!$b.obsolete -and !$touched.ContainsKey($b.id)){foreach($u in $b.upstream){$stable[$u]=$true}}}
    foreach($id in @($scope.Keys|Sort-Object)){
        $s=$scope[$id];if($items.Contains($id) -or $stable.ContainsKey($id) -or $s.nontrace -or $s.allocation.status -ceq '其他软件'){continue}
        if(([string]$s.attributes.'安全等级' -match 'ASIL\s*[-:]?\s*[ABCD]') -or $snap.project.engineering.risk_ids -ccontains $id){
            $items[$id]=[ordered]@{id=$id;kind='高风险缺口';why='仅在最终评审后仍无下游追溯时须确认'}
        }
    }
    $items.Values
}
function ExceptionSheet($items){
    @{name='例外审核';headers=@('上游ID','类别','原因','处理结论','依据或跟踪单','确认人');widths=@(24,18,55,18,44,18)
      rows=@(foreach($i in $items){,@($i.id,$i.kind,$i.why,'','','')});editable=@(4,5,6);protect=$true;dropdown=@(@{col=4;list=@('范围外','替代验证','待验证')})}
}
function ExceptionReview($book,$items,$gaps,[switch]$Require){
    $required=@($items|Where-Object {$_ -and ($_.kind -ceq '排除或替代' -or $gaps -ccontains $_.id)})
    if(!$required.Count){return}
    $cells=@(RecordRows $book '例外审核' @('上游ID','类别','原因','处理结论','依据或跟踪单','确认人'))
    $map=@{};foreach($row in $cells){$v=$row.data;$id=$v['上游ID'];if($map.ContainsKey($id)){throw "例外审核 ID 重复：$id"};$map[$id]=$v}
    if($map.Count -ne $items.Count){throw '例外审核清单行数与草案不一致，请保留全部行'}
    foreach($i in $items){$v=$map[$i.id];if(!$v -or $v['上游ID'] -cne $i.id -or $v['类别'] -cne $i.kind -or $v['原因'] -cne $i.why){throw "例外审核的 ID、类别或原因与草案不一致：$($i.id)"}}
    foreach($i in $required){
        $v=$map[$i.id];$decision=$v['处理结论'].Trim();$who=$v['确认人'].Trim();$basis=$v['依据或跟踪单'].Trim()
        $pending=(!$who -or !$basis -or $decision -cnotin @('范围外','替代验证','待验证'))
        if($pending -and $Require){throw "例外审核未完成：$($i.id) 须由负责人填写处理结论、依据或跟踪单、确认人"}
        [ordered]@{id=$i.id;decision=$decision;reviewer=$who;evidence=$basis;pending=$pending}
    }
}
function ReviewGaps($snap,$book,$spec){
    $upColumn=if($spec.code -ceq 'SWE1'){'上游系统需求'}else{$spec.up_col}
    $links=@{};foreach($b in $snap.baseline){if(!$b.obsolete){$links[$b.id]=@(Arr $b.upstream)}}
    foreach($r in (RecordRows $book 'CR' @('操作','评审结论',$spec.cr_id_col,$upColumn))){
        $v=$r.data;if($v['评审结论'] -cnotin @('采纳','修改后采纳')){continue}
        $id=$v[$spec.cr_id_col];if($v['操作'] -ceq '废止'){$links.Remove($id)}else{$links[$id]=@(SplitIds $v[$upColumn])}
    }
    $used=@{};foreach($set in $links.Values){foreach($id in $set){$used[$id]=$true}}
    foreach($s in @(Arr $snap.system)+@(Arr $snap.up_items)){if(!$s.obsolete -and !$used.ContainsKey($s.id)){$s.id}}
}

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
