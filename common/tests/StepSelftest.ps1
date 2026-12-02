[CmdletBinding()]
param([Parameter(Mandatory)][string]$StepRoot)
# 通用步骤自检（各步骤的 tools\selftest.ps1 调用）：在临时目录中按示例重放各轮并合入，核对输出与示例一致；
# 检查常见错误的拦截、上游 CR 未合入时拒绝、自动查找上游 CR 表、全量核对、模板，以及用本机模拟的 AI 接口检查自动运行
# （鉴权、重试、自动修正、截断后分组、未认领的上游条目自动提 PR）；测试类步骤另检查测试结果记录表与测试报告。
# 不修改当前工程，不访问外网。
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath $StepRoot).Path;$kit=Split-Path $root -Parent
. (Join-Path $kit 'common\OfficeXml.ps1')
$tool=@(Get-ChildItem -LiteralPath $root -Filter '*.ps1' -File)
if($tool.Count -ne 1){throw "步骤目录中应只有一个启动脚本：$root"}
$code=[regex]::Match([IO.File]::ReadAllText($tool[0].FullName,$enc),'-Step\s+([A-Z0-9]+)').Groups[1].Value
$spec=LoadJson (Join-Path $kit "common\steps\$code.json")
$isTest=$spec.kind -ceq 'test';$IdCol=[string]$spec.id_col;$UpCol=[string]$spec.up_col;$TypeField=[string]$spec.type_field
$fields=@($spec.fields);$mainField=[string](@($fields|Where-Object {$_.main})[0].name)
$ex=Join-Path $root 'examples\灯光雨刮示例';$case='CR-DEMO-01';$exRuns=Join-Path $ex "runs\$case"
$rounds=@(Get-ChildItem -LiteralPath $exRuns -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2}$'}|Sort-Object Name)
if(!$rounds.Count){throw "示例没有运行记录：$exRuns"}
$last=$rounds[-1].Name
$tmp=Join-Path ([IO.Path]::GetTempPath()) ("vstep-selftest-$code-"+[guid]::NewGuid().ToString('N'))
$env:VSTEP_SELFTEST_KEY=$null
function ExFile($run,$kind){Join-Path $exRuns "$run\${kind}_$($case)_$run.xlsx"}
$crHdr=@{};$r0=@(ReadSheets (ExFile 'r01' 'CR') 'CR')[0];foreach($c in $r0.cells.Keys){$crHdr[[string]$r0.cells[$c]]=$c}
function CL($name){if(!$crHdr.ContainsKey($name)){throw "CR 表没有「$name」列"};$crHdr[$name]}
$editCols=@('章节号','标题')+@($fields|ForEach-Object name)+@($UpCol,'属性')

function NewWs([switch]$NoInput){
    $box=Join-Path $tmp ([guid]::NewGuid().ToString('N'));$ws=Join-Path $box (Split-Path $root -Leaf)
    [void][IO.Directory]::CreateDirectory($ws)
    Copy-Item -LiteralPath (Join-Path $kit 'common') -Destination $box -Recurse
    Copy-Item -LiteralPath $tool[0].FullName -Destination $ws
    Copy-Item -LiteralPath (Join-Path $root 'prompts') -Destination $ws -Recurse
    Get-ChildItem -LiteralPath (Join-Path $ws 'prompts\project') -File|Where-Object Name -ne '.gitkeep'|ForEach-Object {[IO.File]::Delete($_.FullName)}
    if(Test-Path -LiteralPath (Join-Path $ex 'prompts\project')){Copy-Item -Path (Join-Path $ex 'prompts\project\*') -Destination (Join-Path $ws 'prompts\project')}
    Copy-Item -LiteralPath (Join-Path $ex 'config') -Destination $ws -Recurse
    Copy-Item -LiteralPath (Join-Path $root 'templates') -Destination $ws -Recurse
    if(!$NoInput -and (Test-Path -LiteralPath (Join-Path $ex 'input'))){Copy-Item -LiteralPath (Join-Path $ex 'input') -Destination $ws -Recurse}
    # 示例配置中的基线位置为相对路径，在临时目录中按同样的相对位置放置
    $wsb=Join-Path $ws 'examples\灯光雨刮示例';[void][IO.Directory]::CreateDirectory($wsb)
    foreach($d in 'upstream','context','baseline'){if(Test-Path -LiteralPath (Join-Path $ex $d)){Copy-Item -LiteralPath (Join-Path $ex $d) -Destination $wsb -Recurse}}
    $ws
}
function SetConfig($ws,[scriptblock]$edit){$p=Join-Path $ws 'config\project.json';$c=LoadJson $p;& $edit $c;PutText $p (JsonText $c)}
function Tool($ws){Join-Path $ws $tool[0].Name}
function RunDir($ws,$run){Join-Path $ws "runs\$case\$run"}
function Snap($ws,$run){LoadJson (Join-Path (RunDir $ws $run) 'meta\snapshot.json')}
function SetReply($ws,$run,$src,[scriptblock]$edit){
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws $run) 'task.md'),$enc)
    $r=if($src -is [string]){LoadJson $src}else{ConvertFrom-Json (JsonText $src)}
    $r|Add-Member -NotePropertyName token -NotePropertyValue ([regex]::Match($task,'## 本轮 token\s+([a-f0-9]{64})').Groups[1].Value) -Force
    if($edit){& $edit $r}
    PutText (Join-Path (RunDir $ws $run) 'reply.json') (JsonText $r)
}
function Rows($path,$sheet,[string[]]$skip=@()){@(ReadSheets $path $sheet|ForEach-Object {$c=$_.cells;(@($c.Keys|Where-Object {$skip -notcontains $_}|ForEach-Object {"$($_)=$($c[$_])"}) -join '|')})}
function Overview($path){$o=@{};foreach($r in (ReadSheets $path '概览')){$o[[string]$r.cells['A']]=[string]$r.cells['B']};$o}
function EditSheet($path,$sheet,[scriptblock]$edit){
    $rows=New-Object 'System.Collections.Generic.List[object]'
    foreach($r in (ReadSheets $path $sheet|Where-Object {$_.row -gt 1})){$o=[ordered]@{};foreach($k in $r.cells.Keys){$o[$k]=$r.cells[$k]};$rows.Add($o)}
    & $edit $rows
    $t="$path.new.xlsx";$null=RewriteSheet $path $t $sheet $rows;[IO.File]::Delete($path);[IO.File]::Move($t,$path)
}
function Same($a,$b,$what){if(($a -join "`n") -cne ($b -join "`n")){$x=@($a);$y=@($b);for($i=0;$i -lt [math]::Max($x.Count,$y.Count);$i++){if($x[$i] -cne $y[$i]){throw "自检失败：$what 与示例不一致（第 $($i+1) 行）：`n  实际：$($x[$i])`n  示例：$($y[$i])"}}}}
function Check($cond,$what){if(!$cond){throw "自检失败：$what"}}
function MustFail([scriptblock]$s,$like,$what){
    try{& $s|Out-Null}catch{if($_.Exception.Message -notlike "*$like*"){throw "自检失败：$what 的报错不符：$($_.Exception.Message)"};return}
    throw "自检失败：$what 应被拒绝"
}
function Obj($h){[pscustomobject]$h}
function Clone($x){ConvertFrom-Json (JsonText $x)}
# 示例第 $last 轮 CR 表已完成审核：比较时忽略评审列，以及「修改后采纳」条目的可编辑列
$lastEx=ExFile $last 'CR'
$modKeys=@(ReadSheets $lastEx 'CR'|Where-Object {$_.cells[(CL '评审结论')] -ceq '修改后采纳'}|ForEach-Object {[string]$_.cells[(CL '条目键')]})
function CrRows($path,[string[]]$skip=@()){
    $rv=@(foreach($n in '评审结论','评审意见','评审人'){CL $n});$ed=@(foreach($n in $editCols){CL $n})
    @(ReadSheets $path 'CR'|ForEach-Object {$c=$_.cells;$sk=$rv+@($skip|ForEach-Object {CL $_});if($modKeys -contains [string]$c[(CL '条目键')]){$sk+=$ed};(@($c.Keys|Where-Object {$sk -notcontains $_}|ForEach-Object {"$($_)=$($c[$_])"}) -join '|')})
}

# 第 1 轮 CR 表：示例只有 1 轮时它也是已审核的最后一轮，比较时忽略评审列
function R1Rows($path){if($rounds.Count -gt 1){Rows $path 'CR'}else{CrRows $path}}
# 模拟 AI 接口（OpenAI 兼容）：在后台进程监听本机随机端口，按 mode.txt 和请求内容返回 mock 目录下的回复
$mockScript={
    param($dir)
    $ErrorActionPreference='Stop'
    $l=New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback,0);$l.Start()
    [IO.File]::WriteAllText((Join-Path $dir 'port.txt'),[string]$l.LocalEndpoint.Port)
    $count=0
    while(!(Test-Path -LiteralPath (Join-Path $dir 'stop.txt'))){
        if(!$l.Pending()){Start-Sleep -Milliseconds 30;continue}
        $c=$l.AcceptTcpClient()
        try{
            $s=$c.GetStream();$ms=New-Object IO.MemoryStream;$buf=New-Object byte[] 65536;$hEnd=-1
            while($hEnd -lt 0){$k=$s.Read($buf,0,$buf.Length);if($k -le 0){break};$ms.Write($buf,0,$k);$hEnd=[Text.Encoding]::ASCII.GetString($ms.ToArray()).IndexOf("`r`n`r`n")}
            $head=[Text.Encoding]::ASCII.GetString($ms.ToArray(),0,$hEnd)
            $len=[int]([regex]::Match($head,'(?i)content-length:\s*(\d+)').Groups[1].Value)
            while($ms.Length -lt $hEnd+4+$len){$k=$s.Read($buf,0,$buf.Length);if($k -le 0){break};$ms.Write($buf,0,$k)}
            $body=[Text.Encoding]::UTF8.GetString($ms.ToArray(),$hEnd+4,$len)
            $count++
            $req=ConvertFrom-Json $body;$msgs=@($req.messages);$user=[string]$msgs[1].content
            $mode=[IO.File]::ReadAllText((Join-Path $dir 'mode.txt')).Trim()
            $code=200;$finish='stop';$content=''
            if($head -notmatch '(?im)^Authorization: Bearer k-selftest\s*$'){$code=401}
            elseif($mode -eq 'flaky' -and $count -eq 1){$code=503}
            elseif($user.Contains('## 子任务范围')){
                $doc=[regex]::Match($user,'（基线文档 ([^）]+)）').Groups[1].Value
                $content=[IO.File]::ReadAllText((Join-Path $dir "part-$doc.json"),[Text.Encoding]::UTF8)
            }elseif($mode -eq 'truncate'){$finish='length';$content='{"token":"'}
            elseif($msgs.Count -le 2){$content=[IO.File]::ReadAllText((Join-Path $dir 'full.first.json'),[Text.Encoding]::UTF8)}
            else{$content=[IO.File]::ReadAllText((Join-Path $dir 'full.json'),[Text.Encoding]::UTF8)}
            [IO.File]::AppendAllText((Join-Path $dir 'log.txt'),"$count $code $finish $($msgs.Count) $($req.model)`n")
            $out=if($code -eq 200){ConvertTo-Json -Depth 6 -Compress -InputObject @{model='mock-model';choices=@(@{index=0;finish_reason=$finish;message=@{role='assistant';content=$content}})}}else{'{"error":"mock"}'}
            $bytes=[Text.Encoding]::UTF8.GetBytes($out)
            $h=[Text.Encoding]::ASCII.GetBytes("HTTP/1.1 $code X`r`nContent-Type: application/json; charset=utf-8`r`nContent-Length: $($bytes.Length)`r`nConnection: close`r`n`r`n")
            $s.Write($h,0,$h.Length);$s.Write($bytes,0,$bytes.Length);$s.Flush()
        }catch{[IO.File]::AppendAllText((Join-Path $dir 'log.txt'),"ERR $($_.Exception.Message)`n")}
        finally{$c.Close()}
    }
    $l.Stop()
}
# 由示例回复生成分组子任务的回复：只保留本组模块的条目；不属于任何模块的 PR 归第一组；本组未处理的 focus 上游条目标为 out_of_scope
function PartReply($reply,$focusIds,$mods,$modOf,$allMods,$first,[switch]$Drop){
    $p=[ordered]@{token='';changes=@();questions=@();other=@();resolved=@();handoff="（模拟）$($mods -join '、') 分组完成。"}
    $covered=@{}
    if(!$Drop){
        foreach($c in $reply.changes){if($mods -contains $c.module){$p.changes+=$c;foreach($r in $c.refs){$covered[$r]=$true}}}
        foreach($q in $reply.questions){if(($mods -contains $q.module) -or ($first -and $allMods -cnotcontains $q.module)){$p.questions+=$q;foreach($r in $q.refs){$covered[$r]=$true}}}
        foreach($o in $reply.other){if(($o.kind -eq 'unchanged' -and $mods -contains $modOf[[string]$o.target]) -or ($first -and $o.kind -ne 'unchanged')){$p.other+=$o;foreach($r in $o.refs){$covered[$r]=$true}}}
    }
    $rest=@($focusIds|Where-Object {!$covered.ContainsKey($_)})
    if($rest.Count){$p.other+=[pscustomobject]@{kind='out_of_scope';target='';why='由其他模块覆盖';refs=$rest}}
    JsonText $p
}
# 按分组写入模拟回复：$drop 组什么都不认领；$edit 可修改第 1 组的回复（如续答或关闭「待定」PR）
function WriteParts($reply,$drop,[scriptblock]$edit){
    $first=$true
    foreach($g in $groups.Keys){
        $pj=ConvertFrom-Json (PartReply $reply $focusIds $groups[$g] $modOf $allMods $first -Drop:($g -ceq $drop))
        if($first -and $edit){& $edit $pj}
        PutText (Join-Path $mock "part-$g.json") (JsonText $pj);$first=$false
    }
}

$job=$null
try{
    [void][IO.Directory]::CreateDirectory($tmp)
    $src=Join-Path $exRuns 'r01\reply.json'
    $hasPr=Test-Path -LiteralPath (ExFile 'r01' 'PR')

    # 1. 人工方式重放示例第 1 轮，及常见错误的拦截
    $ws=NewWs;$t=Tool $ws
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*人工方式*task.md*') 'manual 模式下 run 应生成任务包并提示人工方式'
    $s=Snap $ws 'r01';$exS=LoadJson (Join-Path $exRuns 'r01\meta\snapshot.json')
    $focusIds=@($s.up_items|Where-Object {$_.focus}|ForEach-Object id)
    Check ($s.mode -ceq $exS.mode -and $focusIds.Count -eq @($exS.up_items|Where-Object {$_.focus}).Count -and @($s.baseline).Count -eq @($exS.baseline).Count) '第 1 轮的分析范围应与示例一致'
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws 'r01') 'task.md'),$enc)
    $jt=[regex]::Match($task,'## 输入数据[\s\S]*?```json\r?\n([\s\S]*?)\r?\n```\s*$').Groups[1].Value
    $view=ConvertFrom-Json $jt
    Check (@($view.upstream_items).Count -eq @($s.up_items).Count -and @($view.baseline).Count -eq @($s.baseline).Count -and $jt -notmatch 'sha256|"row"|reserved') '任务中的输入数据应完整、紧凑且不含无关字段'
    Check ($task -like "*$($tool[0].Name) run -Case $case*" -and $task -like '*## 本步骤的条目字段*' -and $task -like "*$($spec.step) $($spec.title)*") '任务包应包含步骤名称、字段说明与人工方式提示'
    MustFail {& $t export -Case $case} '请把 AI 返回的 JSON' '未保存 reply.json 就导出'
    $r1=LoadJson $src
    $adds=@($r1.changes|Where-Object {$_.op -eq 'add'});$chgs=@($r1.changes|Where-Object {$_.op -eq 'change'})
    $nonFocus=@($s.up_items|Where-Object {!$_.focus -and !$_.obsolete -and !$_.nontrace}|ForEach-Object id)
    $f0=$focusIds[0]
    $bad=New-Object 'System.Collections.Generic.List[object]'
    if($nonFocus.Count){$bad.Add(@({param($r)
        foreach($c in $r.changes){$c.refs=@($c.refs|Where-Object {$_ -cne $f0});if(!$c.refs.Count){$c.refs=@($nonFocus[0])}}
        $r.questions=@($r.questions|Where-Object {$_.refs -cnotcontains $f0})
        $r.other=@($r.other|Where-Object {$_.refs -cnotcontains $f0})
    },'未被处理','遗漏需处理的上游条目'))}
    $bad.Add(@({param($r)$r.changes[0].refs+=@('D99-R9999')},'不存在的依据','引用不存在的依据'))
    $bad.Add(@({param($r)$r.changes[0].PSObject.Properties.Remove('impact')},'impact','缺少影响分析'))
    $bad.Add(@({param($r)$r.token='0'*64},'token','token 不符'))
    if($adds.Count){
        if($spec.upstream.required){$bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.PSObject.Properties.Remove('upstream')},'须在 upstream 中给出','新增条目未给追溯'))}
        $bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c|Add-Member -NotePropertyName upstream -NotePropertyValue @('NOPE_UP_999') -Force},'不在','追溯的上游条目不存在'))
        $bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.fields.$mainField='自检构造 TBD'},'占位词','内容含占位词'))
        $a0=$adds[0];$ty=if($TypeField){[string]$a0.fields.$TypeField}else{''}
        $ef=@($fields|Where-Object {$_.values -and $_.name -cne $TypeField -and (!@($_.types|Where-Object {$_}).Count -or @($_.types) -ccontains $ty)})|Select-Object -First 1
        if($ef){$bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.fields|Add-Member -NotePropertyName $ef.name -NotePropertyValue 'XX_INVALID' -Force},'取值「XX_INVALID」','字段取值不在配置中'))}
    }
    if($chgs.Count){
        $bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'change'})[0];$c.fields=Obj @{};$c.title='';$c.attributes=Obj @{};$c.PSObject.Properties.Remove('upstream')},'均与基线','未变化条目进入 CR'))
        if($TypeField){
            $c0=$chgs[0];$bt=[string](@($s.baseline|Where-Object {$_.id -ceq $c0.target})[0].type);$ot=@($fields|Where-Object {$_.name -ceq $TypeField})[0].values|Where-Object {$_ -cne $bt}|Select-Object -First 1
            $bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'change'})[0];$c.fields|Add-Member -NotePropertyName $TypeField -NotePropertyValue $ot -Force},'不能修改','变更条目修改类型'))
        }
    }
    $refF=@($fields|Where-Object {$_.ref})
    $rc=@($r1.changes|Where-Object {$_.op -ne 'delete'}|Where-Object {$c=$_;$ty=if($TypeField){$tt=[string]$c.fields.$TypeField;if(!$tt){$tt=[string](@($s.baseline|Where-Object {$_.id -ceq $c.target})[0].type)};$tt}else{''};@($refF|Where-Object {!@($_.types|Where-Object {$_}).Count -or @($_.types) -ccontains $ty}).Count})|Select-Object -First 1
    if($rc){
        $rcKey=$rc.key;$rty=if($TypeField){$tt=[string]$rc.fields.$TypeField;if(!$tt){$tt=[string](@($s.baseline|Where-Object {$_.id -ceq $rc.target})[0].type)};$tt}else{''}
        $rf=@($refF|Where-Object {!@($_.types|Where-Object {$_}).Count -or @($_.types) -ccontains $rty})[0]
        $bad.Add(@({param($r)$c=@($r.changes|Where-Object {$_.key -ceq $rcKey})[0];$c.fields|Add-Member -NotePropertyName $rf.name -NotePropertyValue 'NOPE_REF_1' -Force},'不存在或已废止','引用字段指向不存在的条目'))
    }
    $un=@($r1.other|Where-Object {$_.kind -eq 'unchanged'})|Select-Object -First 1
    $targets=@($r1.changes|ForEach-Object target)
    if($un){
        $alt=@($s.baseline|Where-Object {!$_.obsolete -and $targets -cnotcontains $_.id -and $_.id -cne $un.target -and !@(@($_.upstream)|Where-Object {@($un.refs) -ccontains $_}).Count})|Select-Object -First 1
        if($alt){$altId=$alt.id;$bad.Add(@({param($r)$o=@($r.other|Where-Object {$_.kind -eq 'unchanged'})[0];$o.target=$altId},'未追溯','unchanged 的条目未追溯该上游条目'))}
    }
    $tr=@($s.baseline|Where-Object {!$_.obsolete -and $targets -cnotcontains $_.id -and @($_.upstream).Count})|Select-Object -First 1
    if($tr){$naId=@($tr.upstream)[0];$bad.Add(@({param($r)$r.other+=@(Obj @{kind='not_applicable';target='';why='自检构造';refs=@($naId)})},'请统一结论','不适用与追溯冲突'))}
    foreach($x in $bad){SetReply $ws 'r01' $src $x[0];MustFail {& $t export -Case $case} $x[1] $x[2]}
    SetReply $ws 'r01' $src $null
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*直接导入*') 'run 应自动导入已保存的 reply.json'
    $a=RunDir $ws 'r01'
    Same (R1Rows (Join-Path $a "CR_$($case)_r01.xlsx")) (R1Rows (ExFile 'r01' 'CR')) '第 1 轮 CR 表'
    Same (Rows (Join-Path $a "CR_$($case)_r01.xlsx") '追溯') (Rows (ExFile 'r01' 'CR') '追溯') '第 1 轮追溯页'
    Same (Rows (Join-Path $a "CR_$($case)_r01.xlsx") '概览' @('B')) (Rows (ExFile 'r01' 'CR') '概览' @('B')) '第 1 轮概览页的项目'
    if($hasPr){Same (Rows (Join-Path $a "PR_$($case)_r01.xlsx") 'PR' @('I','J','K')) (Rows (ExFile 'r01' 'PR') 'PR' @('I','J','K')) '第 1 轮 PR 表'}
    $o=@(& $t show -Case $case) -join "`n"
    Check ($o -like '*== CR 条目*' -and $o -like "*$($UpCol)：*") 'show 应列出 CR 条目及追溯'
    Check (@(& $t status -Case $case)[-1] -like '*r01*已完成*') 'status 输出不符'

    # 2. 续轮（续跑方式 A：在 PR 表填答复）；合入前的拦截；合入结果与示例一致
    if($rounds.Count -gt 1){
        MustFail {& $t merge -Case $case} '未决 PR' '有未决 PR 时合入'
        for($i=1;$i -lt $rounds.Count;$i++){
            $prev=$rounds[$i-1].Name;$run=$rounds[$i].Name
            $pf=ExFile $prev 'PR';if(Test-Path -LiteralPath $pf){[IO.File]::Copy($pf,(Join-Path (RunDir $ws $prev) "PR_$($case)_$prev.xlsx"),$true)}
            & $t pack -Case $case|Out-Null
            if($i -eq 1 -and $hasPr){Check (@((Snap $ws $run).pr_answers|Where-Object {$_.answer}).Count -ge 1) '未读取到 PR 答复'}
            SetReply $ws $run (Join-Path $exRuns "$run\reply.json") $null
            & $t export -Case $case|Out-Null
            if($i -lt $rounds.Count-1){Same (Rows (Join-Path (RunDir $ws $run) "CR_$($case)_$run.xlsx") 'CR') (Rows (ExFile $run 'CR') 'CR') "第 $run 轮 CR 表"}
        }
    }
    $b=RunDir $ws $last;$wsCr=Join-Path $b "CR_$($case)_$last.xlsx"
    Same (CrRows $wsCr) (CrRows $lastEx) "第 $last 轮 CR 表"
    Check (!(Test-Path -LiteralPath (Join-Path $b "PR_$($case)_$last.xlsx"))) '最后一轮应无未决 PR'
    MustFail {& $t merge -Case $case} '评审结论' '未审核就合入'
    [IO.File]::Copy($lastEx,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$r[0][(CL $IdCol)]='NOPE_ID_999'}
    MustFail {& $t merge -Case $case} '不可修改' '改动工具生成的列'
    $accRow={param($r)@($r|Where-Object {$_[(CL '评审结论')] -ceq '采纳' -and $_[(CL '操作')] -cne '废止'})[0]}
    [IO.File]::Copy($lastEx,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$x=& $accRow $r;$x[(CL $mainField)]+='（评审补充）'}
    MustFail {& $t merge -Case $case} '请选「修改后采纳」' '改动了草案却选「采纳」'
    [IO.File]::Copy($lastEx,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$x=& $accRow $r;$x[(CL $UpCol)]='NOPE_UP_999';$x[(CL '评审结论')]='修改后采纳';$x[(CL '评审意见')]='自检'}
    MustFail {& $t merge -Case $case} '不在' 'CR 表中的追溯条目不存在'
    [IO.File]::Copy($lastEx,$wsCr,$true)
    function PartText($path,$part){$z=OpenZip $path;try{$e=$z.GetEntry($part);$r=New-Object IO.StreamReader($e.Open());try{$r.ReadToEnd()}finally{$r.Dispose()}}finally{$z.Dispose()}}
    $cx=PartText $wsCr 'xl/worksheets/sheet2.xml'
    Check ($cx -like '*<sheetProtection sheet="1"*' -and $cx -match "<c r=`"$(CL $UpCol)2`" s=`"4`"" -and $cx -match "<c r=`"$(CL $IdCol)2`" s=`"2`"") 'CR 表应保护工具生成的列、解锁可编辑列'
    & $t merge -Case $case|Out-Null
    foreach($m in @(Get-ChildItem -LiteralPath (Join-Path $exRuns "$last\合入") -Filter '*.xlsx' -File|Where-Object {$_.Name -notlike '测试结果_*'})){
        Same (Rows (Join-Path $b "合入\$($m.Name)") $spec.sheet) (Rows $m.FullName $spec.sheet) "合入后的 $($m.Name)"
        Check (@(ReadSheets (Join-Path $b "合入\$($m.Name)") '填写说明').Count -gt 5) "合入后的 $($m.Name) 应保留「填写说明」页"
    }
    $md=[IO.File]::ReadAllText((Join-Path $b '合入\合入说明.md'),$enc)
    Check ($md -like "*合入说明｜$case $last*" -and (!$modKeys.Count -or $md -like '*## 评审修改*')) '合入说明应列出条目与评审改动'
    MustFail {& $t merge -Case $case} '已生成过合入结果' '重复合入'

    # 3. 测试类：测试结果记录表与测试报告
    if($isTest){
        $xn="测试结果_$($case)_$last.xlsx";$xf=Join-Path $b "合入\$xn";$xe=Join-Path $exRuns "$last\合入\$xn"
        Same (Rows $xf '测试结果' @('F','G','H','I','J','K')) (Rows $xe '测试结果' @('F','G','H','I','J','K')) '测试结果记录表（工具生成的列）'
        $bk="$xf.bak";[IO.File]::Copy($xf,$bk,$true)
        MustFail {& $t report -Case $case} '执行结果' '未填写执行结果就生成报告'
        EditSheet $xf '测试结果' {param($r)foreach($x in $r){$x['F']='通过';$x['J']='自检'};$r[0]['F']='失败'}
        MustFail {& $t report -Case $case} '实际结果' '失败但未填写实际结果'
        EditSheet $xf '测试结果' {param($r)$r[0]['G']='自检构造的失败'}
        $o=@(& $t report -Case $case) -join "`n"
        Check ($o -like '*结论「不通过」*') "有失败用例时测试报告结论应为不通过：$o"
        [IO.File]::Copy($xe,$xf,$true);[IO.File]::Delete($bk)
        & $t report -Case $case|Out-Null
        $rp="测试报告_$($case)_$last.xlsx"
        foreach($sh in '用例结果','上游覆盖'){Same (Rows (Join-Path $b "报告\$rp") $sh) (Rows (Join-Path $exRuns "$last\报告\$rp") $sh) "测试报告「$sh」页"}
        Check ((Overview (Join-Path $b "报告\$rp"))['结论'] -ceq (Overview (Join-Path $exRuns "$last\报告\$rp"))['结论']) '测试报告结论与示例不一致'
    }else{MustFail {& $t report -Case $case} '' '设计类步骤没有 report 动作'}
    [IO.Directory]::Delete((Join-Path $b '合入'),$true)
    $bf=@(Get-ChildItem -LiteralPath (Join-Path $ws 'examples\灯光雨刮示例\baseline') -Filter '*.xlsx')[0].FullName
    EditSheet $bf $spec.sheet {param($r)$x=@($r|Where-Object {$_['C']})[0];$x['B']=$x['B']+'（分析后被改动）'}
    MustFail {& $t merge -Case $case} '在本轮分析之后已被修改' '基线在本轮之后被修改'

    # 4. 续跑方式 B：不填答复，补充资料后续轮；无答复且输入未修订时不能关闭 PR
    if($hasPr){
        $ws=NewWs;$t=Tool $ws
        & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
        & $t pack -Case $case|Out-Null;SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') $null
        MustFail {& $t export -Case $case} '无答复且输入未修订' '无依据关闭 PR'
        $ws=NewWs;$t=Tool $ws
        & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
        [void][IO.Directory]::CreateDirectory((Join-Path $ws "input\$case"));PutText (Join-Path $ws "input\$case\补充说明.txt") '项目方补充说明（自检构造）：已按 PR 的建议选项处理。'
        & $t pack -Case $case|Out-Null
        Check (Snap $ws 'r02').inputs_revised '未识别到输入修订'
        $note=@((Snap $ws 'r02').sources|Where-Object file -CEQ '补充说明.txt')[0]
        SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') {param($r)foreach($x in $r.resolved){$x.refs+=@($note.ref);$x|Add-Member -NotePropertyName quote -NotePropertyValue $note.text}}
        MustFail {& $t export -Case $case} '关联的修订依据' '无关资料不能关闭未答问题'
        $extra=Join-Path $ws "input\$case\补充说明.txt"
        $answers=(LoadJson (Join-Path $exRuns 'r02\reply.json')).resolved
        PutText $extra ((@($answers|ForEach-Object {"$($_.key)：$($_.reason)"}) -join "`n"))
        [IO.File]::Delete((Join-Path (RunDir $ws 'r02') 'reply.json'))
        & $t run -Case $case|Out-Null
        $candidates=(Snap $ws 'r02').revised_clauses
        SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') {param($r)foreach($x in $r.resolved){$p=@($candidates|Where-Object {$_.key -ceq $x.key -and $_.text.Contains($x.key)})[0];$x.refs+=@($p.ref);$x|Add-Member -NotePropertyName quote -NotePropertyValue $p.text}}
        & $t export -Case $case|Out-Null
    }

    # 5. 上游 CR 未合入时拒绝；自动查找上游 CR 表；全量核对
    $upCr=@(Get-ChildItem -LiteralPath (Join-Path $ex "input\$case") -Recurse -Filter 'CR_*.xlsx' -File -ErrorAction SilentlyContinue)
    $upSpec=LoadJson (Join-Path $kit "common\steps\$($spec.upstream.format).json")
    $upCr=@($upCr|Where-Object {$_.Directory.Name -ceq $upSpec.dir})
    if($upCr.Count){
        $rel=$upCr[0].FullName.Substring($ex.Length+1)
        $idc=@(ReadSheets $upCr[0].FullName 'CR')[0].cells;$idL=@($idc.Keys|Where-Object {[string]$idc[$_] -ceq [string]$upSpec.cr_id_col})[0];$opL=@($idc.Keys|Where-Object {[string]$idc[$_] -ceq '操作'})[0]
        $ws=NewWs;$t=Tool $ws
        EditSheet (Join-Path $ws $rel) 'CR' {param($r)$r[0][$idL]='NOPE_UP_999'}
        MustFail {& $t pack -Case $case} '尚未合入' '上游 CR 表中的条目不在上游基线中'
        $ws=NewWs;$t=Tool $ws
        EditSheet (Join-Path $ws $rel) 'CR' {param($r)$x=@($r|Where-Object {$_[$opL] -cne '废止'})[0];$x[$opL]='废止'}
        MustFail {& $t pack -Case $case} '尚未废止' '上游 CR 表为废止但上游基线未废止'
        # 自动查找：input 中没有上游 CR 表时，按 cr_dir 在上游步骤的运行记录中找本 CR 最后一轮（须已合入）；
        # 有关联步骤时一并自动查找关联 CR 表，两者同名时按来源步骤分目录归档，不能互相覆盖
        $ws=NewWs -NoInput;$t=Tool $ws
        $fake=Join-Path (Split-Path $ws -Parent) "$($upSpec.dir)\runs";$fr=Join-Path $fake "$case\r03";[void][IO.Directory]::CreateDirectory($fr)
        [IO.File]::Copy($upCr[0].FullName,(Join-Path $fr "CR_$($case)_r03.xlsx"))
        SetConfig $ws {param($c)$c.upstream.cr_dir="../$($upSpec.dir)/runs"}
        $ctxCr=$null
        if($spec.context){
            $ctxSpec=LoadJson (Join-Path $kit "common\steps\$($spec.context.format).json")
            $ctxCr=@(Get-ChildItem -LiteralPath (Join-Path $ex "input\$case") -Recurse -Filter 'CR_*.xlsx' -File -ErrorAction SilentlyContinue|Where-Object {$_.Directory.Name -ceq $ctxSpec.dir})|Select-Object -First 1
        }
        if($ctxCr){
            $cr3=Join-Path (Split-Path $ws -Parent) "$($ctxSpec.dir)\runs\$case\r03";[void][IO.Directory]::CreateDirectory((Join-Path $cr3 '合入'))
            [IO.File]::Copy($ctxCr.FullName,(Join-Path $cr3 "CR_$($case)_r03.xlsx"))
            SetConfig $ws {param($c)$c.context.cr_dir="../$($ctxSpec.dir)/runs"}
        }
        MustFail {& $t pack -Case $case} '尚未合入' '上游最后一轮未合入时自动查找应拒绝'
        [void][IO.Directory]::CreateDirectory((Join-Path $fr '合入'))
        & $t pack -Case $case|Out-Null
        $s=Snap $ws 'r01';$arc=Join-Path (RunDir $ws 'r01') 'input\_上游CR';$upArc=Join-Path $arc "$($upSpec.step)\CR_$($case)_r03.xlsx"
        Check ($s.mode -ceq '增量' -and @($s.cr_tables|Where-Object {$_.auto}).Count -eq $(if($ctxCr){2}else{1}) -and @($s.up_items|Where-Object {$_.focus}).Count -ge @($exS.up_items|Where-Object {$_.focus -and $_.change.op -cne '关联变化'}).Count -and (Test-Path -LiteralPath $upArc) -and (FileHash $upArc) -ceq (FileHash $upCr[0].FullName)) '应自动找到上游 CR 表、按增量分析并归档'
        if($ctxCr){
            $ctxArc=Join-Path $arc "$($ctxSpec.step)\CR_$($case)_r03.xlsx"
            Check ((Test-Path -LiteralPath $ctxArc) -and (FileHash $ctxArc) -ceq (FileHash $ctxCr.FullName) -and @($s.cr_tables|Where-Object {$_.auto -and $_.kind -ceq 'context'}).Count -eq 1 -and @($s.up_items|Where-Object {$_.change.op -ceq '关联变化'}).Count -eq @($exS.up_items|Where-Object {$_.change.op -ceq '关联变化'}).Count) '自动查找的关联 CR 表应与示例一样带出关联变化，并与同名的上游 CR 表分别归档'
        }
    }
    $ws=NewWs -NoInput;$t=Tool $ws
    & $t pack -Case $case|Out-Null
    $s=Snap $ws 'r01';$tracedIds=@{};foreach($x in $s.baseline){if(!$x.obsolete){foreach($u in @($x.upstream)){$tracedIds[$u]=$true}}}
    $expect=@($s.up_items|Where-Object {!$_.nontrace -and (!$_.obsolete -or $tracedIds.ContainsKey($_.id))}).Count
    Check ($s.mode -ceq '全量' -and @($s.up_items|Where-Object {$_.focus}).Count -eq $expect) '全量核对应把范围内全部可追溯的上游条目列为 focus'

    # 5b. 废止与退回：以最后一轮的回复为基础（去掉对上一轮 PR 的关闭）增加一条废止；被引用的条目不能单独废止；退回的变更不写入新版基线
    $rl=LoadJson (Join-Path $exRuns "$last\reply.json");$rl.resolved=@()
    $tg=@($rl.changes|ForEach-Object target)
    $refd=@{};$refdCr=@{}
    foreach($x in $exS.baseline){if($x.obsolete){continue};$m=if($tg -ccontains $x.id){$refdCr}else{$refd};foreach($f in $refF){if(!@($f.types|Where-Object {$_}).Count -or @($f.types) -ccontains [string]$x.type){foreach($v in @(([string]$x.fields.($f.name)) -split '[、,，;；\s]+'|Where-Object {$_})){$m[$v]=$true}}}}
    foreach($c in $rl.changes){foreach($f in $refF){$v=$c.fields.($f.name);foreach($y in @(([string]$(if($v -is [array]){$v -join '、'}else{$v})) -split '[、,，;；\s]+'|Where-Object {$_})){$refdCr[$y]=$true}}}
    $mainCol=ColumnName (4+[array]::IndexOf(@($fields|ForEach-Object name),$mainField))
    $del=@($exS.baseline|Where-Object {!$_.obsolete -and $tg -cnotcontains $_.id -and !$refd.ContainsKey($_.id) -and !$refdCr.ContainsKey($_.id) -and @($_.upstream).Count})|Select-Object -First 1
    if($del){
        $ws=NewWs;$t=Tool $ws
        & $t pack -Case $case|Out-Null
        $dc=Obj @{key='C-SELFTEST-DEL';op='delete';module=$del.module;target=$del.id;chapter='';chapter_title='';title='';fields=(Obj @{});attributes=(Obj @{});why='自检构造：废止';impact='无';confidence='高';attention='';refs=@(@($del.upstream)[0])}
        # 另取一条变更，新标题本身含「 → 」（合入时不能被截断）；退回唯一追溯某上游条目的新增条目（合入说明应按审核后的结果列出追溯缺口）
        $chgKeys=@($rl.changes|Where-Object {$_.op -eq 'change'}|ForEach-Object key)
        $rejKey=$chgKeys|Select-Object -First 1;$tiKey=$chgKeys|Select-Object -Skip 1 -First 1;$newTi='自检构造 → 含箭头的新标题'
        $rjTarget=@($rl.changes|Where-Object {$_.key -ceq $rejKey}|ForEach-Object target)|Select-Object -First 1
        $gapAdd=$null;$gapUp=$null
        foreach($ad in @($rl.changes|Where-Object {$_.op -eq 'add' -and !$refdCr.ContainsKey($_.key)})){
            foreach($uu in @($ad.upstream)){
                if($gapAdd){break}
                $cnt=@($exS.baseline|Where-Object {!$_.obsolete -and $_.id -cne $del.id -and ($tg -cnotcontains $_.id -or $_.id -ceq $rjTarget) -and @($_.upstream) -ccontains $uu}).Count
                foreach($c in $rl.changes){
                    if($c.key -ceq $ad.key -or $c.key -ceq $rejKey -or $c.op -eq 'delete'){continue}
                    $cu=if($null -ne $c.upstream){@($c.upstream)}else{@(@($exS.baseline|Where-Object {$_.id -ceq $c.target})[0].upstream)}
                    if($cu -ccontains $uu){$cnt++}
                }
                if(!$cnt){$gapAdd=$ad.key;$gapUp=$uu}
            }
        }
        SetReply $ws 'r01' $rl {param($r)$r.changes+=@($dc);foreach($c in $r.changes){if($c.key -ceq $tiKey){$c|Add-Member -NotePropertyName title -NotePropertyValue $newTi -Force}}}
        & $t export -Case $case|Out-Null
        $f=Join-Path (RunDir $ws 'r01') "CR_$($case)_r01.xlsx"
        $rej=@(@($rejKey,$gapAdd)|Where-Object {$_})
        EditSheet $f 'CR' {param($r)foreach($x in $r){$x[(CL '评审结论')]=$(if($rej -ccontains [string]$x[(CL '条目键')]){'退回'}else{'采纳'});$x[(CL '评审人')]='自检'}}
        & $t merge -Case $case|Out-Null
        $row=@(ReadSheets (Join-Path (RunDir $ws 'r01') "合入\$([string]$del.file)") $spec.sheet|Where-Object {$_.cells['C'] -ceq $del.id})[0]
        Check ($row -and ([string]$row.cells[$mainCol]).StartsWith('【已废止】') -and [string]$row.cells[(ColumnName (5+$fields.Count))] -like "*$($case)：依据*") '废止条目合入后应保留 ID、加【已废止】前缀并追加来源'
        if($rejKey){
            $rj=@($rl.changes|Where-Object {$_.key -ceq $rejKey})[0];$orig=@($exS.baseline|Where-Object {$_.id -ceq $rj.target})[0]
            $mf=Join-Path (RunDir $ws 'r01') "合入\$([string]$orig.file)"
            if(Test-Path -LiteralPath $mf){$r2=@(ReadSheets $mf $spec.sheet|Where-Object {$_.cells['C'] -ceq $rj.target})[0];Check ([string]$r2.cells[$mainCol] -ceq [string]$orig.fields.$mainField -and [string]$r2.cells['B'] -ceq [string]$orig.title) '退回的变更不应写入新版基线'}
        }
        if($tiKey){
            $tc=@($rl.changes|Where-Object {$_.key -ceq $tiKey})[0];$to=@($exS.baseline|Where-Object {$_.id -ceq $tc.target})[0]
            $r4=@(ReadSheets (Join-Path (RunDir $ws 'r01') "合入\$([string]$to.file)") $spec.sheet|Where-Object {$_.cells['C'] -ceq $tc.target})[0]
            Check ($r4 -and [string]$r4.cells['B'] -ceq $newTi) "变更后的标题本身含「 → 」时，合入应完整保留（实际：$([string]$r4.cells['B'])）"
        }
        if($gapAdd){
            $md=[IO.File]::ReadAllText((Join-Path (RunDir $ws 'r01') '合入\合入说明.md'),$enc)
            $gl=[regex]::Match($md,'## 追溯缺口\s+[^：\n]*：([^。\n]*)。').Groups[1].Value
            Check (@($gl -split '、') -ccontains $gapUp) "退回唯一追溯 $gapUp 的新增条目 $gapAdd 后，合入说明应列出该追溯缺口"
        }
        if($isTest){Check (!@(ReadSheets (Join-Path (RunDir $ws 'r01') "合入\测试结果_$($case)_r01.xlsx") '测试结果'|Where-Object {$_.cells['A'] -ceq $del.id}).Count) '已废止的用例不应列入测试结果记录表'}
    }
    # 只被未修改的基线条目引用（不被本轮 CR 条目引用）的条目，单独废止时应报「引用了本轮废止的」
    $rt=@($exS.baseline|Where-Object {!$_.obsolete -and $refd.ContainsKey($_.id) -and !$refdCr.ContainsKey($_.id) -and $tg -cnotcontains $_.id})|Select-Object -First 1
    if($rt -and $refF.Count){
        $ws=NewWs;$t=Tool $ws
        & $t pack -Case $case|Out-Null
        $dc=Obj @{key='C-SELFTEST-DEL';op='delete';module=$rt.module;target=$rt.id;chapter='';chapter_title='';title='';fields=(Obj @{});attributes=(Obj @{});why='自检构造：废止被引用的条目';impact='无';confidence='高';attention='';refs=@($(if(@($rt.upstream).Count){@($rt.upstream)[0]}else{$focusIds[0]}))}
        SetReply $ws 'r01' $rl {param($r)$r.changes+=@($dc)}
        MustFail {& $t export -Case $case} '本轮废止' '被其他条目引用的条目单独废止'
    }
    # 6. 模板与格式：模板表头与导出一致；空白模板可直接作为基线；上游基线格式与位置检查
    Same (Rows (Join-Path $root 'templates\CR表_模板.xlsx') 'CR') @((Rows (ExFile 'r01' 'CR') 'CR')[0]) 'CR 表模板表头'
    if($hasPr){Same (Rows (Join-Path $root 'templates\PR表_模板.xlsx') 'PR') @((Rows (ExFile 'r01' 'PR') 'PR')[0]) 'PR 表模板表头'}
    if($isTest){Same (Rows (Join-Path $root 'templates\测试结果_模板.xlsx') '测试结果') @((Rows (Join-Path $exRuns "$last\合入\测试结果_$($case)_$last.xlsx") '测试结果')[0]) '测试结果模板表头'}
    $ws=NewWs -NoInput;$t=Tool $ws
    $bdir=Join-Path $ws 'examples\灯光雨刮示例\baseline'
    foreach($f in Get-ChildItem -LiteralPath $bdir -Filter '*.xlsx'){[IO.File]::Copy((Join-Path $root "templates\$($spec.baseline_template)"),$f.FullName,$true)}
    $hasAttr=@((LoadJson (Join-Path $ws 'config\project.json')).attributes).Count
    if($hasAttr){MustFail {& $t pack -Case $case} '缺少属性列' '配置了属性但基线没有属性列';SetConfig $ws {param($c)$c.attributes=@()}}
    & $t pack -Case $case|Out-Null
    Check (!@((Snap $ws 'r01').baseline).Count) '空白模板应读出 0 条'
    [IO.Directory]::Delete((RunDir $ws 'r01'),$true)
    $uf=@(Get-ChildItem -LiteralPath (Join-Path $ws 'examples\灯光雨刮示例\upstream') -Filter '*.xlsx')[0].FullName
    [IO.File]::Delete($uf);WriteBook $uf $upSpec.sheet @('ID','内容') @(20,40) @()
    MustFail {& $t pack -Case $case} '标准格式' '上游基线不是标准格式'
    [IO.File]::Delete($uf)
    MustFail {& $t pack -Case $case} '找不到' '上游基线缺失'
    Check (!(Test-Path -LiteralPath (Join-Path $ws 'runs\CR-DEMO-01\r01'))) '基线格式错误时不应生成轮次'

    # 7. 自动调用 AI 接口（本机模拟）：鉴权、接口暂不可用时重试、校验不通过时自动修正、未完成轮次自动留档重做
    $mock=Join-Path $tmp 'mock';[void][IO.Directory]::CreateDirectory($mock)
    $job=Start-Job -ScriptBlock $mockScript -ArgumentList $mock
    for($i=0;$i -lt 100 -and !(Test-Path -LiteralPath (Join-Path $mock 'port.txt'));$i++){Start-Sleep -Milliseconds 200}
    Check (Test-Path -LiteralPath (Join-Path $mock 'port.txt')) '模拟 AI 接口未能启动'
    $url="http://127.0.0.1:$([IO.File]::ReadAllText((Join-Path $mock 'port.txt')).Trim())/v1/chat/completions"
    $env:VSTEP_SELFTEST_KEY='k-selftest'
    PutText (Join-Path $mock 'full.json') ("以下是结果：`n``````json`n$(JsonText (LoadJson $src))`n``````")
    $bd=LoadJson $src;$bd.changes[0].PSObject.Properties.Remove('confidence');PutText (Join-Path $mock 'full.first.json') (JsonText $bd)
    PutText (Join-Path $mock 'mode.txt') 'flaky'
    function UseApi($ws,$split){SetConfig $ws {param($c)$c.ai.mode='api';$c.ai.url=$url;$c.ai.model='mock-model';$c.ai.api_key_env='VSTEP_SELFTEST_KEY';$c.ai.proxy='none';$c.ai.timeout_sec=60;$c.ai.split=$split}}
    $ws=NewWs;$t=Tool $ws;UseApi $ws 'never'
    & $t pack -Case $case|Out-Null
    & $t run -Case $case|Out-Null
    $a=RunDir $ws 'r01'
    Same (R1Rows (Join-Path $a "CR_$($case)_r01.xlsx")) (R1Rows (ExFile 'r01' 'CR')) '接口方式第 1 轮 CR 表'
    Check (@(Get-ChildItem -LiteralPath (Join-Path $ws "runs\$case\_未完成") -Directory).Count -eq 1) '未完成的轮次应移到 _未完成 留档'
    Check ((Test-Path -LiteralPath (Join-Path $a 'ai\main-0.error.txt')) -and (Test-Path -LiteralPath (Join-Path $a 'ai\main-1.txt'))) '自动修正过程未留档'
    Check ((Overview (Join-Path $a "CR_$($case)_r01.xlsx"))['生成方式'] -like '*mock-model*自动修正 1 次*') '概览页应注明模型与自动修正次数'
    $log=@([IO.File]::ReadAllLines((Join-Path $mock 'log.txt')))
    Check ($log.Count -eq 3 -and $log[0] -like '1 503*' -and $log[2] -like '3 200 stop 4 mock-model') "接口调用过程不符：$($log -join ' / ')"
    $env:VSTEP_SELFTEST_KEY='wrong'
    if($hasPr){[IO.File]::Copy((ExFile 'r01' 'PR'),(Join-Path $a "PR_$($case)_r01.xlsx"),$true)}
    MustFail {& $t run -Case $case} '401' '密钥错误'
    $env:VSTEP_SELFTEST_KEY='k-selftest'

    # 8. 输出被截断时按基线文档分组；所有分组都未认领的上游条目自动生成「待定」PR
    $cfgEx=LoadJson (Join-Path $ex 'config\project.json')
    $groups=[ordered]@{};foreach($m in $cfgEx.modules){$f=[IO.Path]::GetFileName([string]$m.baseline_file);if(!$groups.Contains($f)){$groups[$f]=@()};$groups[$f]+=$m.name}
    if($groups.Count -ge 2){
        $modOf=@{};foreach($x in $exS.baseline){$modOf[[string]$x.id]=[string]$x.module};$allMods=@($cfgEx.modules|ForEach-Object name)
        PutText (Join-Path $mock 'mode.txt') 'truncate';[IO.File]::Delete((Join-Path $mock 'log.txt'))
        $first=$true;foreach($g in $groups.Keys){PutText (Join-Path $mock "part-$g.json") (PartReply (LoadJson $src) $focusIds $groups[$g] $modOf $allMods $first);$first=$false}
        $ws=NewWs;$t=Tool $ws;UseApi $ws 'auto'
        & $t run -Case $case|Out-Null
        $a=RunDir $ws 'r01'
        Same (R1Rows (Join-Path $a "CR_$($case)_r01.xlsx")) (R1Rows (ExFile 'r01' 'CR')) '分组方式第 1 轮 CR 表'
        Check ((Overview (Join-Path $a "CR_$($case)_r01.xlsx"))['生成方式'] -like "*$($groups.Count) 组*") '概览页应注明分组处理'
        # 让一个分组什么都不认领：选它独自覆盖了某些上游条目的分组
        $cov=@{};$first=$true
        foreach($g in $groups.Keys){$cov[$g]=@(@((ConvertFrom-Json (PartReply (LoadJson $src) $focusIds $groups[$g] $modOf $allMods $first)).PSObject.Properties|Where-Object {$_.Name -in 'changes','questions','other'}|ForEach-Object {@($_.Value)}|Where-Object {$_ -and $_.kind -ne 'out_of_scope'})|ForEach-Object {@($_.refs)});$first=$false}
        $gd=@($groups.Keys|Where-Object {$g=$_;$others=@($groups.Keys|Where-Object {$_ -cne $g}|ForEach-Object {$cov[$_]});@($cov[$g]|Where-Object {$focusIds -ccontains $_ -and $others -cnotcontains $_}).Count})[0]
        if($gd){
            $first=$true;foreach($g in $groups.Keys){PutText (Join-Path $mock "part-$g.json") (PartReply (LoadJson $src) $focusIds $groups[$g] $modOf $allMods $first -Drop:($g -ceq $gd));$first=$false}
            $ws=NewWs;$t=Tool $ws;UseApi $ws 'always'
            & $t run -Case $case|Out-Null
            $pr=@(ReadSheets (Join-Path (RunDir $ws 'r01') "PR_$($case)_r01.xlsx") 'PR'|Select-Object -Skip 1)
            Check (@($pr|Where-Object {$_.cells['C'] -ceq 'Q-UNASSIGNED-UP' -and $_.cells['D'] -ceq '待定'}).Count -eq 1) '未被任何分组认领的上游条目应生成「待定」PR'
            # 续轮：第 1 组续答「待定」PR 时，仍未认领的条目并入该 PR；该 PR 关闭后仍未认领的条目用新编号提 PR；其答复同时告知其他分组
            $left0=@((LoadJson (Join-Path (RunDir $ws 'r01') 'meta\register.json')).questions|Where-Object {$_ -and $_.key -ceq 'Q-UNASSIGNED-UP'}|ForEach-Object {@($_.refs)})
            $keep=@($focusIds|Where-Object {$left0 -cnotcontains $_})|Select-Object -First 1
            if(!$keep -and $left0.Count -ge 2){$keep=$left0[0]}
            if($keep){
                function UnassignedRows($run){@(ReadSheets (Join-Path (RunDir $ws $run) "PR_$($case)_$run.xlsx") 'PR'|Select-Object -Skip 1|Where-Object {([string]$_.cells['C']).StartsWith('Q-UNASSIGNED-UP')})}
                WriteParts (LoadJson $src) $gd {param($pj)$pj.questions=@(@($pj.questions|Where-Object {$_})+@(Obj @{key='Q-UNASSIGNED-UP';module='待定';question='以下上游条目未被任何模块认领（自检构造：续答）';impact='这些上游条目本轮未处理';options='';refs=@($keep)}))}
                & $t run -Case $case|Out-Null
                $u=@(UnassignedRows 'r02')
                Check ($u.Count -eq 1 -and $u[0].cells['C'] -ceq 'Q-UNASSIGNED-UP' -and !@($left0|Where-Object {@(([string]$u[0].cells['G']) -split '；') -cnotcontains $_}).Count) "第 1 组续答「待定」PR 时，仍未认领的上游条目应并入该 PR（实际：$(@($u|ForEach-Object {"$($_.cells['C'])：$($_.cells['G'])"}) -join ' / ')；应含 $($left0 -join '、')）"
                $pf=Join-Path (RunDir $ws 'r02') "PR_$($case)_r02.xlsx";$ph=@{};$h0=@(ReadSheets $pf 'PR')[0];foreach($c in $h0.cells.Keys){$ph[[string]$h0.cells[$c]]=$c}
                $ans='C. 归入已有模块（自检构造）'
                EditSheet $pf 'PR' {param($r)foreach($x in $r){if($x[$ph['PR编号']] -ceq 'Q-UNASSIGNED-UP'){$x[$ph['项目方答复']]=$ans;$x[$ph['答复人']]='自检'}}}
                WriteParts (LoadJson $src) $gd {param($pj)$pj.resolved=@(Obj @{key='Q-UNASSIGNED-UP';reason='按答复处理（自检构造）';refs=@($left0)})}
                & $t run -Case $case|Out-Null
                $r3=RunDir $ws 'r03';$u=@(UnassignedRows 'r03')
                Check ($u.Count -eq 1 -and $u[0].cells['C'] -ceq 'Q-UNASSIGNED-UP-2' -and $u[0].cells['D'] -ceq '待定' -and @((LoadJson (Join-Path $r3 'meta\register.json')).resolved|Where-Object {$_ -and $_.key -ceq 'Q-UNASSIGNED-UP'}).Count -eq 1) '「待定」PR 关闭后仍未认领的上游条目应用新编号提 PR'
                Check (@(Get-ChildItem -LiteralPath (Join-Path $r3 'ai') -Filter 'part*-task.md'|Where-Object {$_.Name -cne 'part1-task.md' -and [IO.File]::ReadAllText($_.FullName,$enc).Contains($ans)}).Count -eq $groups.Count-1) '「待定」PR 的答复应告知其他分组'
            }
        }
        # 分组间条目键重复：后面分组的条目改名，本组引用字段中的该键同步改写（示例中有本组新增条目被按 key 引用时检查）
        $rl2=LoadJson (Join-Path $exRuns "$last\reply.json");$rl2.resolved=@()
        $gi=@{};$n=0;foreach($g in $groups.Keys){foreach($mn in $groups[$g]){$gi[$mn]=$n};$n++}
        $keyRefs=@{};foreach($c in $rl2.changes){foreach($f in $refF){foreach($y in @(([string]$c.fields.($f.name)) -split '[、,，;；\s]+'|Where-Object {$_})){if(!$keyRefs.ContainsKey($y)){$keyRefs[$y]=@()};$keyRefs[$y]+=,@($c,$f.name)}}}
        $pa=$null
        foreach($c in $rl2.changes){
            if($pa -or $c.op -ne 'add' -or $gi[$c.module] -lt 1 -or !$keyRefs.ContainsKey($c.key)){continue}
            if(!@($keyRefs[$c.key]|Where-Object {$gi[$_[0].module] -ne $gi[$c.module]}).Count){$pa=$c}
        }
        $c0=if($pa){@($rl2.changes|Where-Object {$gi[$_.module] -lt $gi[$pa.module] -and !$keyRefs.ContainsKey($_.key)})|Select-Object -First 1}
        if($c0){
            $rr=$keyRefs[$pa.key][0];$c0.key=$pa.key
            WriteParts $rl2 $null $null
            $ws=NewWs;$t=Tool $ws;UseApi $ws 'always'
            & $t run -Case $case|Out-Null
            $cr=@(ReadSheets (Join-Path (RunDir $ws 'r01') "CR_$($case)_r01.xlsx") 'CR'|Select-Object -Skip 1)
            $ra=@($cr|Where-Object {$_.cells[(CL '条目键')] -ceq "$($pa.key)-2"})[0];$rb=@($cr|Where-Object {$_.cells[(CL '条目键')] -ceq $rr[0].key})[0]
            Check ($ra -and $rb -and @(([string]$rb.cells[(CL $rr[1])]) -split '、') -ccontains [string]$ra.cells[(CL $IdCol)]) '分组间条目键重复时，改名后本组引用该键的字段应指向本组的新增条目'
        }
    }

    # 9. VS Code Copilot 技能文件（在仓库根目录 .github\skills 下；只复制了本步骤目录时跳过）
    $sk=Join-Path $kit ".github\skills\$($spec.skill)\SKILL.md"
    if(Test-Path -LiteralPath (Join-Path $kit '.github\skills')){
        Check (Test-Path -LiteralPath $sk) "缺少技能文件 .github\skills\$($spec.skill)\SKILL.md"
        $md=[IO.File]::ReadAllText($sk,$enc)
        $fm=[regex]::Match($md,'^---\r?\n(.*?)\r?\n---','Singleline').Groups[1].Value
        $nm=[regex]::Match($fm,'(?m)^name:\s*(\S+)\s*$').Groups[1].Value
        $ds=[regex]::Match($fm,"(?m)^description:\s*'(.*)'\s*$").Groups[1].Value
        Check ($nm -ceq $spec.skill -and $nm -cmatch '^[a-z0-9-]{1,64}$') '技能名称须与目录名一致，且只含小写字母、数字和连字符'
        Check ($ds.Length -gt 0 -and $ds.Length -le 1024) '技能说明须为 1–1024 个字符'
        foreach($m in [regex]::Matches($md,'\]\((\.\./[^)#]+)(#[^)]*)?\)')){Check (Test-Path -LiteralPath (Join-Path (Split-Path $sk) $m.Groups[1].Value)) "技能文件引用的文档不存在：$($m.Groups[1].Value)"}
    }

    "自检通过（$($spec.step) $($spec.title)）：示例 $($rounds.Count) 轮重放与合入结果一致$(if($isTest){'，测试结果记录表与测试报告一致'})；常见错误（遗漏上游条目、编造依据、追溯缺失或不存在、字段取值、引用、占位词、未变化条目、不适用冲突、token 不符等）均被拦截；未审核、改动工具列、改动草案却选「采纳」、基线已变化时拒绝合入；废止、退回与引用一致性正确；上游 CR 未合入时拒绝分析；自动查找上游 CR 表、全量核对、模板可用；模拟 AI 接口的鉴权、重试、自动修正与分组均可用。"
}finally{
    $env:VSTEP_SELFTEST_KEY=$null
    if($job){[IO.File]::WriteAllText((Join-Path $tmp 'mock\stop.txt'),'stop');$null=Wait-Job $job -Timeout 10;Remove-Job $job -Force -ErrorAction SilentlyContinue}
    if(Test-Path -LiteralPath $tmp){[IO.Directory]::Delete($tmp,$true)}
}
