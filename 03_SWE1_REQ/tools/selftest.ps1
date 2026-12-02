[CmdletBinding()]
param()
# 自检：在临时目录中重放 SWE.1 示例两轮并合入；检查增量与全量分析、追溯与废止一致性、常见错误拦截；
# 用本机模拟的 AI 接口检查自动运行（鉴权、重试、自动修正、分组、未认领的系统需求）。不修改当前工程，不访问外网。
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
. (Join-Path $root '..\common\OfficeXml.ps1')
. (Join-Path $root '..\common\Inputs.ps1')
. (Join-Path $root '..\common\AiClient.ps1')
$ex=Join-Path $root 'examples\灯光雨刮示例'
$exRuns=Join-Path $ex 'runs\CR-DEMO-01'
$case='CR-DEMO-01'
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('swe1-selftest-'+[guid]::NewGuid().ToString('N'))
$prH=@('CR编号','轮次','PR编号','模块','待澄清问题','影响范围','依据来源','建议选项（可空）','项目方答复','答复人','修订输入位置（可空）')
$crH=@('CR编号','轮次','条目键','操作','AI置信度','模块','基线文档','章节号','软件需求ID','需求标题','变更前内容','新增或变更后内容','变更前验收准则','验收准则','变更前上游需求','上游系统需求','需求属性','变更理由','影响分析','审核关注点','依据来源','评审结论','评审意见','评审人')
# CR 表列名 → 列字母
function CL($name){$i=[array]::IndexOf($crH,$name);if($i -lt 0){throw "CR 表没有「$name」列"};ColumnName ($i+1)}

function NewWs($inputDir){
    # 临时工作区：<临时目录>\<步骤目录名>，共用工具目录 common 放在同级
    $box=Join-Path $tmp ([guid]::NewGuid().ToString('N'));$ws=Join-Path $box (Split-Path $root -Leaf)
    [void][IO.Directory]::CreateDirectory($ws)
    Copy-Item -LiteralPath (Join-Path (Split-Path $root -Parent) 'common') -Destination $box -Recurse
    Copy-Item -LiteralPath (Join-Path $root 'swe1.ps1') -Destination $ws
    foreach($d in @('prompts')){Copy-Item -LiteralPath (Join-Path $root $d) -Destination $ws -Recurse}
    Get-ChildItem -LiteralPath (Join-Path $ws 'prompts\project') -File|Where-Object Name -ne '.gitkeep'|ForEach-Object {[IO.File]::Delete($_.FullName)}
    Copy-Item -Path (Join-Path $ex 'prompts\project\*') -Destination (Join-Path $ws 'prompts\project')
    Copy-Item -LiteralPath (Join-Path $ex 'config') -Destination $ws -Recurse
    if($inputDir){[void][IO.Directory]::CreateDirectory((Join-Path $ws 'input\CR-DEMO-01'));Copy-Item -Path (Join-Path $inputDir '*') -Destination (Join-Path $ws 'input\CR-DEMO-01')}
    # 示例配置的 upstream.dir、baseline_dir 为相对路径，在临时目录中按同样的相对位置放置系统需求基线与软件需求基线
    $wsb=Join-Path $ws 'examples\灯光雨刮示例';[void][IO.Directory]::CreateDirectory($wsb)
    foreach($d in 'upstream','baseline'){Copy-Item -LiteralPath (Join-Path $ex $d) -Destination $wsb -Recurse}
    $ws
}
function SetConfig($ws,[scriptblock]$edit){$p=Join-Path $ws 'config\project.json';$c=LoadJson $p;& $edit $c;PutText $p (JsonText $c)}
function Tool($ws){Join-Path $ws 'swe1.ps1'}
function RunDir($ws,$run){Join-Path $ws "runs\$case\$run"}
function Snap($ws,$run){LoadJson (Join-Path (RunDir $ws $run) 'meta\snapshot.json')}
function SetReply($ws,$run,$src,[scriptblock]$edit){
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws $run) 'task.md'),$enc)
    $r=if($src -is [string]){LoadJson $src}else{$src}
    $r|Add-Member -NotePropertyName token -NotePropertyValue ([regex]::Match($task,'## 本轮 token\s+([a-f0-9]{64})').Groups[1].Value) -Force
    if($edit){& $edit $r}
    PutText (Join-Path (RunDir $ws $run) 'reply.json') (JsonText $r)
}
function Rows($path,$sheet,[string[]]$skip=@()){
    @(ReadSheets $path $sheet|ForEach-Object {$c=$_.cells;(@($c.Keys|Where-Object {$skip -notcontains $_}|ForEach-Object {"$($_)=$($c[$_])"}) -join '|')})
}
function Overview($path){$o=@{};foreach($r in (ReadSheets $path '概览')){$o[[string]$r.cells['A']]=[string]$r.cells['B']};$o}
# 编辑 Excel 中某个工作表的数据行（保留表头和格式），$edit 收到「列字母 → 值」的行列表
function EditSheet($path,$sheet,[scriptblock]$edit){
    $rows=New-Object 'System.Collections.Generic.List[object]'
    foreach($r in (ReadSheets $path $sheet|Where-Object {$_.row -gt 1})){$o=[ordered]@{};foreach($k in $r.cells.Keys){$o[$k]=$r.cells[$k]};$rows.Add($o)}
    & $edit $rows
    $t="$path.new.xlsx";$null=RewriteSheet $path $t $sheet $rows;[IO.File]::Delete($path);[IO.File]::Move($t,$path)
}
function UpFile($ws,$file){Join-Path $ws "examples\灯光雨刮示例\upstream\$file"}
function BaseFile($ws,$file){Join-Path $ws "examples\灯光雨刮示例\baseline\$file"}
function Same($a,$b,$what){if(($a -join "`n") -cne ($b -join "`n")){throw "自检失败：$what 与示例不一致"}}
function Check($cond,$what){if(!$cond){throw "自检失败：$what"}}
function MustFail([scriptblock]$s,$like,$what){
    try{& $s|Out-Null}catch{if($_.Exception.Message -notlike "*$like*"){throw "自检失败：$what 的报错不符：$($_.Exception.Message)"};return}
    throw "自检失败：$what 应被拒绝"
}
function Obj($h){[pscustomobject]$h}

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
                $name=if($user.Contains('（软件需求基线文档 灯光管理_软件需求.xlsx）')){'part-lamp.json'}else{'part-wipe.json'}
                $content=[IO.File]::ReadAllText((Join-Path $dir $name),[Text.Encoding]::UTF8)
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
# 由示例回复生成分组子任务的回复：只保留本组模块的条目，本组未处理的 focus 系统需求标为 out_of_scope
function PartReply($reply,$focusIds,$mods,$prefix,[string[]]$dropKeys=@(),$extraResolved){
    $p=[ordered]@{token='';changes=@();questions=@();other=@();resolved=@();handoff="（模拟）$($mods -join '、') 分组完成。"}
    $covered=@{}
    function Take($o){foreach($r in $o.refs){$covered[$r]=$true};$o}
    foreach($c in $reply.changes){if($mods -contains $c.module -and $dropKeys -notcontains $c.key){$p.changes+=Take $c}}
    foreach($q in $reply.questions){if($mods -contains $q.module){$p.questions+=Take $q}}
    foreach($x in $reply.resolved){if(@($reply.changes|Where-Object {$_.why -like "*$($x.key)*" -and $mods -contains $_.module}).Count){$p.resolved+=$x}}
    foreach($x in @($extraResolved)){if($x){$p.resolved+=$x}}
    foreach($o in $reply.other){if($o.kind -eq 'unchanged' -and $o.target.StartsWith($prefix)){$p.other+=Take $o}}
    $rest=@($focusIds|Where-Object {!$covered.ContainsKey($_)})
    if($rest.Count){$p.other+=[pscustomobject]@{kind='out_of_scope';target='';why='由其他模块实现';refs=$rest}}
    JsonText $p
}

$job=$null;$oldKey=$env:SWE1_SELFTEST_KEY
try{
    [void][IO.Directory]::CreateDirectory($tmp)
    $r1Ex=Join-Path $exRuns 'r01\CR_CR-DEMO-01_r01.xlsx';$p1Ex=Join-Path $exRuns 'r01\PR_CR-DEMO-01_r01.xlsx';$r2Ex=Join-Path $exRuns 'r02\CR_CR-DEMO-01_r02.xlsx'
    $src=Join-Path $exRuns 'r01\reply.json';$src2=Join-Path $exRuns 'r02\reply.json'
    # 示例第 2 轮 CR 表已完成审核：比较时忽略评审列，以及「修改后采纳」条目被评审人改动的列
    $modKeys=@(ReadSheets $r2Ex 'CR'|Where-Object {$_.cells[(CL '评审结论')] -ceq '修改后采纳'}|ForEach-Object {[string]$_.cells[(CL '条目键')]})
    function CrRows($path,[string[]]$skip=@()){
        $rv=@(foreach($n in '评审结论','评审意见','评审人'){CL $n});$ed=@(foreach($n in '章节号','需求标题','新增或变更后内容','验收准则','上游系统需求','需求属性'){CL $n})
        @(ReadSheets $path 'CR'|ForEach-Object {$c=$_.cells;$sk=$rv+@($skip|ForEach-Object {CL $_});if($modKeys -contains [string]$c[(CL '条目键')]){$sk+=$ed};(@($c.Keys|Where-Object {$sk -notcontains $_}|ForEach-Object {"$($_)=$($c[$_])"}) -join '|')})
    }

    # 1. 人工方式重放示例（增量：依据 SYS.2 的 CR 表；续跑方式 A：在 PR 表填答复）及常见错误拦截
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*人工方式*task.md*') 'manual 模式下 run 应生成任务包并提示人工方式'
    $s=Snap $ws 'r01'
    Check ($s.mode -ceq '增量' -and @($s.system|Where-Object {$_.focus}).Count -eq 7 -and @($s.system).Count -eq 11 -and @($s.sources).Count -eq 15 -and @($s.baseline).Count -eq 8) '增量模式应只把 SYS.2 CR 表中变化的 7 条系统需求列为 focus'
    Check ([string](@($s.system|Where-Object {$_.id -ceq 'SYS_REQ_EXTL_002'})[0].change.before) -like '*100 ms*') '应带上 SYS.2 CR 表中的变更前内容'
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws 'r01') 'task.md'),$enc)
    $jt=[regex]::Match($task,'## 输入数据[\s\S]*?```json\r?\n([\s\S]*?)\r?\n```\s*$').Groups[1].Value
    $view=ConvertFrom-Json $jt
    Check (@($view.system_requirements).Count -eq 11 -and @($view.references).Count -eq 15 -and @($view.baseline).Count -eq 8 -and $jt -notmatch 'sha256|"row"|reserved') '任务中的输入数据应完整、紧凑且不含无关字段'
    Check ($task -like "*swe1.ps1 run -Case $case*") '任务开头的人工方式提示应带 CR 编号'
    MustFail {& $t export -Case $case} '请把 AI 返回的 JSON' '未保存 reply.json 就导出'
    $bad=@(
        @({param($r)$r.questions=@()},'未被处理','遗漏 focus 系统需求'),
        @({param($r)$r.changes[0].refs+=@('D09-R0001')},'不存在的依据','引用不存在的依据'),
        @({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.PSObject.Properties.Remove('upstream')},'须在 upstream 中给出','新增条目未给上游需求'),
        @({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.upstream=@('SYS_REQ_WIPE_099')},'不在系统需求基线','上游需求不存在'),
        @({param($r)$r.other[0].target='SW_REQ_LAMP_001'},'未追溯','unchanged 的软件需求未追溯该系统需求'),
        @({param($r)$c=$r.changes[0];$c.text='当 LowBeamDiagSts 持续为 Open 达 100 ms 时，中间层应置位近光灯开路故障标志 LowBeamOpenFault。';$c.criterion='使 LowBeamDiagSts 持续为 Open 100 ms，检查 LowBeamOpenFault 置位。'},'均与基线','未变化条目进入 CR'),
        @({param($r)$r.other+=@(Obj @{kind='not_applicable';target='';why='自检构造';refs=@('SYS_REQ_INTL_003')})},'请统一结论','不适用与追溯冲突'),
        @({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.attributes.'安全等级'='ASIL D'},'取值「ASIL D」','需求属性取值不在配置中'),
        @({param($r)$c=@($r.changes|Where-Object {$_.op -eq 'add'})[0];$c.text='当 PowerMode 为 OFF 时，中间层应在 TBD 后发送 DomeLampReq = Off。'},'占位词','需求正文含占位词'),
        @({param($r)$r.changes[0].PSObject.Properties.Remove('impact')},'impact','缺少影响分析'),
        @({param($r)$r.changes[0].target='SW_REQ_WIPE_001'},'前缀不符','变更目标与模块前缀不符'),
        @({param($r)$r.token='0'*64},'token','token 不符')
    )
    foreach($x in $bad){SetReply $ws 'r01' $src $x[0];MustFail {& $t export -Case $case} $x[1] $x[2]}
    SetReply $ws 'r01' $src $null
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*直接导入*') 'run 应自动导入已保存的 reply.json'
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '第 1 轮 CR 表'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') '追溯') (Rows $r1Ex '追溯') '第 1 轮追溯页'
    Same (Rows (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'PR' @('I','J','K')) (Rows $p1Ex 'PR' @('I','J','K')) '第 1 轮 PR 表'
    MustFail {& $t merge -Case $case} '未决 PR' '有未决 PR 时合入'
    $o=@(& $t show -Case $case) -join "`n"
    Check ($o -like '*SW_REQ_LAMP_006*' -and $o -like '*上游：SYS_REQ_INTL_003*' -and $o -like '*Q-WIPE-INT-KNOB*') 'show 应列出 CR 条目、上游需求与未决 PR'
    [IO.File]::Copy($p1Ex,(Join-Path $a 'PR_CR-DEMO-01_r01.xlsx'),$true)
    & $t pack -Case $case|Out-Null
    Check (@((Snap $ws 'r02').pr_answers|Where-Object {$_.answer}).Count -eq 1) '未读取到 PR 答复'
    SetReply $ws 'r02' $src2 $null
    & $t export -Case $case|Out-Null
    $b=RunDir $ws 'r02';$wsCr=Join-Path $b 'CR_CR-DEMO-01_r02.xlsx'
    Same (CrRows $wsCr) (CrRows $r2Ex) '第 2 轮 CR 表'
    Check (!(Test-Path -LiteralPath (Join-Path $b 'PR_CR-DEMO-01_r02.xlsx'))) '无未决问题时不应生成 PR 表'
    Check (@(& $t status -Case $case)[-1] -like '*r02*增量*CR 7 条*PR 0 个*') 'status 输出不符'
    Check ((@(& $t status) -join "`n") -like "*$case*2 轮*") '未指定 CR 编号时 status 应列出全部 CR'

    # 合入：未审核、改动工具生成的列、改动草案却选「采纳」、上游系统需求不合法、系统需求基线已变化时均被拒绝；审核完成后生成新版软件需求基线
    MustFail {& $t merge -Case $case} '评审结论' '未审核就合入'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$r[0][(CL '软件需求ID')]='SW_REQ_LAMP_099'}
    MustFail {& $t merge -Case $case} '不可修改' '改动工具生成的列'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$x=@($r|Where-Object {$_[(CL '评审结论')] -ceq '采纳'})[0];$x[(CL '验收准则')]+='（评审补充）'}
    MustFail {& $t merge -Case $case} '请选「修改后采纳」' '改动了草案却选「采纳」'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$x=@($r|Where-Object {$_[(CL '评审结论')] -ceq '采纳'})[0];$x[(CL '上游系统需求')]='SYS_REQ_WIPE_099';$x[(CL '评审结论')]='修改后采纳';$x[(CL '评审意见')]='自检'}
    MustFail {& $t merge -Case $case} '不在系统需求基线' 'CR 表中的上游系统需求不存在'
    [IO.File]::Copy($r2Ex,$wsCr,$true)
    function PartText($path,$part){$z=OpenZip $path;try{$e=$z.GetEntry($part);$r=New-Object IO.StreamReader($e.Open());try{$r.ReadToEnd()}finally{$r.Dispose()}}finally{$z.Dispose()}}
    $cx=PartText $wsCr 'xl/worksheets/sheet2.xml'
    Check ($cx -like '*<sheetProtection sheet="1"*' -and $cx -match "<c r=`"$(CL '上游系统需求')2`" s=`"4`"" -and $cx -match "<c r=`"$(CL '软件需求ID')2`" s=`"2`"") 'CR 表应保护工具生成的列、解锁评审列'
    & $t merge -Case $case|Out-Null
    foreach($n in '灯光管理_软件需求.xlsx','雨刮管理_软件需求.xlsx'){
        $m=Join-Path $b "合入\$n"
        Same (Rows $m '软件需求') (Rows (Join-Path $exRuns "r02\合入\$n") '软件需求') "合入后的 $n"
        Check (@(ReadSheets $m '填写说明').Count -gt 5) "合入后的 $n 应保留「填写说明」页"
    }
    $md=[IO.File]::ReadAllText((Join-Path $b '合入\合入说明.md'),$enc)
    Check ($md -like '*## 评审修改*' -and $md -like '*| SW_REQ_WIPE_006 | 新增 | SYS_REQ_WIPE_006 |*') '合入说明应列出上游系统需求与评审改动'
    MustFail {& $t merge -Case $case} '已生成过合入结果' '重复合入'
    [IO.Directory]::Delete((Join-Path $b '合入'),$true)
    EditSheet (UpFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r[2]['E']='系统需求在分析之后被改动'}
    MustFail {& $t merge -Case $case} '在本轮分析之后已被修改' '系统需求基线在本轮之后被修改'

    # 2. 续跑方式 B：不填答复，换上修订后的参考资料（接口信号清单 V1.3）
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    Get-ChildItem -LiteralPath (Join-Path $ws 'input\CR-DEMO-01') -File|ForEach-Object {[IO.File]::Delete($_.FullName)}
    Copy-Item -Path (Join-Path $ex 'input-修订后\CR-DEMO-01\*') -Destination (Join-Path $ws 'input\CR-DEMO-01')
    & $t pack -Case $case|Out-Null
    Check (Snap $ws 'r02').inputs_revised '未识别到输入修订'
    SetReply $ws 'r02' $src2 {param($r)foreach($x in $r.resolved){$x.reason='依据修订后的接口信号清单 V1.3（新增 WiperIntKnobPos）关闭。';$x.refs+=@('D01-R0016');$x|Add-Member -NotePropertyName quote -NotePropertyValue '信号名：WiperIntKnobPos'}}
    & $t export -Case $case|Out-Null
    Same (CrRows (Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx') @('依据来源')) (CrRows $r2Ex @('依据来源')) '方式 B 的第 2 轮 CR 表'

    # 3. 无依据关闭 PR、SYS.2 的 CR 尚未合入需求库时拒绝；追溯缺口与不适用的提示
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    & $t pack -Case $case|Out-Null;SetReply $ws 'r02' $src2 $null
    MustFail {& $t export -Case $case} '无答复且输入未修订' '无依据关闭 PR'
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    EditSheet (Join-Path $ws 'input\CR-DEMO-01\CR_CR-DEMO-01_r02.xlsx') 'CR' {param($r)$r[0][(ColumnName 9)]='SYS_REQ_EXTL_099'}
    MustFail {& $t pack -Case $case} '尚未合入需求库' 'SYS.2 CR 表中的系统需求不在基线中'
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    EditSheet (Join-Path $ws 'input\CR-DEMO-01\CR_CR-DEMO-01_r02.xlsx') 'CR' {param($r)$r[0][(ColumnName 4)]='废止'}
    MustFail {& $t pack -Case $case} '尚未废止' 'SYS.2 CR 表为废止但基线未废止'
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    EditSheet (BaseFile $ws '雨刮管理_软件需求.xlsx') '软件需求' {param($r)$r.RemoveAt(3)}
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    Check ((Overview (Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx'))['追溯缺口'] -like '*SYS_REQ_WIPE_002*') '概览页应列出没有软件需求追溯的系统需求'
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    EditSheet (BaseFile $ws '雨刮管理_软件需求.xlsx') '软件需求' {param($r)$r.RemoveAt(3)}
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src {param($r)$r.other+=@(Obj @{kind='not_applicable';target='';why='高速刮刷由雨刮电机模块直接处理（自检构造）';refs=@('SYS_REQ_WIPE_002')})};& $t export -Case $case|Out-Null
    $ov=Overview (Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx')
    Check ($ov['不适用'] -like '*SYS_REQ_WIPE_002*' -and $ov['追溯缺口'] -ceq '无') "判为不适用的系统需求应列出且不计入追溯缺口：$($ov['不适用']) / $($ov['追溯缺口'])"

    # 3b. 自动查找 SYS.2 的 CR 表：input 中没有时，按 upstream.cr_dir 使用 SYS.2 最后一轮的 CR 表（须已合入）
    $ws=NewWs $null;$t=Tool $ws
    $fr=Join-Path (Split-Path $ws -Parent) "01_SYS2_REQ\runs\$case\r02";[void][IO.Directory]::CreateDirectory($fr)
    [IO.File]::Copy((Join-Path $ex 'input\CR-DEMO-01\CR_CR-DEMO-01_r02.xlsx'),(Join-Path $fr "CR_$($case)_r02.xlsx"))
    SetConfig $ws {param($c)$c.upstream|Add-Member -NotePropertyName cr_dir -NotePropertyValue '../01_SYS2_REQ/runs' -Force}
    MustFail {& $t pack -Case $case} '尚未合入' 'SYS.2 最后一轮未合入时自动查找应拒绝'
    [void][IO.Directory]::CreateDirectory((Join-Path $fr '合入'))
    & $t pack -Case $case|Out-Null
    $s=Snap $ws 'r01'
    Check ($s.mode -ceq '增量' -and @($s.system|Where-Object {$_.focus}).Count -eq 7 -and @($s.cr_tables)[0].name -like 'SYS.2：runs*' -and (Test-Path -LiteralPath (Join-Path (RunDir $ws 'r01') "input\_上游CR\SYS.2\CR_$($case)_r02.xlsx"))) '应自动找到 SYS.2 的 CR 表、按增量分析并归档'
    # 4. 全量核对：不放 SYS.2 CR 表时核对范围内全部系统需求；系统需求废止后，追溯它的软件需求须废止或调整上游需求
    $ws=NewWs $null;$t=Tool $ws
    foreach($n in '灯光管理_软件需求.xlsx','雨刮管理_软件需求.xlsx'){[IO.File]::Copy((Join-Path $exRuns "r02\合入\$n"),(BaseFile $ws $n),$true)}
    EditSheet (UpFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$x=@($r|Where-Object {$_['C'] -ceq 'SYS_REQ_WIPE_002'})[0];$x['D']='【已废止】'+$x['D']}
    & $t pack -Case $case|Out-Null
    $s=Snap $ws 'r01'
    Check ($s.mode -ceq '全量' -and @($s.system|Where-Object {$_.focus}).Count -eq 11 -and @($s.sources).Count -eq 0) '全量核对应把范围内全部系统需求（含仍被追溯的已废止需求）列为 focus'
    $map=@(foreach($n in '灯光管理_软件需求.xlsx','雨刮管理_软件需求.xlsx'){ReadSheets (BaseFile $ws $n) '软件需求'|Where-Object {$_.row -gt 1 -and $_.cells['C']}|ForEach-Object {,@([string]$_.cells['C'],[string]$_.cells['F'])}})
    $full=[ordered]@{changes=@();questions=@();other=@(foreach($m in $map){Obj @{kind='unchanged';target=$m[0];why='已满足（自检构造）';refs=@($m[1])}});resolved=@();handoff='全量核对（自检构造）'}
    SetReply $ws 'r01' (Obj $full) $null
    MustFail {& $t export -Case $case} '已废止，追溯它的软件需求 SW_REQ_WIPE_002' '系统需求废止后追溯它的软件需求未处理'
    $full.other=@($full.other|Where-Object {$_.target -cne 'SW_REQ_WIPE_002'})
    $full.changes=@(Obj @{key='C-WIPE-HIGH-DEL';op='delete';module='雨刮管理';target='SW_REQ_WIPE_002';why='SYS_REQ_WIPE_002 已废止';impact='高速刮刷请求取消，WiperMotorReq 不再输出 High';confidence='高';attention='';refs=@('SYS_REQ_WIPE_002')})
    SetReply $ws 'r01' (Obj $full) $null;& $t export -Case $case|Out-Null
    $f=Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx'
    $ov=Overview $f
    Check ($ov['分析范围'] -like '全量核对*11 条*' -and $ov['CR 条目'] -like '*废止 1*' -and $ov['追溯缺口'] -ceq '无') "全量核对的概览不符：$($ov['分析范围']) / $($ov['CR 条目'])"
    EditSheet $f 'CR' {param($r)foreach($x in $r){$x[(CL '评审结论')]='采纳';$x[(CL '评审人')]='自检'}}
    & $t merge -Case $case|Out-Null
    $wr=@(ReadSheets (Join-Path (RunDir $ws 'r01') '合入\雨刮管理_软件需求.xlsx') '软件需求'|Where-Object {$_.cells['C'] -ceq 'SW_REQ_WIPE_002'})[0]
    Check ($wr.cells['D'] -like '【已废止】*' -and $wr.cells['F'] -ceq 'SYS_REQ_WIPE_002' -and $wr.cells['G'] -like '*CR-DEMO-01：依据 SYS_REQ_WIPE_002*') '废止条目合入后应保留 ID 与上游需求、加前缀并追加来源'

    # 5. 模板与格式：模板表头与导出一致；空白模板可直接作为软件需求基线；系统需求基线格式与位置检查
    Same (Rows (Join-Path $root 'templates\CR表_模板.xlsx') 'CR') @((Rows $r1Ex 'CR')[0]) 'CR 表模板表头'
    Same (Rows (Join-Path $root 'templates\PR表_模板.xlsx') 'PR') @((Rows $p1Ex 'PR')[0]) 'PR 表模板表头'
    $ws=NewWs $null;$t=Tool $ws
    foreach($n in '灯光管理_软件需求.xlsx','雨刮管理_软件需求.xlsx'){[IO.File]::Copy((Join-Path $root 'templates\软件需求基线_模板.xlsx'),(BaseFile $ws $n),$true)}
    MustFail {& $t pack -Case $case} '缺少需求属性列' '配置了需求属性但基线没有属性列'
    SetConfig $ws {param($c)$c.attributes=@()}
    & $t pack -Case $case|Out-Null
    $s=Snap $ws 'r01'
    Check (!@($s.baseline).Count -and @($s.baselines).Count -eq 2 -and @($s.system|Where-Object {$_.focus}).Count -eq 11) '空白模板应读出 2 份文档、0 条软件需求，全量核对 11 条系统需求'
    [IO.Directory]::Delete((RunDir $ws 'r01'),$true)
    $f=UpFile $ws '雨刮_系统需求.xlsx';[IO.File]::Delete($f);WriteBook $f '系统需求' @('需求ID','需求内容') @(20,40) @()
    MustFail {& $t pack -Case $case} '不是 SYS.2 标准格式' '系统需求基线不是标准格式'
    [IO.File]::Delete($f)
    MustFail {& $t pack -Case $case} '找不到系统需求基线' '系统需求基线缺失'
    $ws=NewWs $null;$t=Tool $ws
    $f=BaseFile $ws '雨刮管理_软件需求.xlsx';[IO.File]::Copy((Join-Path (Split-Path $root -Parent) '01_SYS2_REQ\templates\系统需求基线_模板.xlsx'),$f,$true)
    if(Test-Path -LiteralPath $f){MustFail {& $t pack -Case $case} '中找不到工作表' '软件需求基线不是标准格式'}
    Check (!(Test-Path -LiteralPath (Join-Path $ws 'runs'))) '基线格式错误时不应生成轮次'

    # 6. 自动调用 AI 接口（本机模拟）：鉴权、接口暂不可用时重试、校验不通过时自动修正、未完成轮次自动留档重做
    $mock=Join-Path $tmp 'mock';[void][IO.Directory]::CreateDirectory($mock)
    $job=Start-Job -ScriptBlock $mockScript -ArgumentList $mock
    for($i=0;$i -lt 100 -and !(Test-Path -LiteralPath (Join-Path $mock 'port.txt'));$i++){Start-Sleep -Milliseconds 200}
    Check (Test-Path -LiteralPath (Join-Path $mock 'port.txt')) '模拟 AI 接口未能启动'
    $url="http://127.0.0.1:$([IO.File]::ReadAllText((Join-Path $mock 'port.txt')).Trim())/v1/chat/completions"
    $env:SWE1_SELFTEST_KEY='k-selftest'
    PutText (Join-Path $mock 'full.json') ("以下是结果：`n``````json`n$(JsonText (LoadJson $src))`n``````")
    $bad=LoadJson $src;$bad.changes[0].PSObject.Properties.Remove('confidence');PutText (Join-Path $mock 'full.first.json') (JsonText $bad)
    PutText (Join-Path $mock 'mode.txt') 'flaky'
    function UseApi($ws,$split){SetConfig $ws {param($c)$c.ai.mode='api';$c.ai.url=$url;$c.ai.model='mock-model';$c.ai.api_key_env='SWE1_SELFTEST_KEY';$c.ai.proxy='none';$c.ai.timeout_sec=60;$c.ai.split=$split}}
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;UseApi $ws 'never'
    & $t pack -Case $case|Out-Null
    & $t run -Case $case|Out-Null
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '接口方式第 1 轮 CR 表'
    Same (Rows (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'PR' @('I','J','K')) (Rows $p1Ex 'PR' @('I','J','K')) '接口方式第 1 轮 PR 表'
    Check (@(Get-ChildItem -LiteralPath (Join-Path $ws "runs\$case\_未完成") -Directory).Count -eq 1) '未完成的轮次应移到 _未完成 留档'
    Check ((Test-Path -LiteralPath (Join-Path $a 'ai\main-0.error.txt')) -and (Test-Path -LiteralPath (Join-Path $a 'ai\main-1.txt'))) '自动修正过程未留档'
    $ov=Overview (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx')
    Check ($ov['生成方式'] -like '*mock-model*自动修正 1 次*' -and $ov['AI 置信度'] -ceq '高 4，中 2，低 0') "概览页内容不符：$($ov['生成方式'])"
    $log=@([IO.File]::ReadAllLines((Join-Path $mock 'log.txt')))
    Check ($log.Count -eq 3 -and $log[0] -like '1 503*' -and $log[2] -like '3 200 stop 4 mock-model') "接口调用过程不符：$($log -join ' / ')"
    $env:SWE1_SELFTEST_KEY='wrong'
    [IO.File]::Copy($p1Ex,(Join-Path $a 'PR_CR-DEMO-01_r01.xlsx'),$true)
    MustFail {& $t run -Case $case} '401' '密钥错误'
    $env:SWE1_SELFTEST_KEY='k-selftest'

    # 7. 输出被截断时自动改为按软件需求基线文档分组；所有分组都未认领的系统需求自动生成「待定」PR
    PutText (Join-Path $mock 'mode.txt') 'truncate';[IO.File]::Delete((Join-Path $mock 'log.txt'))
    $focusIds=@((LoadJson (Join-Path $exRuns 'r01\meta\snapshot.json')).system|Where-Object {$_.focus}|ForEach-Object id)
    PutText (Join-Path $mock 'part-lamp.json') (PartReply (LoadJson $src) $focusIds @('灯光管理') 'SW_REQ_LAMP_')
    PutText (Join-Path $mock 'part-wipe.json') (PartReply (LoadJson $src) $focusIds @('雨刮管理') 'SW_REQ_WIPE_')
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;UseApi $ws 'auto'
    & $t run -Case $case|Out-Null
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '分组方式第 1 轮 CR 表'
    Check ((Overview (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx'))['生成方式'] -like '*2 组*') '概览页应注明分组处理'
    Check (Test-Path -LiteralPath (Join-Path $a 'ai\part2-task.md')) '分组子任务未留档'
    PutText (Join-Path $mock 'part-lamp.json') (PartReply (LoadJson $src) $focusIds @('灯光管理') 'SW_REQ_LAMP_' @('C-LAMP-DOME-TIMEOUT'))
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;UseApi $ws 'always'
    & $t run -Case $case|Out-Null
    $pr=@(ReadSheets (Join-Path (RunDir $ws 'r01') 'PR_CR-DEMO-01_r01.xlsx') 'PR'|Select-Object -Skip 1)
    $un=@($pr|Where-Object {$_.cells['C'] -ceq 'Q-UNASSIGNED-SYS'})
    Check ($pr.Count -eq 2 -and $un.Count -eq 1 -and $un[0].cells['D'] -ceq '待定' -and $un[0].cells['G'] -ceq 'SYS_REQ_INTL_003') '未被任何分组认领的系统需求应生成「待定」PR'
    # 第 2 轮：「待定」PR 关闭后仍未认领的系统需求用新编号提 PR（不与已关闭的 PR 重号）；其答复同时告知其他分组
    $ans='C. 归入灯光管理（自检构造）'
    EditSheet (Join-Path (RunDir $ws 'r01') 'PR_CR-DEMO-01_r01.xlsx') 'PR' {param($r)foreach($x in $r){if($x['C'] -ceq 'Q-UNASSIGNED-SYS'){$x['I']=$ans;$x['J']='自检'}}}
    PutText (Join-Path $mock 'part-lamp.json') (PartReply (LoadJson $src) $focusIds @('灯光管理') 'SW_REQ_LAMP_' @('C-LAMP-DOME-TIMEOUT') (Obj @{key='Q-UNASSIGNED-SYS';reason='按答复处理（自检构造）';refs=@('SYS_REQ_INTL_003')}))
    & $t run -Case $case|Out-Null
    $un=@(ReadSheets (Join-Path (RunDir $ws 'r02') 'PR_CR-DEMO-01_r02.xlsx') 'PR'|Select-Object -Skip 1|Where-Object {([string]$_.cells['C']).StartsWith('Q-UNASSIGNED-SYS')})
    Check ($un.Count -eq 1 -and $un[0].cells['C'] -ceq 'Q-UNASSIGNED-SYS-2' -and $un[0].cells['G'] -ceq 'SYS_REQ_INTL_003') '「待定」PR 关闭后仍未认领的系统需求应用新编号提 PR'
    Check ([IO.File]::ReadAllText((Join-Path (RunDir $ws 'r02') 'ai\part2-task.md'),$enc).Contains($ans)) '「待定」PR 的答复应告知其他分组'

    # 8. VS Code Copilot 技能文件（在仓库根目录 .github\skills 下；只复制了本步骤目录时跳过）
    $sk=Join-Path (Split-Path $root -Parent) '.github\skills\swe1-req\SKILL.md'
    if(Test-Path -LiteralPath $sk){
        $md=[IO.File]::ReadAllText($sk,$enc)
        $fm=[regex]::Match($md,'^---\r?\n(.*?)\r?\n---','Singleline').Groups[1].Value
        $nm=[regex]::Match($fm,'(?m)^name:\s*(\S+)\s*$').Groups[1].Value
        $ds=[regex]::Match($fm,"(?m)^description:\s*'(.*)'\s*$").Groups[1].Value
        Check ($nm -ceq 'swe1-req' -and $nm -cmatch '^[a-z0-9-]{1,64}$') '技能名称须与目录名一致，且只含小写字母、数字和连字符'
        Check ($ds.Length -gt 0 -and $ds.Length -le 1024) '技能说明须为 1–1024 个字符'
        foreach($m in [regex]::Matches($md,'\]\((\.\./[^)]+)\)')){Check (Test-Path -LiteralPath (Join-Path (Split-Path $sk) $m.Groups[1].Value)) "技能文件引用的文档不存在：$($m.Groups[1].Value)"}
    }

    '自检通过：示例两轮重放一致（增量分析，续跑方式 A、B）；全量核对可用；人工方式与 AI 接口方式（含鉴权、重试、自动修正、截断后分组、未认领的系统需求自动提 PR）均可用；遗漏系统需求、编造依据、上游需求缺失或不存在、未追溯却判为已满足、不适用与追溯冲突、未变化条目、属性取值、占位词、影响分析、token 不符、无依据关闭 PR 等均被拦截；SYS.2 的 CR 未合入需求库时拒绝分析；自动查找 SYS.2 的 CR 表可用；系统需求废止后追溯它的软件需求须同步处理；追溯缺口与不适用在概览页列出；合入生成的新版软件需求基线与示例一致（含上游需求、需求属性、废止），未审核、改动工具生成的列、改动草案却选「采纳」、上游需求不合法、基线已变化、有未决 PR 时拒绝合入；CR 表带工作表保护；模板、基线格式检查有效；show、status 与 Copilot 技能文件格式正确。'
}finally{
    $env:SWE1_SELFTEST_KEY=$oldKey
    if($job){[IO.File]::WriteAllText((Join-Path $tmp 'mock\stop.txt'),'stop');$null=Wait-Job $job -Timeout 10;Remove-Job $job -Force -ErrorAction SilentlyContinue}
    if(Test-Path -LiteralPath $tmp){[IO.Directory]::Delete($tmp,$true)}
}
