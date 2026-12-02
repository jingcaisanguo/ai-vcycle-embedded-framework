[CmdletBinding()]
param()
# 自检：在临时目录中重放示例两轮；用本机模拟的 AI 接口检查自动运行（鉴权、重试、自动修正、截断后分组、无法归入模块的内容）；
# 检查各种客户输入格式的读取与常见错误拦截。不修改当前工程，不访问外网。
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
. (Join-Path $root '..\common\OfficeXml.ps1')
. (Join-Path $root '..\common\Inputs.ps1')
. (Join-Path $root '..\common\AiClient.ps1')
$ex=Join-Path $root 'examples\灯光雨刮示例'
$exRuns=Join-Path $ex 'runs\CR-DEMO-01'
$case='CR-DEMO-01'
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('sys2-selftest-'+[guid]::NewGuid().ToString('N'))
$prH=@('CR编号','轮次','PR编号','模块','待澄清问题','影响范围','客户来源与位置','建议选项（可空）','项目方答复','答复人','修订输入位置（可空）')
$crH=@('CR编号','轮次','条目键','操作','AI置信度','模块','基线文档','章节号','系统需求ID','需求标题','变更前内容','新增或变更后内容','变更前验收准则','验收准则','需求属性','变更理由','影响分析','审核关注点','客户来源与位置','评审结论','评审意见','评审人')
# CR 表列名 → 列字母
function CL($name){$i=[array]::IndexOf($crH,$name);if($i -lt 0){throw "CR 表没有「$name」列"};ColumnName ($i+1)}

function NewWs($customerDir){
    # 临时工作区：<临时目录>\<步骤目录名>，共用工具目录 common 放在同级
    $box=Join-Path $tmp ([guid]::NewGuid().ToString('N'));$ws=Join-Path $box (Split-Path $root -Leaf)
    [void][IO.Directory]::CreateDirectory($ws)
    Copy-Item -LiteralPath (Join-Path (Split-Path $root -Parent) 'common') -Destination $box -Recurse
    Copy-Item -LiteralPath (Join-Path $root 'sys2.ps1') -Destination $ws
    foreach($d in @('prompts')){Copy-Item -LiteralPath (Join-Path $root $d) -Destination $ws -Recurse}
    Get-ChildItem -LiteralPath (Join-Path $ws 'prompts\project') -File|Where-Object Name -ne '.gitkeep'|ForEach-Object {[IO.File]::Delete($_.FullName)}
    Copy-Item -Path (Join-Path $ex 'prompts\project\*') -Destination (Join-Path $ws 'prompts\project')
    Copy-Item -LiteralPath (Join-Path $ex 'config') -Destination $ws -Recurse
    [void][IO.Directory]::CreateDirectory((Join-Path $ws 'input\CR-DEMO-01'))
    Copy-Item -Path (Join-Path $customerDir '*') -Destination (Join-Path $ws 'input\CR-DEMO-01')
    # 示例配置的 baseline_dir 为相对路径，在临时目录中按同样的相对位置放置基线文档
    $wsb=Join-Path $ws 'examples\灯光雨刮示例';[void][IO.Directory]::CreateDirectory($wsb)
    Copy-Item -LiteralPath (Join-Path $ex 'baseline') -Destination $wsb -Recurse
    $ws
}
function SetConfig($ws,[scriptblock]$edit){$p=Join-Path $ws 'config\project.json';$c=LoadJson $p;& $edit $c;PutText $p (JsonText $c)}
function Tool($ws){Join-Path $ws 'sys2.ps1'}
function RunDir($ws,$run){Join-Path $ws "runs\$case\$run"}
function SetReply($ws,$run,$src,[scriptblock]$edit){
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws $run) 'task.md'),$enc)
    $r=LoadJson $src
    $r.token=[regex]::Match($task,'## 本轮 token\s+([a-f0-9]{64})').Groups[1].Value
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
    $tmp="$path.new.xlsx";$null=RewriteSheet $path $tmp $sheet $rows;[IO.File]::Delete($path);[IO.File]::Move($tmp,$path)
}
function BaseFile($ws,$file){Join-Path $ws "examples\灯光雨刮示例\baseline\$file"}
function Same($a,$b,$what){if(($a -join "`n") -cne ($b -join "`n")){throw "自检失败：$what 与示例不一致"}}
function Check($cond,$what){if(!$cond){throw "自检失败：$what"}}
function MustFail([scriptblock]$s,$like,$what){
    try{& $s|Out-Null}catch{if($_.Exception.Message -notlike "*$like*"){throw "自检失败：$what 的报错不符：$($_.Exception.Message)"};return}
    throw "自检失败：$what 应被拒绝"
}
# 模拟项目方在 PR 表中作答：$answers 为 PR编号 → @(答复, 答复人, 修订输入位置)
function AnswerPR($file,$answers){
    $rows=@(foreach($row in (ReadSheets $file 'PR'|Select-Object -Skip 1)){
        $a=$answers[[string]$row.cells['C']];if(!$a){$a=@('','','')}
        ,(@(foreach($c in 'A','B','C','D','E','F','G','H'){[string]$row.cells[$c]})+$a)
    })
    [IO.File]::Delete($file);WriteBook $file 'PR' $prH @(16,8,22,10,50,40,44,40,48,16,30) $rows
}
function NewZip($path,$parts){$z=[IO.Compression.ZipFile]::Open($path,[IO.Compression.ZipArchiveMode]::Create);try{foreach($k in $parts.Keys){ZipText $z $k $parts[$k]}}finally{$z.Dispose()}}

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
                $name=if($user.Contains('（基线文档 灯光_系统需求.xlsx）')){'part-light.json'}else{'part-wipe.json'}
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
# 由示例回复生成分组子任务的回复：只保留本组模块的条目，其余段落标为 out_of_scope
function PartReply($reply,$allRefs,$mods,$first,$dropRefs,$extraResolved){
    $p=[ordered]@{token='';changes=@();questions=@();other=@();resolved=@();handoff="（模拟）$($mods -join '、') 分组完成。"}
    $prefix=@{'外灯'='SYS_REQ_EXTL_';'内灯'='SYS_REQ_INTL_';'雨刮'='SYS_REQ_WIPE_'}
    $covered=@{}
    function Take($o){foreach($r in $o.refs){$covered[$r]=$true};$o}
    foreach($c in $reply.changes){if($mods -contains $c.module){$p.changes+=Take $c}}
    foreach($q in $reply.questions){if($mods -contains $q.module){$p.questions+=Take $q}}
    foreach($x in $reply.resolved){$m=@($reply.changes|Where-Object {$_.why -like "*$($x.key)*"})[0].module;if(!$m){$m='雨刮'};if($mods -contains $m){$p.resolved+=Take $x}}
    foreach($x in @($extraResolved)){if($x){$p.resolved+=Take $x}}
    foreach($o in $reply.other){
        if($o.kind -eq 'context' -and $first){$refs=@($o.refs|Where-Object {$dropRefs -notcontains $_});if($refs.Count){$p.other+=Take ([pscustomobject]@{kind='context';target='';why=$o.why;refs=$refs})}}
        elseif($o.kind -eq 'unchanged' -and @($mods|Where-Object {$o.target.StartsWith($prefix[$_])}).Count){$p.other+=Take $o}
    }
    $rest=@($allRefs|Where-Object {!$covered.ContainsKey($_)})
    if($rest.Count){$p.other+=[pscustomobject]@{kind='out_of_scope';target='';why='属于其他模块';refs=$rest}}
    JsonText $p
}

$job=$null;$oldKey=$env:SYS2_SELFTEST_KEY
try{
    [void][IO.Directory]::CreateDirectory($tmp)
    $r1Ex=Join-Path $exRuns 'r01\CR_CR-DEMO-01_r01.xlsx';$p1Ex=Join-Path $exRuns 'r01\PR_CR-DEMO-01_r01.xlsx';$r2Ex=Join-Path $exRuns 'r02\CR_CR-DEMO-01_r02.xlsx'
    $exAnswers=@{};foreach($row in (ReadSheets $p1Ex 'PR'|Select-Object -Skip 1)){$exAnswers[[string]$row.cells['C']]=@([string]$row.cells['I'],[string]$row.cells['J'],[string]$row.cells['K'])}
    # 示例第 2 轮 CR 表已完成审核：比较时忽略评审列，以及「修改后采纳」条目被评审人改动的正文
    $modKeys=@(ReadSheets $r2Ex 'CR'|Where-Object {$_.cells[(CL '评审结论')] -ceq '修改后采纳'}|ForEach-Object {[string]$_.cells[(CL '条目键')]})
    function CrRows($path,[string[]]$skip=@()){
        $rv=@(foreach($n in '评审结论','评审意见','评审人'){CL $n});$ed=@(foreach($n in '章节号','需求标题','新增或变更后内容','验收准则','需求属性'){CL $n})
        @(ReadSheets $path 'CR'|ForEach-Object {$c=$_.cells;$sk=$rv+@($skip|ForEach-Object {CL $_});if($modKeys -contains [string]$c[(CL '条目键')]){$sk+=$ed};(@($c.Keys|Where-Object {$sk -notcontains $_}|ForEach-Object {"$($_)=$($c[$_])"}) -join '|')})
    }

    # 1. 人工方式重放示例（续跑方式 A：在 PR 表填答复）及常见错误拦截；基线带项目自定义列 I（G、H 为需求属性列），合入时应原样保留
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    foreach($n in '灯光_系统需求.xlsx','雨刮_系统需求.xlsx'){EditSheet (BaseFile $ws $n) '系统需求' {param($r)foreach($x in $r){if($x['C']){$x['I']='QM'}}}}
    # 其他 CR 的资料放在各自目录中，不应混入本 CR
    $od=Join-Path $ws 'input\CR-OTHER';[void][IO.Directory]::CreateDirectory($od);[IO.File]::WriteAllText((Join-Path $od '其他CR.txt'),'其他 CR 的资料',$enc)
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*人工方式*task.md*') 'manual 模式下 run 应生成任务包并提示人工方式'
    Check (@((LoadJson (Join-Path (RunDir $ws 'r01') 'meta\snapshot.json')).sources).Count -eq 19) '只应读取本 CR 目录 input\CR-DEMO-01 中的资料'
    # 发给 AI 的输入数据：紧凑、可解析，不含文件指纹等无关字段
    $task=[IO.File]::ReadAllText((Join-Path (RunDir $ws 'r01') 'task.md'),$enc)
    $jt=[regex]::Match($task,'## 输入数据[\s\S]*?```json\r?\n([\s\S]*?)\r?\n```\s*$').Groups[1].Value
    $view=ConvertFrom-Json $jt
    Check (@($view.sources).Count -eq 19 -and @($view.baseline).Count -eq 7 -and $jt -notmatch 'sha256|"row"|baseline_dir|reserved') '任务中的输入数据应完整、紧凑且不含无关字段'
    Check ($jt.Length*2 -lt [IO.File]::ReadAllText((Join-Path (RunDir $ws 'r01') 'meta\snapshot.json'),$enc).Length) '任务中的输入数据应明显小于快照'
    Check ($task -like "*sys2.ps1 run -Case $case*") '任务开头的人工方式提示应带 CR 编号'
    MustFail {& $t export -Case $case} '请把 AI 返回的 JSON' '未保存 reply.json 就导出'
    MustFail {& $t pack -Case $case} '尚未完成' '上一轮未完成就打包'
    $src=Join-Path $exRuns 'r01\reply.json'
    SetReply $ws 'r01' $src {param($r)$r.changes[0].refs+=@('D09-P0001')}
    MustFail {& $t export -Case $case} '不存在的客户来源' '引用不存在的来源'
    SetReply $ws 'r01' $src {param($r)$r.other=@($r.other|Select-Object -Skip 1)}
    MustFail {& $t export -Case $case} '未被处理' '遗漏客户来源'
    $c0=(LoadJson $src).changes[0];$b0=@((LoadJson (Join-Path (RunDir $ws 'r01') 'meta\snapshot.json')).baseline|Where-Object {$_.id -ceq $c0.target})[0]
    SetReply $ws 'r01' $src {param($r)$r.changes[0].text=$b0.text;$r.changes[0].criterion=$b0.criterion;$r.changes[0].title=''}
    MustFail {& $t export -Case $case} '均与基线' '未变化条目进入 CR'
    SetReply $ws 'r01' $src {param($r)$r.token='0'*64}
    MustFail {& $t export -Case $case} 'token' 'token 不符'
    SetReply $ws 'r01' $src {param($r)$r.changes[1].chapter='9.9'}
    MustFail {& $t export -Case $case} '不在基线文档' '新增条目使用不存在的章节'
    SetReply $ws 'r01' $src {param($r)$r.changes[1].chapter=''}
    MustFail {& $t export -Case $case} '所属章节' '新增条目未填章节'
    SetReply $ws 'r01' $src {param($r)$r.changes[1].title=''}
    MustFail {& $t export -Case $case} '需求标题' '新增条目未填标题'
    SetReply $ws 'r01' $src {param($r)$r.changes[0].chapter='1.1'}
    MustFail {& $t export -Case $case} '不调整章节' '变更条目擅自调整章节'
    SetReply $ws 'r01' $src {param($r)$r.changes[0].confidence='很高'}
    MustFail {& $t export -Case $case} 'confidence' '置信度取值不规范'
    SetReply $ws 'r01' $src {param($r)$r.other[0].kind='out_of_scope'}
    MustFail {& $t export -Case $case} 'out_of_scope' '整体分析中使用 out_of_scope'
    Check (@((LoadJson (Join-Path (RunDir $ws 'r01') 'meta\snapshot.json')).baselines|ForEach-Object {$_.chapters}|Where-Object {$_}).Count -eq 8) '未读取到两份基线文档的章节'
    SetReply $ws 'r01' $src $null
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*直接导入*') 'run 应自动导入已保存的 reply.json'
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '第 1 轮 CR 表'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') '追溯') (Rows $r1Ex '追溯') '第 1 轮追溯页'
    Same (Rows (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'PR' @('I','J','K')) (Rows $p1Ex 'PR' @('I','J','K')) '第 1 轮 PR 表'
    Check (Test-Path -LiteralPath (Join-Path $a 'input\03_客户邮件_补充说明.txt')) '本轮客户输入未归档'
    MustFail {& $t merge -Case $case} '未决 PR' '有未决 PR 时合入'
    $o=@(& $t show -Case $case) -join "`n"
    Check ($o -like '*SYS_REQ_WIPE_004*' -and $o -like '*Q-INTL-OFF-TIMEOUT*' -and $o -like '*建议选项*') 'show 应列出 CR 条目与未决 PR'
    [IO.File]::Copy($p1Ex,(Join-Path $a 'PR_CR-DEMO-01_r01.xlsx'),$true)
    & $t pack -Case $case|Out-Null
    Check (@((LoadJson (Join-Path (RunDir $ws 'r02') 'meta\snapshot.json')).pr_answers|Where-Object {$_.answer}).Count -eq 2) '未读取到 PR 答复'
    SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') $null
    & $t export -Case $case|Out-Null
    $b=RunDir $ws 'r02';$wsCr=Join-Path $b 'CR_CR-DEMO-01_r02.xlsx'
    Same (CrRows $wsCr) (CrRows $r2Ex) '第 2 轮 CR 表'
    Check (!(Test-Path -LiteralPath (Join-Path $b 'PR_CR-DEMO-01_r02.xlsx'))) '无未决问题时不应生成 PR 表'
    # CR 表与 PR 表带工作表保护：只有可编辑列解锁
    function PartText($path,$part){$z=OpenZip $path;try{$e=$z.GetEntry($part);$r=New-Object IO.StreamReader($e.Open());try{$r.ReadToEnd()}finally{$r.Dispose()}}finally{$z.Dispose()}}
    $cx=PartText $wsCr 'xl/worksheets/sheet2.xml';$px=PartText (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'xl/worksheets/sheet1.xml'
    Check ($cx -like '*<sheetProtection sheet="1"*' -and $cx -match "<c r=`"$(CL '评审结论')2`" s=`"4`"" -and $cx -match "<c r=`"$(CL '系统需求ID')2`" s=`"2`"") 'CR 表应保护工具生成的列、解锁评审列'
    Check ($px -like '*<sheetProtection sheet="1"*' -and $px -match '<c r="I2" s="4"' -and $px -match '<c r="E2" s="2"') 'PR 表应保护问题列、解锁答复列'
    Check (@(& $t status -Case $case)[-1] -like '*r02*CR 7 条*PR 0 个*') 'status 输出不符'
    Check ((@(& $t status) -join "`n") -like "*$case*2 轮*") '未指定 CR 编号时 status 应列出全部 CR'

    # 合入：未审核、改动工具生成的列、修改后采纳无说明均被拒绝；审核完成后生成新版基线，自定义列与其他工作表保留
    MustFail {& $t merge -Case $case} '评审结论' '未审核就合入'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$r[0][(CL '系统需求ID')]='SYS_REQ_EXTL_099'}
    MustFail {& $t merge -Case $case} '不可修改' '改动工具生成的列'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)foreach($x in $r){if($x[(CL '评审结论')] -ceq '修改后采纳'){$x.Remove((CL '评审意见'))}}}
    MustFail {& $t merge -Case $case} '评审意见' '修改后采纳未说明修改内容'
    [IO.File]::Copy($r2Ex,$wsCr,$true);EditSheet $wsCr 'CR' {param($r)$x=@($r|Where-Object {$_[(CL '评审结论')] -ceq '采纳'})[0];$x[(CL '验收准则')]+='（评审补充）'}
    MustFail {& $t merge -Case $case} '请选「修改后采纳」' '改动了草案却选「采纳」'
    [IO.File]::Copy($r2Ex,$wsCr,$true)
    & $t merge -Case $case|Out-Null
    $md=[IO.File]::ReadAllText((Join-Path $b '合入\合入说明.md'),$enc)
    Check ($md -like '*## 评审修改*' -and $md -like '*新增或变更后内容：「*」→「*') '合入说明应列出评审人对草案的改动'
    foreach($n in '灯光_系统需求.xlsx','雨刮_系统需求.xlsx'){
        $m=Join-Path $b "合入\$n"
        Same (Rows $m '系统需求' @('I')) (Rows (Join-Path $exRuns "r02\合入\$n") '系统需求' @('I')) "合入后的 $n"
        Check (@(ReadSheets $m '填写说明').Count -gt 5) "合入后的 $n 应保留「填写说明」页"
    }
    $g=@(ReadSheets (Join-Path $b '合入\雨刮_系统需求.xlsx') '系统需求')
    Check ((@($g|Where-Object {$_.cells['C'] -ceq 'SYS_REQ_WIPE_001'})[0].cells['I'] -ceq 'QM') -and !(@($g|Where-Object {$_.cells['C'] -ceq 'SYS_REQ_WIPE_004'})[0].cells.Contains('I'))) '合入时应保留项目自定义列（原有行保留，新增行为空）'
    Check (Test-Path -LiteralPath (Join-Path $b '合入\合入说明.md')) '未生成合入说明'
    MustFail {& $t merge -Case $case} '已生成过合入结果' '重复合入'
    Check (@(& $t status -Case $case)[-1] -like '*已生成合入*') 'status 应显示已合入'
    [IO.Directory]::Delete((Join-Path $b '合入'),$true)
    EditSheet (BaseFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r[2]['E']='基线在本轮之后被改动'}
    MustFail {& $t merge -Case $case} '已被修改' '基线在本轮之后被修改'

    # 2. 续跑方式 B：不填答复，直接替换为修订后的客户输入
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    Get-ChildItem -LiteralPath (Join-Path $ws 'input\CR-DEMO-01') -File|ForEach-Object {[IO.File]::Delete($_.FullName)}
    Copy-Item -Path (Join-Path $ex 'input-修订后\CR-DEMO-01\*') -Destination (Join-Path $ws 'input\CR-DEMO-01')
    & $t pack -Case $case|Out-Null
    Check (LoadJson (Join-Path (RunDir $ws 'r02') 'meta\snapshot.json')).inputs_revised '未识别到输入修订'
    SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') {param($r)foreach($x in $r.resolved){$x.reason='依据修订后的客户输入（CN-012 V1.1／CN-013 V1.1）关闭。';$quote=if($x.key -ceq 'Q-WIPE-INTERVAL'){'1 档 8 s、2 档 6 s、3 档 4 s、4 档 2 s'}else{'顶灯持续点亮 10 min 后应自动熄灭'};$x|Add-Member -NotePropertyName quote -NotePropertyValue $quote}}
    & $t export -Case $case|Out-Null
    Same (CrRows (Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx') @('客户来源与位置')) (CrRows $r2Ex @('客户来源与位置')) '方式 B 的第 2 轮 CR 表'

    # 3. 既无答复也未修订输入时，不允许关闭 PR
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    & $t pack -Case $case|Out-Null;SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') $null
    MustFail {& $t export -Case $case} '无答复且输入未修订' '无依据关闭 PR'

    # 3b. 只调整验收准则的变更：允许进入 CR，自动注明，并列出变更前的验收准则
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src {param($r)$r.changes[0].text=$b0.text};& $t export -Case $case|Out-Null
    $row=@(ReadSheets (Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx') 'CR'|Where-Object {$_.cells[(CL '条目键')] -ceq $c0.key})[0]
    Check ($row.cells[(CL '审核关注点')] -like '正文未变，仅调整验收准则*' -and $row.cells[(CL '变更前验收准则')] -ceq $b0.criterion -and $row.cells[(CL '验收准则')] -ceq $c0.criterion) "只调整验收准则的变更应进入 CR 并自动注明：$($row.cells[(CL '审核关注点')])"

    # 3c. 旧版工具生成的轮次：不能直接合入；未完成的旧版轮次由 run 自动留档并按新版重做
    function OldTool($dir){$f=Join-Path $dir 'meta\snapshot.json';$j=LoadJson $f;$j.tool='SYS2-v6';PutText $f (JsonText $j)}
    OldTool (RunDir $ws 'r01')
    MustFail {& $t merge -Case $case} '旧版工具' '合入旧版工具生成的轮次'
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;OldTool (RunDir $ws 'r01')
    MustFail {& $t export -Case $case} '旧版工具' '导入旧版任务包的回复'
    $o=@(& $t run -Case $case) -join "`n"
    Check ($o -like '*旧版工具*' -and (LoadJson (Join-Path (RunDir $ws 'r01') 'meta\snapshot.json')).tool -ne 'SYS2-v6' -and @(Get-ChildItem -LiteralPath (Join-Path $ws "runs\$case\_未完成") -Directory).Count -eq 1) "run 应把旧版未完成轮次留档并按新版重做：$o"

    # 4. 模板表头与导出表头一致
    Same (Rows (Join-Path $root 'templates\CR表_模板.xlsx') 'CR') @((Rows $r1Ex 'CR')[0]) 'CR 表模板表头'
    Same (Rows (Join-Path $root 'templates\PR表_模板.xlsx') 'PR') @((Rows $p1Ex 'PR')[0]) 'PR 表模板表头'

    # 5. 基线放在固定位置（绝对路径）：空白模板可直接使用；文档缺失时报错；文档正被其他程序打开时仍可读取
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    $fixed=Join-Path $tmp '需求库\SYS';[void][IO.Directory]::CreateDirectory($fixed)
    foreach($n in '灯光_系统需求.xlsx','雨刮_系统需求.xlsx'){[IO.File]::Copy((Join-Path $root 'templates\系统需求基线_模板.xlsx'),(Join-Path $fixed $n),$true)}
    SetConfig $ws {param($c)$c.baseline_dir=$fixed}
    MustFail {& $t pack -Case $case} '缺少需求属性列' '配置了需求属性但基线没有属性列'
    SetConfig $ws {param($c)$c.attributes=@()}
    $lock=[IO.File]::Open((Join-Path $fixed '灯光_系统需求.xlsx'),'Open','ReadWrite','Read')
    try{& $t pack -Case $case|Out-Null}finally{$lock.Dispose()}
    $s=LoadJson (Join-Path (RunDir $ws 'r01') 'meta\snapshot.json')
    Check (!@($s.baseline).Count -and !@($s.baselines|ForEach-Object {$_.chapters}|Where-Object {$_}).Count -and @($s.baselines).Count -eq 2) '空白基线模板应读出 2 份文档、0 条需求、0 个章节'
    [IO.Directory]::Delete((RunDir $ws 'r01'),$true)
    [IO.File]::Delete((Join-Path $fixed '雨刮_系统需求.xlsx'))
    MustFail {& $t pack -Case $case} '找不到模块「雨刮」的基线文档' '基线文档缺失'

    # 5b. 基线标准格式的结构检查
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    function Restore{Copy-Item -Path (Join-Path $ex 'baseline\*') -Destination (Join-Path $ws 'examples\灯光雨刮示例\baseline') -Force}
    EditSheet (BaseFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r[5]['A']='1.1'}
    MustFail {& $t pack -Case $case} '上方最近的章节标题行' '需求行章节号与所在章节不一致'
    Restore;EditSheet (BaseFile $ws '灯光_系统需求.xlsx') '系统需求' {param($r)$r[2]['C']='SYS_REQ_WIPE_009'}
    MustFail {& $t pack -Case $case} '本文档所属模块的前缀' '需求ID 与文档所属模块不符'
    Restore;EditSheet (BaseFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r.Add([ordered]@{A='1.3.1';B='后雨刮'})}
    MustFail {& $t pack -Case $case} '上级章节' '章节缺少上级章节'
    Restore;EditSheet (BaseFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r[1]['A']='1.a'}
    MustFail {& $t pack -Case $case} '格式不对' '章节号格式不对'
    Restore;$f=BaseFile $ws '雨刮_系统需求.xlsx';[IO.File]::Delete($f);WriteBook $f '系统需求' @('需求ID','需求内容') @(20,40) @()
    MustFail {& $t pack -Case $case} '不是标准格式' '基线表头不是标准格式'
    Check (!(Test-Path -LiteralPath (Join-Path $ws 'runs'))) '基线格式错误时不应生成轮次'

    # 5c. 并行 CR 的需求 ID：其他 CR 已分配的候选 ID 被预留；本 CR 的 ID 被其他 CR 合入占用后，续轮自动改分配并注明
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    $od=Join-Path $ws 'runs\CR-OTHER\r01\meta';[void][IO.Directory]::CreateDirectory($od)
    PutText (Join-Path $od 'register.json') (JsonText ([ordered]@{case='CR-OTHER';run='r01';allocations=@([ordered]@{key='K-OTHER';id='SYS_REQ_WIPE_004';module='雨刮'})}))
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    $ids=@(ReadSheets (Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx') 'CR'|ForEach-Object {[string]$_.cells[(CL '系统需求ID')]})
    Check (($ids -contains 'SYS_REQ_WIPE_005') -and ($ids -contains 'SYS_REQ_WIPE_006') -and ($ids -notcontains 'SYS_REQ_WIPE_004')) "应跳过其他 CR 已分配的 SYS_REQ_WIPE_004：$($ids -join ',')"
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null;SetReply $ws 'r01' $src $null;& $t export -Case $case|Out-Null
    [IO.File]::Copy($p1Ex,(Join-Path (RunDir $ws 'r01') 'PR_CR-DEMO-01_r01.xlsx'),$true)
    EditSheet (BaseFile $ws '雨刮_系统需求.xlsx') '系统需求' {param($r)$r.Add([ordered]@{A='1.2';B='其他 CR 已合入';C='SYS_REQ_WIPE_004';D='当……时，系统应……'})}
    & $t pack -Case $case|Out-Null;SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') $null;& $t export -Case $case|Out-Null
    $row=@(ReadSheets (Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx') 'CR'|Where-Object {$_.cells[(CL '条目键')] -ceq 'C-WIPE-WASH-WIPE'})[0]
    $rid=$row.cells[(CL '系统需求ID')];$ratt=$row.cells[(CL '审核关注点')]
    Check ($rid -ceq 'SYS_REQ_WIPE_006' -and $ratt -like '*由 SYS_REQ_WIPE_004 改为 SYS_REQ_WIPE_006*') "已被基线占用的 ID 应自动改分配并注明：$rid $ratt"
    Check ((Overview (Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx'))['ID 调整'] -like '*SYS_REQ_WIPE_006*') '概览页应列出 ID 调整'

    # 5d. 废止、新建章节、需求属性、客户条款号、影响分析、占位词与措辞检查；合入后废止条目保留 ID、新章节插入正确位置
    function Extra($r){
        $r.changes+=[pscustomobject][ordered]@{key='C-WIPE-HIGH-DEL';op='delete';module='雨刮';target='SYS_REQ_WIPE_002';chapter='';chapter_title='';title='';text='';criterion='';attributes=(New-Object psobject);why='客户取消高速档（自检构造）';impact='高速刮刷相关测试用例作废';customer_ids=@();confidence='高';attention='';refs=@('D01-P0007')}
        $r.changes+=[pscustomobject][ordered]@{key='C-EXTL-FOG';op='add';module='外灯';target='';chapter='1.3';chapter_title='雾灯';title='前雾灯点亮';text='当雾灯开关打开且近光灯点亮时，系统应尽量点亮前雾灯。';criterion='近光灯点亮时打开雾灯开关，前雾灯点亮。';attributes=[pscustomobject][ordered]@{'需求类型'='功能';'验证方法'='测试'};why='自检构造';impact='无';customer_ids=@('CN-012-1');confidence='中';attention='';refs=@('D01-P0007')}
    }
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws
    & $t pack -Case $case|Out-Null
    $bad=@(
        @({param($r)Extra $r;$r.changes[-1].attributes.'验证方法'='目测'},'取值「目测」','需求属性取值不在配置中'),
        @({param($r)Extra $r;$r.changes[-1].attributes.PSObject.Properties.Remove('验证方法')},'验证方法','新增条目缺少必填需求属性'),
        @({param($r)Extra $r;$r.changes[-1].customer_ids=@('CN-999-9')},'未出现在其引用的客户来源中','编造客户条款号'),
        @({param($r)Extra $r;$r.changes[-1].PSObject.Properties.Remove('impact')},'impact','缺少影响分析'),
        @({param($r)Extra $r;$r.changes[-1].text='当雾灯开关打开时，系统应在待定时间内点亮前雾灯。'},'占位词','需求正文含占位词'),
        @({param($r)Extra $r;$r.changes[-1].chapter_title=''},'chapter_title','新章节未给名称'),
        @({param($r)Extra $r;$r.changes[-1].chapter='3.1'},'上级章节 3','新章节的上级章节不存在'),
        @({param($r)Extra $r;$r.changes[-2].target='SYS_REQ_WIPE_099'},'废止条目','废止不存在的需求')
    )
    foreach($x in $bad){SetReply $ws 'r01' $src $x[0];MustFail {& $t export -Case $case} $x[1] $x[2]}
    SetReply $ws 'r01' $src {param($r)Extra $r};& $t export -Case $case|Out-Null
    $f=Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx';$rows=@(ReadSheets $f 'CR')
    $del=@($rows|Where-Object {$_.cells[(CL '条目键')] -ceq 'C-WIPE-HIGH-DEL'})[0];$fog=@($rows|Where-Object {$_.cells[(CL '条目键')] -ceq 'C-EXTL-FOG'})[0]
    Check ($del.cells[(CL '操作')] -ceq '废止' -and $del.cells[(CL '新增或变更后内容')] -like '【已废止】当雨刮开关处于高速档*') '废止条目应进入 CR 并显示加前缀后的内容'
    $fa=$fog.cells[(CL '审核关注点')]
    Check ($fog.cells[(CL '需求属性')] -ceq '需求类型：功能；验证方法：测试' -and $fa -like '*新建章节 1.3「雾灯」*' -and $fa -like '*【自动检查】*尽量*' -and $fog.cells[(CL '客户来源与位置')] -like '客户条款：CN-012-1*' -and $fog.cells[(CL '影响分析')] -ceq '无') "新增条目的属性、新建章节、措辞检查与客户条款：$fa"
    $ov=Overview $f
    Check ($ov['CR 条目'] -like '*废止 1*' -and $ov['新建章节'] -like '*1.3 雾灯*' -and $ov['自动检查'] -like '1 条*') '概览页应统计废止、新建章节与自动检查'
    # 合入：答复 PR 后第 2 轮带上同样的废止与新章节，全部采纳
    [IO.File]::Copy($p1Ex,(Join-Path (RunDir $ws 'r01') 'PR_CR-DEMO-01_r01.xlsx'),$true)
    & $t pack -Case $case|Out-Null;SetReply $ws 'r02' (Join-Path $exRuns 'r02\reply.json') {param($r)Extra $r};& $t export -Case $case|Out-Null
    $cf=Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx'
    EditSheet $cf 'CR' {param($r)foreach($x in $r){$x[(CL '评审结论')]='修改后采纳';$x[(CL '评审意见')]='自检';$x[(CL '评审人')]='自检'}}
    MustFail {& $t merge -Case $case} '废止条目只能选' '废止条目选「修改后采纳」'
    EditSheet $cf 'CR' {param($r)foreach($x in $r){$x[(CL '评审结论')]='采纳'};$y=@($r|Where-Object {$_[(CL '条目键')] -ceq 'C-EXTL-FOG'})[0];$y[(CL '需求属性')]='需求类型：功能；验证方法：目测'}
    MustFail {& $t merge -Case $case} '取值「目测」' 'CR 表中的需求属性取值不在配置中'
    EditSheet $cf 'CR' {param($r)$y=@($r|Where-Object {$_[(CL '条目键')] -ceq 'C-EXTL-FOG'})[0];$y[(CL '需求属性')]='需求类型：功能;验证方法:测试'}
    & $t merge -Case $case|Out-Null
    $lt=@(ReadSheets (Join-Path (RunDir $ws 'r02') '合入\灯光_系统需求.xlsx') '系统需求'|Select-Object -Skip 1)
    $order=($lt|ForEach-Object {if($_.cells['C']){$_.cells['C']}else{"#$($_.cells['A'])"}}) -join ','
    Check ($order -like '#1,#1.1,SYS_REQ_EXTL_001,#1.2,SYS_REQ_EXTL_002,#1.3,SYS_REQ_EXTL_003,#2,*') "新章节 1.3 应插在章节 2 之前：$order"
    $fr=@($lt|Where-Object {$_.cells['C'] -ceq 'SYS_REQ_EXTL_003'})[0]
    Check ($fr.cells['G'] -ceq '功能' -and $fr.cells['H'] -ceq '测试' -and $fr.cells['F'] -like '*客户条款 CN-012-1*' -and @($lt|Where-Object {$_.cells['A'] -ceq '1.3' -and !$_.cells['C']})[0].cells['B'] -ceq '雾灯') '合入应写入需求属性、客户条款与新章节标题'
    $wr=@(ReadSheets (Join-Path (RunDir $ws 'r02') '合入\雨刮_系统需求.xlsx') '系统需求'|Where-Object {$_.cells['C'] -ceq 'SYS_REQ_WIPE_002'})[0]
    Check ($wr.cells['D'] -like '【已废止】当雨刮开关处于高速档*' -and $wr.cells['F'] -like '*CR-DEMO-01*') '废止条目合入后应保留 ID、加前缀并追加来源'
    Check ([IO.File]::ReadAllText((Join-Path (RunDir $ws 'r02') '合入\合入说明.md'),$enc) -like '*## 新建章节*1.3 雾灯*') '合入说明应列出新建章节'
    # 已废止的需求不能再变更或废止
    Copy-Item -Path (Join-Path (RunDir $ws 'r02') '合入\*.xlsx') -Destination (Join-Path $ws 'examples\灯光雨刮示例\baseline') -Force
    & $t pack -Case $case|Out-Null
    Check (@((LoadJson (Join-Path (RunDir $ws 'r03') 'meta\snapshot.json')).baseline|Where-Object {$_.id -ceq 'SYS_REQ_WIPE_002' -and $_.obsolete}).Count -eq 1) '基线中已废止的需求应被识别'
    SetReply $ws 'r03' (Join-Path $exRuns 'r02\reply.json') {param($r)$r.changes=@([pscustomobject][ordered]@{key='C-X';op='change';module='雨刮';target='SYS_REQ_WIPE_002';text='当雨刮开关处于高速档时，系统应以高速刮刷。';criterion='高速档时以高速刮刷。';why='自检';impact='无';confidence='高';refs=@('D01-P0007')})+@($r.changes)}
    MustFail {& $t export -Case $case} '已废止' '变更已废止的需求'

    # 5e. 基线中的需求属性取值须在配置中；基线原有的占位词不妨碍对该需求的其他调整（改名去掉占位词也允许）；show 兼容旧版轮次
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;$wf=BaseFile $ws '雨刮_系统需求.xlsx'
    EditSheet $wf '系统需求' {param($r)$r[2]['G']='Function'}
    MustFail {& $t pack -Case $case} '不在配置的取值' '基线中的需求属性取值不在配置中'
    $tbdCr='电源 ON，按下洗涤开关，洗涤泵启动喷水（TBD）'
    EditSheet $wf '系统需求' {param($r)$r[2]['G']='功能';$r[5]['B']='TBD 洗涤喷水';$r[5]['E']=$tbdCr}
    & $t pack -Case $case|Out-Null
    SetReply $ws 'r01' $src {param($r)$r.changes[0].criterion=$tbdCr;$r.changes[0].title='洗涤喷水'}
    & $t export -Case $case|Out-Null
    $f=Join-Path (RunDir $ws 'r01') 'CR_CR-DEMO-01_r01.xlsx'
    $row=@(ReadSheets $f 'CR'|Where-Object {$_.cells[(CL '条目键')] -ceq 'C-WIPE-WASH-START'})[0]
    Check ($row.cells[(CL '需求标题')] -ceq 'TBD 洗涤喷水 → 洗涤喷水' -and $row.cells[(CL '验收准则')] -ceq $tbdCr) '基线原有占位词不应阻止变更与改名'
    # 模拟旧版工具生成的轮次（CR 表没有需求属性、影响分析列）
    $old=@($crH|Where-Object {@('需求属性','影响分析') -cnotcontains $_})
    $ov=@(ReadSheets $f '概览'|Select-Object -Skip 1|ForEach-Object {,@([string]$_.cells['A'],[string]$_.cells['B'])})
    $cr=@(ReadSheets $f 'CR'|Select-Object -Skip 1|ForEach-Object {$c=$_.cells;,@(foreach($n in $old){[string]$c[(CL $n)]})})
    [IO.File]::Delete($f);WriteWorkbook $f @(@{name='概览';headers=@('项目','内容');widths=@(16,110);rows=$ov},@{name='CR';headers=$old;widths=@($old|ForEach-Object {20});rows=$cr})
    OldTool (RunDir $ws 'r01')
    $o=@(& $t show -Case $case) -join "`n"
    Check ($o -like '*旧版工具*' -and $o -like '*SYS_REQ_WIPE_003*') "show 应能显示旧版轮次：$o"

    # 6. 客户输入格式：GB18030 文本、CSV、带修订和标题样式的 Word、含公式的 Excel、不支持的格式
    $fd=Join-Path $tmp 'formats';[void][IO.Directory]::CreateDirectory($fd)
    $Sys2Warnings.Clear()
    $f=Join-Path $fd 'mail.txt';[IO.File]::WriteAllBytes($f,[Text.Encoding]::GetEncoding(54936).GetBytes("第一行：雨刮间歇 8 s`r`n`r`n第三行"))
    $x=@(ReadCustomerFile $f 'D01' 'mail.txt')
    Check ($x.Count -eq 2 -and $x[0].text -ceq '第一行：雨刮间歇 8 s' -and $x[1].ref -ceq 'D01-L0003') 'GB18030 文本读取'
    [IO.File]::WriteAllText($f,"甲`n乙",(New-Object Text.UTF8Encoding($true)))
    Check ((@(ReadCustomerFile $f 'D01' 'mail.txt')|ForEach-Object text) -join ',' -ceq '甲,乙') 'UTF-8 文本读取'
    $f=Join-Path $fd 'list.csv';[IO.File]::WriteAllBytes($f,[Text.Encoding]::GetEncoding(54936).GetBytes("条款,描述`r`nW-1,""含逗号,和""""引号""""`r`n第二行""`r`n"))
    $x=@(ReadCustomerFile $f 'D02' 'list.csv')
    Check ($x.Count -eq 2 -and $x[0].text -ceq '表头：条款 | 描述' -and $x[1].text -ceq "条款：W-1 | 描述：含逗号,和`"引号`"`r`n第二行") 'CSV 读取'
    $w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $f=Join-Path $fd 'spec.docx'
    NewZip $f ([ordered]@{
        '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        'word/styles.xml'="<w:styles xmlns:w=`"$w`"><w:style w:type=`"paragraph`" w:styleId=`"1`"><w:name w:val=`"heading 1`"/></w:style></w:styles>"
        'word/document.xml'="<w:document xmlns:w=`"$w`"><w:body><w:p><w:pPr><w:pStyle w:val=`"1`"/></w:pPr><w:r><w:t>雨刮功能</w:t></w:r></w:p><w:p><w:r><w:t xml:space=`"preserve`">间歇时间为 </w:t></w:r><w:del w:id=`"1`" w:author=`"a`"><w:r><w:delText>5 s</w:delText></w:r></w:del><w:ins w:id=`"2`" w:author=`"a`"><w:r><w:t>8 s</w:t></w:r></w:ins><w:r><w:t>。</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>条款</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>描述</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>W-1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>第一行</w:t></w:r></w:p><w:p><w:r><w:t>第二行</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:drawing/></w:r></w:p></w:body></w:document>"
    })
    $Sys2Warnings.Clear()
    $x=@(ReadCustomerFile $f 'D03' 'spec.docx')
    Check ($x.Count -eq 5) 'Word 段落与表格行切分'
    Check ($x[0].text -ceq '〔标题 1〕雨刮功能' -and $x[1].text -ceq '间歇时间为 8 s。' -and $x[1].locator -ceq '「雨刮功能」下第 1 段') 'Word 标题识别与按接受修订读取'
    Check ($x[3].text -ceq 'W-1 | 第一行 第二行' -and $x[3].locator -ceq '表 1 第 2 行') 'Word 表格按行读取'
    Check (@($Sys2Warnings|Where-Object {$_ -like '*修订*'}).Count -and @($Sys2Warnings|Where-Object {$_ -like '*图形*'}).Count) 'Word 修订与图形提示'
    # Word：自动编号（标题样式编号、列表、重新编号、项目符号）、删除线／标色、批注、表头标签、纵向／横向合并单元格
    $f=Join-Path $fd 'marks.docx'
    $wb="<w:document xmlns:w=`"$w`"><w:body>"+
        '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>总体要求</w:t></w:r></w:p>'+
        '<w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>雨刮</w:t></w:r></w:p>'+
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>低速</w:t></w:r></w:p>'+
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>高速</w:t></w:r></w:p>'+
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>重新编号</w:t></w:r></w:p>'+
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>项目符号</w:t></w:r></w:p>'+
        '<w:p><w:r><w:t xml:space="preserve">间歇 </w:t></w:r><w:r><w:rPr><w:strike/></w:rPr><w:t>5 s</w:t></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>8 s</w:t></w:r><w:r><w:rPr><w:color w:val="auto"/><w:highlight w:val="none"/></w:rPr><w:t>。</w:t></w:r></w:p>'+
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>待确认的段落</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'+
        '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>灯光</w:t></w:r></w:p>'+
        '<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>'+
        '<w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>信号</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>条件</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>动作</w:t></w:r></w:p></w:tc></w:tr>'+
        '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>雨刮开关</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>低速</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>以低速刮刷</w:t></w:r></w:p></w:tc></w:tr>'+
        '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>高速</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>以高速刮刷</w:t></w:r></w:p></w:tc></w:tr>'+
        '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>跨两列</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>'+
        '</w:tbl></w:body></w:document>'
    NewZip $f ([ordered]@{
        '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        'word/styles.xml'="<w:styles xmlns:w=`"$w`"><w:style w:type=`"paragraph`" w:styleId=`"1`"><w:name w:val=`"heading 1`"/><w:pPr><w:numPr><w:numId w:val=`"1`"/></w:numPr></w:pPr></w:style><w:style w:type=`"paragraph`" w:styleId=`"2`"><w:name w:val=`"heading 2`"/><w:basedOn w:val=`"1`"/></w:style></w:styles>"
        'word/numbering.xml'="<w:numbering xmlns:w=`"$w`"><w:abstractNum w:abstractNumId=`"0`"><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:pStyle w:val=`"1`"/><w:lvlText w:val=`"%1`"/></w:lvl><w:lvl w:ilvl=`"1`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:pStyle w:val=`"2`"/><w:lvlText w:val=`"%1.%2`"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId=`"1`"><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"lowerLetter`"/><w:lvlText w:val=`"%1)`"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId=`"2`"><w:lvl w:ilvl=`"0`"><w:numFmt w:val=`"bullet`"/><w:lvlText w:val=`"*`"/></w:lvl></w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num><w:num w:numId=`"2`"><w:abstractNumId w:val=`"1`"/></w:num><w:num w:numId=`"3`"><w:abstractNumId w:val=`"1`"/><w:lvlOverride w:ilvl=`"0`"><w:startOverride w:val=`"1`"/></w:lvlOverride></w:num><w:num w:numId=`"4`"><w:abstractNumId w:val=`"2`"/></w:num></w:numbering>"
        'word/comments.xml'="<w:comments xmlns:w=`"$w`"><w:comment w:id=`"0`" w:author=`"张工`"><w:p><w:r><w:t>周期待客户确认</w:t></w:r></w:p></w:comment></w:comments>"
        'word/document.xml'=$wb
    })
    $Sys2Warnings.Clear()
    $x=@(ReadCustomerFile $f 'D06' 'marks.docx')
    $exp=@('〔标题 1〕1 总体要求','〔标题 2〕1.1 雨刮','a) 低速','b) 高速','a) 重新编号','项目符号','间歇 〔删除线：5 s〕 〔标色：8 s〕。','待确认的段落','〔批注〕张工：周期待客户确认（批注对象：D06-P0008）','〔标题 1〕2 灯光','表头：信号 | 条件 | 动作','信号：雨刮开关 | 条件：低速 | 动作：以低速刮刷','信号：雨刮开关 | 条件：高速 | 动作：以高速刮刷','信号：跨两列 | 动作：x')
    $got=@($x|ForEach-Object text)
    Check (($got -join "`n") -ceq ($exp -join "`n")) "Word 编号、标记、批注、表头与合并单元格：`n$($got -join "`n")"
    Check ($x[8].locator -ceq '批注 1' -and @($Sys2Warnings|Where-Object {$_ -like '*批注*'}).Count -and @($Sys2Warnings|Where-Object {$_ -like '*删除线或标色*'}).Count) 'Word 批注与标记提示'
    $m='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $f=Join-Path $fd 'calc.xlsx'
    NewZip $f ([ordered]@{
        '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
        '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        'xl/workbook.xml'="<workbook xmlns=`"$m`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><sheets><sheet name=`"清单`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
        'xl/worksheets/sheet1.xml'="<worksheet xmlns=`"$m`"><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>条款</t></is></c><c r=`"B1`" t=`"inlineStr`"><is><t>时间</t></is></c></row><row r=`"2`"><c r=`"A2`" t=`"inlineStr`"><is><t>W-2</t></is></c><c r=`"B2`"><f>4*2</f><v>8</v></c></row><row r=`"3`"><c r=`"A3`" t=`"inlineStr`"><is><t>W-3</t></is></c><c r=`"B3`"><f>4*3</f></c></row></sheetData></worksheet>"
    })
    $Sys2Warnings.Clear()
    $x=@(ReadCustomerFile $f 'D04' 'calc.xlsx')
    Check ($x.Count -eq 3 -and $x[1].text -ceq '条款：W-2 | 时间：8' -and $x[2].text -ceq '条款：W-3') 'Excel 公式取计算结果'
    Check (@($Sys2Warnings|Where-Object {$_ -like '*没有计算结果*'}).Count) 'Excel 公式无结果提示'
    # Excel：表头以上的标题行、删除线（单元格字体）、部分标色（富文本）、纵向合并单元格、隐藏行、隐藏工作表
    $f=Join-Path $fd 'marks.xlsx'
    NewZip $f ([ordered]@{
        '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'
        '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        'xl/workbook.xml'="<workbook xmlns=`"$m`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><sheets><sheet name=`"清单`" sheetId=`"1`" r:id=`"rId1`"/><sheet name=`"旧版`" sheetId=`"2`" state=`"hidden`" r:id=`"rId2`"/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'
        'xl/styles.xml'="<styleSheet xmlns=`"$m`"><fonts count=`"2`"><font><sz val=`"11`"/></font><font><strike/><sz val=`"11`"/></font></fonts><cellXfs count=`"2`"><xf fontId=`"0`"/><xf fontId=`"1`"/></cellXfs></styleSheet>"
        'xl/sharedStrings.xml'="<sst xmlns=`"$m`"><si><t>编号</t></si><si><r><t xml:space=`"preserve`">高速周期 </t></r><r><rPr><color rgb=`"FFFF0000`"/></rPr><t>0.6 秒</t></r></si></sst>"
        'xl/worksheets/sheet1.xml'="<worksheet xmlns=`"$m`"><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>雨刮需求清单 V1.2</t></is></c></row><row r=`"3`"><c r=`"A3`" t=`"s`"><v>0</v></c><c r=`"B3`" t=`"inlineStr`"><is><t>描述</t></is></c><c r=`"C3`" t=`"inlineStr`"><is><t>备注</t></is></c></row><row r=`"4`"><c r=`"A4`" t=`"inlineStr`"><is><t>CN-1</t></is></c><c r=`"B4`" s=`"1`" t=`"inlineStr`"><is><t>低速周期 1 秒</t></is></c><c r=`"C4`" t=`"inlineStr`"><is><t>同批</t></is></c></row><row r=`"5`"><c r=`"A5`" t=`"inlineStr`"><is><t>CN-2</t></is></c><c r=`"B5`" t=`"s`"><v>1</v></c><c r=`"C5`"/></row><row r=`"6`" hidden=`"1`"><c r=`"A6`" t=`"inlineStr`"><is><t>CN-3</t></is></c><c r=`"B6`" t=`"inlineStr`"><is><t>隐藏内容</t></is></c></row></sheetData><mergeCells count=`"1`"><mergeCell ref=`"C4:C5`"/></mergeCells></worksheet>"
        'xl/worksheets/sheet2.xml'="<worksheet xmlns=`"$m`"><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>键</t></is></c><c r=`"B1`" t=`"inlineStr`"><is><t>值</t></is></c></row><row r=`"2`"><c r=`"A2`" t=`"inlineStr`"><is><t>x</t></is></c><c r=`"B2`" t=`"inlineStr`"><is><t>y</t></is></c></row></sheetData></worksheet>"
    })
    $Sys2Warnings.Clear()
    $got=@(ReadCustomerFile $f 'D07' 'marks.xlsx'|ForEach-Object text)
    $exp=@('表格上方：雨刮需求清单 V1.2','表头：编号 | 描述 | 备注','编号：CN-1 | 描述：〔删除线：低速周期 1 秒〕 | 备注：同批','编号：CN-2 | 描述：高速周期 〔标色：0.6 秒〕 | 备注：同批','〔隐藏行〕编号：CN-3 | 描述：隐藏内容','〔隐藏工作表〕表头：键 | 值','〔隐藏工作表〕键：x | 值：y')
    Check (($got -join "`n") -ceq ($exp -join "`n")) "Excel 标题行、标记、合并单元格与隐藏内容：`n$($got -join "`n")"
    Check (@($Sys2Warnings|Where-Object {$_ -like '*隐藏行*'}).Count -and @($Sys2Warnings|Where-Object {$_ -like '*隐藏工作表*'}).Count) 'Excel 隐藏内容提示'
    $base=@(ReadSheets $f '清单'|ForEach-Object {$_.cells['B']})
    Check ($base[2] -ceq '低速周期 1 秒' -and $base[3] -ceq '高速周期 0.6 秒') '基线读取不加客户资料标记'
    $f=Join-Path $fd 'a.png';[IO.File]::WriteAllBytes($f,[byte[]](137,80,78,71))
    MustFail {ReadCustomerFile $f 'D05' 'a.png'} '不支持' '不支持的格式'
    Check ((ExtractJson "说明``````json`n{`"a`":1}`n``````") -ceq '{"a":1}') '从回复中提取 JSON'

    # 7. 自动调用 AI 接口（本机模拟）：鉴权、接口暂不可用时重试、校验不通过时自动修正、未完成轮次自动留档重做
    $mock=Join-Path $tmp 'mock';[void][IO.Directory]::CreateDirectory($mock)
    $job=Start-Job -ScriptBlock $mockScript -ArgumentList $mock
    for($i=0;$i -lt 100 -and !(Test-Path -LiteralPath (Join-Path $mock 'port.txt'));$i++){Start-Sleep -Milliseconds 200}
    Check (Test-Path -LiteralPath (Join-Path $mock 'port.txt')) '模拟 AI 接口未能启动'
    $url="http://127.0.0.1:$([IO.File]::ReadAllText((Join-Path $mock 'port.txt')).Trim())/v1/chat/completions"
    $env:SYS2_SELFTEST_KEY='k-selftest'
    $ex1=LoadJson $src
    $good=JsonText $ex1
    PutText (Join-Path $mock 'full.json') ("以下是结果：`n``````json`n$good`n``````")
    $bad=LoadJson $src;$bad.changes[0].PSObject.Properties.Remove('confidence');PutText (Join-Path $mock 'full.first.json') (JsonText $bad)
    PutText (Join-Path $mock 'mode.txt') 'flaky'
    function UseApi($ws,$split){SetConfig $ws {param($c)$c.ai.mode='api';$c.ai.url=$url;$c.ai.model='mock-model';$c.ai.api_key_env='SYS2_SELFTEST_KEY';$c.ai.proxy='none';$c.ai.timeout_sec=60;$c.ai.split=$split}}
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;UseApi $ws 'never'
    & $t pack -Case $case|Out-Null
    & $t run -Case $case|Out-Null
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '接口方式第 1 轮 CR 表'
    Same (Rows (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'PR' @('I','J','K')) (Rows $p1Ex 'PR' @('I','J','K')) '接口方式第 1 轮 PR 表'
    Check (@(Get-ChildItem -LiteralPath (Join-Path $ws "runs\$case\_未完成") -Directory).Count -eq 1) '未完成的轮次应移到 _未完成 留档'
    Check ((Test-Path -LiteralPath (Join-Path $a 'ai\main-0.error.txt')) -and (Test-Path -LiteralPath (Join-Path $a 'ai\main-1.txt'))) '自动修正过程未留档'
    $ov=Overview (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx')
    Check ($ov['生成方式'] -like '*mock-model*自动修正 1 次*' -and $ov['AI 置信度'] -ceq '高 2，中 2，低 0') "概览页内容不符：$($ov['生成方式'])"
    $log=@([IO.File]::ReadAllLines((Join-Path $mock 'log.txt')))
    Check ($log.Count -eq 3 -and $log[0] -like '1 503*' -and $log[2] -like '3 200 stop 4 mock-model') "接口调用过程不符：$($log -join ' / ')"
    $env:SYS2_SELFTEST_KEY='wrong'
    [IO.File]::Copy($p1Ex,(Join-Path $a 'PR_CR-DEMO-01_r01.xlsx'),$true)
    MustFail {& $t run -Case $case} '401' '密钥错误'
    $env:SYS2_SELFTEST_KEY='k-selftest'

    # 8. 输出被截断时自动改为按基线文档分组；所有分组都未认领的段落自动生成「待定」PR；第 2 轮分组续跑并关闭该 PR
    PutText (Join-Path $mock 'mode.txt') 'truncate';[IO.File]::Delete((Join-Path $mock 'log.txt'))
    $allRefs=@((LoadJson (Join-Path $exRuns 'r01\meta\snapshot.json')).sources|ForEach-Object ref)
    PutText (Join-Path $mock 'part-light.json') (PartReply (LoadJson $src) $allRefs @('外灯','内灯') $true @('D03-L0005') $null)
    PutText (Join-Path $mock 'part-wipe.json') (PartReply (LoadJson $src) $allRefs @('雨刮') $false @() $null)
    $ws=NewWs (Join-Path $ex 'input\CR-DEMO-01');$t=Tool $ws;UseApi $ws 'auto'
    & $t run -Case $case|Out-Null
    $a=RunDir $ws 'r01'
    Same (Rows (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx') 'CR') (Rows $r1Ex 'CR') '分组方式第 1 轮 CR 表'
    $pr=@(ReadSheets (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') 'PR'|Select-Object -Skip 1)
    $un=@($pr|Where-Object {$_.cells['C'] -ceq 'Q-UNASSIGNED-D03'})
    Check ($pr.Count -eq 3 -and $un.Count -eq 1 -and $un[0].cells['D'] -ceq '待定' -and $un[0].cells['G'] -like 'D03-L0005*') '未认领段落应生成「待定」PR'
    Check ((Overview (Join-Path $a 'CR_CR-DEMO-01_r01.xlsx'))['生成方式'] -like '*2 组*') '概览页应注明分组处理'
    Check (Test-Path -LiteralPath (Join-Path $a 'ai\part2-task.md')) '分组子任务未留档'
    $ans=@{}+$exAnswers;$ans['Q-UNASSIGNED-D03']=@('B：联系人信息，不属于本系统。','王工（系统负责人）','')
    AnswerPR (Join-Path $a 'PR_CR-DEMO-01_r01.xlsx') $ans
    PutText (Join-Path $mock 'mode.txt') 'normal'
    $r2src=LoadJson (Join-Path $exRuns 'r02\reply.json')
    $extra=[pscustomobject]@{key='Q-UNASSIGNED-D03';reason='项目方答复：联系人信息不属于本系统，按背景信息处理。';refs=@('D03-L0005')}
    PutText (Join-Path $mock 'part-light.json') (PartReply $r2src $allRefs @('外灯','内灯') $true @() $extra)
    PutText (Join-Path $mock 'part-wipe.json') (PartReply $r2src $allRefs @('雨刮') $false @() $null)
    SetConfig $ws {param($c)$c.ai.split='always'}
    & $t run -Case $case|Out-Null
    Same (CrRows (Join-Path (RunDir $ws 'r02') 'CR_CR-DEMO-01_r02.xlsx')) (CrRows $r2Ex) '分组方式第 2 轮 CR 表'
    Check (!(Test-Path -LiteralPath (Join-Path (RunDir $ws 'r02') 'PR_CR-DEMO-01_r02.xlsx'))) '分组方式第 2 轮不应再有未决 PR'
    # 同一轮换一种回复重做：「待定」PR 关闭后仍有未归入模块的段落时用新编号提 PR（不与已关闭的 PR 重号）；其答复同时告知其他分组
    [IO.Directory]::Delete((RunDir $ws 'r02'),$true)
    PutText (Join-Path $mock 'part-light.json') (PartReply $r2src $allRefs @('外灯','内灯') $true @('D03-L0001') $extra)
    & $t run -Case $case|Out-Null
    $un=@(ReadSheets (Join-Path (RunDir $ws 'r02') 'PR_CR-DEMO-01_r02.xlsx') 'PR'|Select-Object -Skip 1|Where-Object {([string]$_.cells['C']).StartsWith('Q-UNASSIGNED-D03')})
    Check ($un.Count -eq 1 -and $un[0].cells['C'] -ceq 'Q-UNASSIGNED-D03-2' -and $un[0].cells['G'] -like 'D03-L0001*') '「待定」PR 关闭后仍未归入模块的段落应用新编号提 PR'
    Check ([IO.File]::ReadAllText((Join-Path (RunDir $ws 'r02') 'ai\part2-task.md'),$enc).Contains('B：联系人信息，不属于本系统。')) '「待定」PR 的答复应告知其他分组'

    # 9. VS Code Copilot 技能文件（在仓库根目录 .github\skills 下；只复制了本步骤目录时跳过）：名称与目录一致、符合命名规则，说明不超长，引用的文档存在
    $sk=Join-Path (Split-Path $root -Parent) '.github\skills\sys2-req\SKILL.md'
    if(Test-Path -LiteralPath $sk){
    $md=[IO.File]::ReadAllText($sk,$enc)
    $fm=[regex]::Match($md,'^---\r?\n(.*?)\r?\n---','Singleline').Groups[1].Value
    $nm=[regex]::Match($fm,'(?m)^name:\s*(\S+)\s*$').Groups[1].Value
    $ds=[regex]::Match($fm,"(?m)^description:\s*'(.*)'\s*$").Groups[1].Value
    Check ($nm -ceq 'sys2-req' -and $nm -cmatch '^[a-z0-9-]{1,64}$') '技能名称须与目录名一致，且只含小写字母、数字和连字符'
    Check ($ds.Length -gt 0 -and $ds.Length -le 1024) '技能说明须为 1–1024 个字符'
    foreach($m in [regex]::Matches($md,'\]\((\.\./[^)]+)\)')){Check (Test-Path -LiteralPath (Join-Path (Split-Path $sk) $m.Groups[1].Value)) "技能文件引用的文档不存在：$($m.Groups[1].Value)"}
    }

    '自检通过：示例两轮重放一致；人工方式与 AI 接口方式（含鉴权、重试、自动修正、截断后分组、未认领内容自动提 PR、分组续跑）均可用；续跑方式 A、B 均可用；Word／Excel／CSV／文本（含 GB18030、修订、公式、图形提示、自动编号、删除线与标色、批注、表头与合并单元格、隐藏行与隐藏工作表）读取正确；章节与标题、置信度、漏处理来源、编造来源、未变化条目、token 不符、无依据关闭 PR 等均被拦截；只调整验收准则的变更可进入 CR 并自动注明；废止（保留 ID、加【已废止】前缀、不可再变更）、新建章节（按章节号插入）、需求属性（枚举校验并写入属性列）、客户条款号核对、影响分析必填、占位词拦截与措辞提示均有效；基线标准格式（表头、章节层级、需求所属章节、ID 前缀）检查有效；合入生成的新版基线与示例一致，保留自定义列与其他工作表，未审核、改动工具生成的列、改动草案却选「采纳」、基线已变化、有未决 PR 时拒绝合入，评审改动写入合入说明；CR／PR 表带工作表保护；基线可放在固定位置，文档被占用时仍可读取，缺失时给出提示；客户资料按 CR 分目录读取，发给 AI 的输入数据紧凑完整；并行 CR 的候选 ID 预留、被占用后自动改分配；旧版工具生成的轮次不能直接合入，未完成的由 run 自动重做；show 输出与 Copilot 技能文件格式正确。'
}finally{
    $env:SYS2_SELFTEST_KEY=$oldKey
    if($job){[IO.File]::WriteAllText((Join-Path $tmp 'mock\stop.txt'),'stop');$null=Wait-Job $job -Timeout 10;Remove-Job $job -Force -ErrorAction SilentlyContinue}
    if(Test-Path -LiteralPath $tmp){[IO.Directory]::Delete($tmp,$true)}
}
