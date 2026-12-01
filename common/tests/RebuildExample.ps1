[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$StepDir,
    [string]$Seed
)
# 维护用：按当前工具重新生成某个步骤示例的运行记录 examples\灯光雨刮示例\runs\CR-DEMO-01（适用于使用 common\VStep.ps1 的步骤）。
# 默认沿用示例中已有的各轮 AI 回复（reply.json）、PR 答复、评审结论与评审修改、测试结果；
# 使用 -Seed 时改从种子目录读取：r01.json、r02.json…（各轮回复）、answers.json（{"r01":{"PR编号":{"answer":…,"author":…}}}）、
# review.json（{"条目键":{"列名":"值"}，"*" 为其余条目的默认值}）、results.json（测试类：{"用例ID":{"列名":"值"}，"*" 为默认值}）。
# 工具输出格式变化（如字段、列、校验规则调整）后运行本脚本，再运行该步骤的 tools\selftest.ps1。
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath $StepDir).Path
$kit=Split-Path $root -Parent
. (Join-Path $kit 'common\OfficeXml.ps1')
$tool=@(Get-ChildItem -LiteralPath $root -Filter '*.ps1' -File)
if($tool.Count -ne 1){throw "步骤目录中应只有一个启动脚本：$root"}
$ex=Join-Path $root 'examples\灯光雨刮示例';$case='CR-DEMO-01';$exRuns=Join-Path $ex "runs\$case"
function ByName($path,$sheet){$rows=@(ReadSheets $path $sheet);$h=[ordered]@{};foreach($c in $rows[0].cells.Keys){$h[[string]$rows[0].cells[$c]]=$c};@{h=$h;rows=@($rows|Select-Object -Skip 1)}}
function Edit($path,$sheet,[scriptblock]$fn){
    $b=ByName $path $sheet
    $data=@(foreach($r in $b.rows){$o=[ordered]@{};foreach($k in $r.cells.Keys){$o[$k]=$r.cells[$k]};& $fn $o $b.h;$o})
    $tmp="$path.tmp.xlsx";$null=RewriteSheet $path $tmp $sheet $data;[IO.File]::Delete($path);[IO.File]::Move($tmp,$path)
}
function Obj2Map($o){$m=[ordered]@{};if($o){foreach($p in $o.PSObject.Properties){$m[$p.Name]=$p.Value}};$m}

# ---------- 收集各轮回复、PR 答复、评审与测试结果 ----------
$answers=@{};$review=[ordered]@{};$results=[ordered]@{}
if($Seed){
    $replies=@(Get-ChildItem -LiteralPath $Seed -File|Where-Object {$_.Name -cmatch '^r[0-9]{2}\.json$'}|Sort-Object Name|ForEach-Object {LoadJson $_.FullName})
    $f=Join-Path $Seed 'answers.json';if(Test-Path -LiteralPath $f){$a=LoadJson $f;foreach($p in $a.PSObject.Properties){$answers[$p.Name]=Obj2Map $p.Value}}
    $f=Join-Path $Seed 'review.json';if(Test-Path -LiteralPath $f){$review=Obj2Map (LoadJson $f)}
    $f=Join-Path $Seed 'results.json';if(Test-Path -LiteralPath $f){$results=Obj2Map (LoadJson $f)}
}else{
    $rounds=@(Get-ChildItem -LiteralPath $exRuns -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2}$'}|Sort-Object Name)
    if(!$rounds.Count){throw "示例尚无运行记录：$exRuns。请使用 -Seed 指定种子目录。"}
    $replies=@($rounds|ForEach-Object {LoadJson (Join-Path $_.FullName 'reply.json')})
    foreach($d in $rounds){
        $pf=Join-Path $d.FullName "PR_$($case)_$($d.Name).xlsx"
        if(Test-Path -LiteralPath $pf){$b=ByName $pf 'PR';$m=[ordered]@{};foreach($r in $b.rows){$k=[string]$r.cells[$b.h['PR编号']];$m[$k]=[pscustomobject]@{answer=[string]$r.cells[$b.h['项目方答复']];author=[string]$r.cells[$b.h['答复人']];revised=[string]$r.cells[$b.h['修订输入位置（可空）']]}};$answers[$d.Name]=$m}
    }
    $last=$rounds[-1];$b=ByName (Join-Path $last.FullName "CR_$($case)_$($last.Name).xlsx") 'CR'
    $spec=$null
    foreach($r in $b.rows){
        $v=[ordered]@{};foreach($n in '评审结论','评审意见','评审人'){$v[$n]=[string]$r.cells[$b.h[$n]]}
        # 修改后采纳的条目：保留评审人改动后的可编辑内容（「变更前…」「CR编号」等工具列之外、位于「变更前内容」与「变更理由」之间的列，以及标题、章节号）
        if($v['评审结论'] -ceq '修改后采纳'){
            $names=@($b.h.Keys);$i0=[array]::IndexOf($names,'变更前内容');$i1=[array]::IndexOf($names,'变更理由')
            foreach($n in @('章节号','标题')+@($names[($i0+1)..($i1-1)]|Where-Object {$_ -notlike '变更前*'})){$v[$n]=[string]$r.cells[$b.h[$n]]}
        }
        $review[[string]$r.cells[$b.h['条目键']]]=[pscustomobject]$v
    }
    $xf=@(Get-ChildItem -LiteralPath (Join-Path $last.FullName '合入') -Filter '测试结果_*.xlsx' -File -ErrorAction SilentlyContinue)
    if($xf.Count){$b=ByName $xf[0].FullName '测试结果';$id=@($b.h.Keys)[0];foreach($r in $b.rows){$v=[ordered]@{};foreach($n in '执行结果','实际结果','软件版本','执行日期','执行人','备注'){$v[$n]=[string]$r.cells[$b.h[$n]]};$results[[string]$r.cells[$b.h[$id]]]=[pscustomobject]$v}}
}
if(!$replies.Count){throw '没有可用的 AI 回复'}

# ---------- 在临时目录中按当前工具重放 ----------
$box=Join-Path ([IO.Path]::GetTempPath()) ('rebuild-'+[guid]::NewGuid().ToString('N'));$ws=Join-Path $box (Split-Path $root -Leaf)
[void][IO.Directory]::CreateDirectory($ws)
try{
    Copy-Item -LiteralPath (Join-Path $kit 'common') -Destination $box -Recurse
    Copy-Item -LiteralPath $tool[0].FullName -Destination $ws
    Copy-Item -LiteralPath (Join-Path $root 'prompts') -Destination $ws -Recurse
    Get-ChildItem -LiteralPath (Join-Path $ws 'prompts\project') -File|Where-Object Name -ne '.gitkeep'|ForEach-Object {[IO.File]::Delete($_.FullName)}
    if(Test-Path -LiteralPath (Join-Path $ex 'prompts\project')){Copy-Item -Path (Join-Path $ex 'prompts\project\*') -Destination (Join-Path $ws 'prompts\project')}
    Copy-Item -LiteralPath (Join-Path $ex 'config') -Destination $ws -Recurse
    if(Test-Path -LiteralPath (Join-Path $ex 'input')){Copy-Item -LiteralPath (Join-Path $ex 'input') -Destination $ws -Recurse}
    $wsb=Join-Path $ws 'examples\灯光雨刮示例';[void][IO.Directory]::CreateDirectory($wsb)
    foreach($d in 'upstream','context','baseline'){if(Test-Path -LiteralPath (Join-Path $ex $d)){Copy-Item -LiteralPath (Join-Path $ex $d) -Destination $wsb -Recurse}}
    $t=Join-Path $ws $tool[0].Name;$rd=Join-Path $ws "runs\$case"
    function Token($run){[regex]::Match([IO.File]::ReadAllText((Join-Path $rd "$run\task.md"),$enc),'## 本轮 token\s+([a-f0-9]{64})').Groups[1].Value}
    for($i=0;$i -lt $replies.Count;$i++){
        $run='r{0:d2}' -f ($i+1)
        & $t pack -Case $case|Out-Null
        $r=$replies[$i];$r|Add-Member -NotePropertyName token -NotePropertyValue (Token $run) -Force
        PutText (Join-Path $rd "$run\reply.json") (JsonText $r)
        & $t export -Case $case
        $pf=Join-Path $rd "$run\PR_$($case)_$run.xlsx"
        if($i -lt $replies.Count-1 -and (Test-Path -LiteralPath $pf)){
            $am=$answers[$run]
            Edit $pf 'PR' {param($o,$h)$a=if($am){$am[[string]$o[$h['PR编号']]]};if($a -and $a.answer){$o[$h['项目方答复']]=$a.answer;$o[$h['答复人']]=$a.author;if($a.revised){$o[$h['修订输入位置（可空）']]=$a.revised}}}
        }
    }
    $last='r{0:d2}' -f $replies.Count
    $def=$review['*']
    Edit (Join-Path $rd "$last\CR_$($case)_$last.xlsx") 'CR' {param($o,$h)$v=$review[[string]$o[$h['条目键']]];if(!$v){$v=$def};if(!$v){return};foreach($p in $v.PSObject.Properties){if(!$h.Contains($p.Name)){throw "CR 表没有「$($p.Name)」列"};$o[$h[$p.Name]]=[string]$p.Value}}
    & $t merge -Case $case
    $xf=@(Get-ChildItem -LiteralPath (Join-Path $rd "$last\合入") -Filter '测试结果_*.xlsx' -File -ErrorAction SilentlyContinue)
    if($xf.Count -and $results.Count){
        $dr=$results['*']
        Edit $xf[0].FullName '测试结果' {param($o,$h)$v=$results[[string]$o[@($h.Values)[0]]];if(!$v){$v=$dr};if($v){foreach($p in $v.PSObject.Properties){$o[$h[$p.Name]]=[string]$p.Value}}}
        & $t report -Case $case
    }
    & $t status -Case $case
    if(Test-Path -LiteralPath $exRuns){[IO.Directory]::Delete($exRuns,$true)}
    [void][IO.Directory]::CreateDirectory((Join-Path $ex 'runs'))
    Copy-Item -LiteralPath $rd -Destination (Join-Path $ex 'runs') -Recurse
    "已重新生成示例运行记录：$exRuns"
}finally{if(Test-Path -LiteralPath $box){[IO.Directory]::Delete($box,$true)}}
