$ErrorActionPreference='Stop'
$kit=Split-Path (Split-Path $PSScriptRoot);$cli=Join-Path $kit 'aivf.ps1'
. (Join-Path $kit 'common\OfficeXml.ps1')
. (Join-Path $kit 'common\StepCore.ps1')
. (Join-Path $kit 'common\Sources.ps1')
$ObsoleteMark='【已废止】'
function Check($condition,$what){if(!$condition){throw "SWE 反例验收失败：$what"}}
function Refuses([scriptblock]$action,$reason){try{& $action|Out-Null}catch{if($_.Exception.Message.Contains($reason)){return};throw};throw "没有拒绝：$reason"}
function EditCells($file,$sheet,[scriptblock]$edit){
    $r=@(ReadSheets $file $sheet);$h=@{};foreach($k in $r[0].cells.Keys){$h[$r[0].cells[$k]]=$k}
    $rows=@($r|Select-Object -Skip 1|ForEach-Object {$_.cells});& $edit $rows $h
    $tmp="$file.edit.xlsx";$null=RewriteSheet $file $tmp $sheet $rows;[IO.File]::Copy($tmp,$file,$true);[IO.File]::Delete($tmp)
}
function Reply($rd,$draft){$draft.token=HashText ([IO.File]::ReadAllText((Join-Path $rd 'meta\snapshot.json')));PutText (Join-Path $rd 'reply.json') (JsonText $draft)}
function ExampleConfig($dir){
    $ex=Join-Path $kit "$dir\examples\灯光雨刮示例";$c=LoadJson (Join-Path $ex 'config\project.json')
    $c.upstream.dir=Join-Path $ex 'upstream';$c.upstream|Add-Member -NotePropertyName cr_dir -NotePropertyValue '' -Force
    if($c.context.dir){$c.context.dir=Join-Path $ex 'context';$c.context.cr_dir=''}
    $c.baseline_dir=Join-Path $ex 'baseline';$c
}
$box=Join-Path ([IO.Path]::GetTempPath()) ('aivf-swe-audit-'+[guid]::NewGuid().ToString('N'))
try{
    & $cli init -Workspace $box|Out-Null
    $sh=LoadJson (Join-Path $box 'project.json');$sh.project='教学验收';$sh.variant='LAB';$sh.software='BCM';$sh.baseline_version='demo';PutText (Join-Path $box 'project.json') (JsonText $sh)
    $dd=Join-Path $box '05_SWE3_DD';$c=ExampleConfig '05_SWE3_DD'
    $old=Join-Path $dd 'previous';[void][IO.Directory]::CreateDirectory($old)
    foreach($n in $c.upstream.files){[IO.File]::Copy((Join-Path $c.upstream.dir $n),(Join-Path $old $n))}
    $c.upstream|Add-Member -NotePropertyName previous_dir -NotePropertyValue $old;PutText (Join-Path $dd 'config\project.json') (JsonText $c)
    $arch=Join-Path $old '雨刮管理_软件架构.xlsx'
    EditCells $arch '软件架构' {param($rows,$h)$r=@($rows|Where-Object {$_[$h['软件架构ID']] -ceq 'SWA_WIPE_008'})[0];$r[$h['接口定义']]=$r[$h['接口定义']].Replace('10 ms','20 ms')}
    & $cli pack -Step SWE3 -Workspace $box -Case CR-IF|Out-Null
    $snapIF=LoadJson (Join-Path $dd 'runs\CR-IF\r01\meta\snapshot.json');$focused=@($snapIF.up_items|Where-Object focus)
    Check ($focused.Count -eq 2 -and $focused.id -ccontains 'SWA_WIPE_001' -and $focused.id -ccontains 'SWA_WIPE_002' -and $focused[0].change.via -ccontains 'SWA_WIPE_008') '仅接口周期变化，两个端点入围，无关灯光不入围'
    Check ($snapIF.interface_impacts[0].candidate_units -ccontains 'DD_WIPE_001' -and !@($snapIF.interface_impacts[0].candidate_units|Where-Object {$_ -like 'DD_LAMP_*'}).Count) '相关单元可审，无关灯光不入围'
    EditCells $arch '软件架构' {param($rows,$h)$r=@($rows|Where-Object {$_[$h['软件架构ID']] -ceq 'SWA_WIPE_008'})[0];$r[$h['使用方']]='SWA_LAMP_001'}
    & $cli pack -Step SWE3 -Workspace $box -Case CR-MOVE|Out-Null
    $moved=@((LoadJson (Join-Path $dd 'runs\CR-MOVE\r01\meta\snapshot.json')).up_items|Where-Object focus)
    Check ($moved.Count -eq 3 -and $moved.id -ccontains 'SWA_LAMP_001' -and $moved.id -ccontains 'SWA_WIPE_001') '迁移同时覆盖旧、新端点'
    $sc=ExampleConfig '04_SWE2_ARCH';$src=SourceConfig $sc.upstream upstream '软件需求' (StepSpec SWE1)
    $ordinary=@((ReadSource $src).items|Where-Object id -CEQ 'SW_REQ_WIPE_003')[0]
    $src.previousDir=$src.dir;$compared=@((ReadSource $src).items|Where-Object id -CEQ 'SW_REQ_WIPE_003')[0]
    Check ($ordinary.attributes.'安全等级' -ceq 'QM' -and (CJ $ordinary.attributes) -ceq (CJ $compared.attributes)) '相同 Excel 在不同路径中保留相同业务属性'

    $ut=Join-Path $box '06_SWE4_UT';$c=ExampleConfig '06_SWE4_UT'
    $c.baseline_dir=Join-Path $kit '06_SWE4_UT\examples\灯光雨刮示例\runs\CR-DEMO-01\r01\合入'
    PutText (Join-Path $ut 'config\project.json') (JsonText $c)
    $case='CR-CAL';$a=@{Workspace=$box;Step='SWE4';Case=$case}
    $eng=@{build='BCM-Test-17';implementations=@(@{unit='DD_LAMP_002';file='cal\lamp.cfg';symbol='LampExt_OpenDiag';kind='标定'});changed_files=@('cal\lamp.cfg');coverage_gate=@{metric='branch';target=85};points=@(@{id='before';upstream='DD_LAMP_002';criterion='第19次不置位';testcase='UT_LAMP_002'})}
    PutText (Join-Path $ut "config\cases\$case.engineering.json") (JsonText $eng)
    & $cli advance @a|Out-Null
    $rd=Join-Path $ut "runs\$case\r01";$snap=LoadJson (Join-Path $rd 'meta\snapshot.json');$focus=@($snap.up_items|Where-Object focus)
    Check ($focus.Count -eq 1 -and $focus[0].id -ceq 'DD_LAMP_002' -and $focus[0].change.op -ceq '实现变化') '无设计 CR 时标定变更也触发精确回归'
    $draft=@{changes=@();questions=@();resolved=@();other=@(@{kind='unchanged';target='UT_LAMP_002';refs=@('DD_LAMP_002');why='已有边界用例，回归而不改规范'});handoff='回归'}
    Reply $rd $draft;& $cli export @a|Out-Null;& $cli merge @a|Out-Null
    $execution=LoadJson (Join-Path $rd 'meta\execution.json')
    Check ($execution.rows.Count -eq 1 -and $execution.rows[0].chg -ceq '回归' -and $execution.points[0].testcase -ceq 'UT_LAMP_002') '执行清单和冻结判定点'
    $xml=Join-Path $box 'unit.xml';PutText $xml '<testsuites tests="1" skipped="0"><testsuite tests="1"><testcase name="UT_LAMP_002"/></testsuite></testsuites>'
    & $cli import-results @a -Results $xml -Date '2026-01-02' -Version 'BCM-Test-17' -Tester 'fixture'|Out-Null
    & $cli report @a|Out-Null;Check ((& $cli status @a).state -like '*未完成') '执行通过不等于判定点和结构覆盖已经证明'
    $ed=Join-Path $rd '工程证据';[void][IO.Directory]::CreateDirectory($ed);PutText (Join-Path $ed 'training.txt') '教学观测：19 / 20 次及模拟覆盖摘要，不是产品结果'
    $ev=@{build='BCM-Test-17';coverage=@{metric='branch';actual=84;artifact='training.txt'};points=@(@{id='before';testcase='UT_LAMP_002';outcome='通过';observation='教学：第19次不置位';artifact='training.txt'})}
    $ep=Join-Path $ed 'manifest.json';PutText $ep (JsonText $ev)
    $ev.points[0].artifact='manifest.json';PutText $ep (JsonText $ev)
    Refuses {& $cli report @a} '不能作为自身'
    $ev.points[0].artifact='empty.txt';PutText (Join-Path $ed 'empty.txt') '';PutText $ep (JsonText $ev)
    Refuses {& $cli report @a} '证据文件为空'
    $ev.points[0].artifact='training.txt';PutText $ep (JsonText $ev)
    & $cli report @a|Out-Null;Check ((& $cli status @a).state -like '*未完成') '不能将未达标的结构覆盖当通过'
    $ev.coverage.actual=85;PutText $ep (JsonText $ev);& $cli report @a|Out-Null
    Check ((& $cli status @a).state -ceq '已有报告：通过') '真实判定逻辑的合成正例'
    $ev.points[0].outcome='失败';PutText $ep (JsonText $ev);& $cli report @a|Out-Null
    Check ((& $cli status @a).state -ceq '已有报告：不通过') '判定点失败优先于 JUnit 行通过'
    PutText (Join-Path $ed 'training.txt') '教学证据已修订'
    Check ((& $cli status @a).state -like '报告待更新*') '原始工程附件修改使报告失效'

    $qt=Join-Path $box '08_SWE6_VT';$c=LoadJson (Join-Path $qt 'config\project.json')
    $c.upstream.dir=Join-Path $kit '08_SWE6_VT\examples\灯光雨刮示例\upstream';$c.upstream.cr_dir='';$c.upstream.prefixes=@('SW_REQ_WIPE_006')
    PutText (Join-Path $qt 'config\project.json') (JsonText $c)
    $a=@{Workspace=$box;Step='SWE6';Case='CR-EX'};& $cli pack @a|Out-Null
    $rd=Join-Path $qt 'runs\CR-EX\r01';Reply $rd @{changes=@();questions=@();resolved=@();other=@(@{kind='not_applicable';why='建议转分析验证，尚待负责人判断';refs=@('SW_REQ_WIPE_006')});handoff='待确认'}
    & $cli export @a|Out-Null;& $cli advance @a|Out-Null
    Check ((& $cli status @a).state -ceq '待例外审核' -and ![IO.Directory]::Exists((Join-Path $rd '合入'))) '零 CR 行也不能跳过排除审核'
    Refuses {& $cli merge @a} '例外审核未完成'
    Check (@(& $cli exceptions @a|Where-Object {$_.kind -ceq '审核例外'}).Count -eq 1) '集中列出唯一未决排除'
    EditCells (Join-Path $rd 'CR_CR-EX_r01.xlsx') '例外审核' {param($rows,$h)$rows[0][$h['处理结论']]='待验证';$rows[0][$h['确认人']]='教学负责人';$rows[0][$h['依据或跟踪单']]='DEMO-15'}
    & $cli advance @a|Out-Null;& $cli report @a|Out-Null;Check ((& $cli status @a).state -like '*未完成') '具名延期不能等于通过或范围外'

    $a.Case='CR-RISK';PutText (Join-Path $qt 'config\cases\CR-RISK.engineering.json') (JsonText @{build='TEST-1';risk_ids=@('SW_REQ_WIPE_006')})
    & $cli pack @a|Out-Null;$rd=Join-Path $qt 'runs\CR-RISK\r01'
    $tc=@{key='T-RISK';op='add';module='雨刮管理';title='间歇申请';fields=@{'测试方法'='时序测试';'测试环境'='SIL';'测试步骤'='设置间歇档并计时';'预期结果'='请求间隔 8 s'};upstream=@('SW_REQ_WIPE_006');refs=@('SW_REQ_WIPE_006');why='验收构造';impact='软件验证';confidence='高'}
    Reply $rd @{changes=@($tc);questions=@();resolved=@();other=@();handoff='审核变更'};& $cli export @a|Out-Null
    EditCells (Join-Path $rd 'CR_CR-RISK_r01.xlsx') 'CR' {param($rows,$h)$rows[0][$h['评审结论']]='退回';$rows[0][$h['评审人']]='教学负责人'}
    Check ((& $cli status @a).state -ceq '待例外审核') '退回最后一条覆盖后新暴露高风险缺口'
    Refuses {& $cli merge @a} '例外审核未完成'

    $results=@(@{id='IT1';up=@('IF1');result='通过';ver='B'})
    $eng=[pscustomobject]@{build='B';interfaces=@([pscustomobject]@{id='IF1';writer='washer';readers=@('wiper')})}
    $i=[pscustomobject]@{testcase='IT1';boundary='IF1';real=@('washer');stubs=@('wiper');stimulus='washer.request';observe='wiper.input';artifact='log'}
    $bundle=@{data=[pscustomobject]@{build='B';integrations=@($i)}}
    Check ((EngineeringVerdicts SWE5 $eng $bundle $results @()).issues.Count -gt 0) '桩替代被测组件时不得通过'
    $i.real=@('washer','wiper');$i.stubs=@('io')
    Check ((EngineeringVerdicts SWE5 $eng $bundle $results @()).issues.Count -eq 0) '真实发送接收与观测位置明确'
    $eng=[pscustomobject]@{build='B'}
    $criteria=@([pscustomobject]@{id='start';testcase='T';upstream='R';criterion='触发'},[pscustomobject]@{id='restore';testcase='T';upstream='R';criterion='恢复'})
    $rs=@([pscustomobject]@{id='T';up=@('R');result='通过';ver='B'})
    $ev=@{data=[pscustomobject]@{build='B';points=@([pscustomobject]@{id='start';testcase='T';outcome='通过';observation='已触发';artifact='log'})}}
    $judged=EngineeringVerdicts SWE6 $eng $ev $rs $criteria
    Check ($judged.upstream.R -ceq '未完成' -and ($judged.issues -join '') -like '*restore*') 'SWE.6 用例通过但未观察恢复行为时，该需求仍未完成'
    $ev.data.points+=@([pscustomobject]@{id='restore';testcase='T';outcome='通过';observation='已恢复';artifact='log'})
    Check ((EngineeringVerdicts SWE6 $eng $ev $rs $criteria).issues.Count -eq 0) '同一用例可提供多个不同验收点的观测'
    $feedback=@(FeedbackItems ([pscustomobject]@{questions=@([pscustomobject]@{key='Q-FIRST';question='首次进入间歇档是否刮刷';feedback_to='SWE1';refs=@('SW_REQ_WIPE_006')})}) SWE3)
    Check ($feedback.Count -eq 1 -and $feedback[0].to -ceq 'SWE1') '用户可见的首次动作需要需求裁决'
    'SWE 审核反例、仅接口 / 仅标定两条合成试点、排除审核与构建证据验收通过。'
}finally{if([IO.Directory]::Exists($box)){[IO.Directory]::Delete($box,$true)}}
