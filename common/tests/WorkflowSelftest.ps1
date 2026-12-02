$ErrorActionPreference='Stop'
$kit=Split-Path (Split-Path $PSScriptRoot)
$entry=Join-Path $kit 'aivf.ps1'
. (Join-Path $kit 'common\OfficeXml.ps1')
. (Join-Path $kit 'common\StepCore.ps1')
. (Join-Path $kit 'common\Sources.ps1')
$work=Join-Path ([IO.Path]::GetTempPath()) ('aivf-flow-'+[guid]::NewGuid().ToString('N'))
$case='CR-FLOW'
function Check($ok,$msg){if(!$ok){throw "工作流自检失败：$msg"}}
function Refuses([scriptblock]$action,$reason){
    try{& $action|Out-Null}catch{if($_.Exception.Message -like "*$reason*"){return};throw}
    throw "应拒绝：$reason"
}
function SetBook($path,$s,$headers,$rows){
    $temp="$path.new.xlsx";try{WriteBook $temp $s $headers @($headers|ForEach-Object {20}) $rows;[IO.File]::Copy($temp,$path,$true)}finally{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}
}
function EditRows($path,$sheet,[scriptblock]$edit){
    $all=@(ReadSheets $path $sheet);$columns=@{};foreach($k in $all[0].cells.Keys){$columns[$all[0].cells[$k]]=$k}
    $rows=@($all|Select-Object -Skip 1|ForEach-Object {$_.cells})
    & $edit $rows $columns
    $temp="$path.new.xlsx";try{$null=RewriteSheet $path $temp $sheet $rows;[IO.File]::Copy($temp,$path,$true)}finally{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}
}
function SendDraft($round,$draft){
    $path=Join-Path $swe "runs\$case\$round"
    $draft.token=HashText ([IO.File]::ReadAllText((Join-Path $path 'meta\snapshot.json')))
    PutText (Join-Path $path 'reply.json') (JsonText $draft)
}
try{
    & $entry init -Workspace $work|Out-Null
    Refuses {& $entry init -Workspace $work} '不覆盖'
    $sharedPath=Join-Path $work 'project.json';$shared=LoadJson $sharedPath
    $shared.project='验收';$shared.variant='ZCU-A';$shared.software='BCM';$shared.baseline_version='B1';$shared.review_reuse=$true
    PutText $sharedPath (JsonText $shared)
    $sys=Join-Path $work '01_SYS2_REQ';$arc=Join-Path $work '02_SYS3_ARCH';$swe=Join-Path $work '03_SWE1_REQ'
    $old=Join-Path $sys '前一版';[void][IO.Directory]::CreateDirectory($old)
    Copy-Item -Path (Join-Path $sys 'baseline\*.xlsx') -Destination $old
    $sysCols=@(FmtCols (StepSpec SYS2))+@('安全等级')
    $oldRows=@(,@('1','灯光'));$newRows=@(,@('1','灯光'))
    $ids=@(1..5|ForEach-Object {'SYS_REQ_EXTL_{0:D3}' -f $_})
    foreach($i in 0..4){
        if($i -ne 2){$oldRows+=,@('1',"条目$i",$ids[$i],'门限 10 ms','读取信号','旧来源','QM')}
        if($i -ne 1){$newRows+=,@('1',"条目$i",$ids[$i],$(if(!$i){'门限 20 ms'}else{'门限 10 ms'}),'读取信号','新来源',$(if($i -eq 4){'ASIL A'}else{'QM'}))}
    }
    $bulk=@(,@('9','与本 CR 无关的条目'))
    foreach($i in 10..129){$bulk+=,@('9',"其他 $i",('SYS_REQ_EXTL_{0:D3}' -f $i),('未变化的项目内容'*70),'读取信号','','QM')}
    SetBook (Join-Path $old '灯光_系统需求.xlsx') '系统需求' $sysCols ($oldRows+$bulk)
    SetBook (Join-Path $sys 'baseline\灯光_系统需求.xlsx') '系统需求' $sysCols ($newRows+$bulk)

    $aCols=@(FmtCols (StepSpec SYS3));$an='公共_系统架构.xlsx'
    $aOld=Join-Path $arc '前一版';[void][IO.Directory]::CreateDirectory($aOld)
    $others=@('1','其他软件','SYS_ARC_COM_009','系统元素','软件','其他软件','','','',$ids[2],'')
    $bcm=@('1','BCM','SYS_ARC_COM_002','系统元素','软件','BCM','','','',$ids[0],'')
    SetBook (Join-Path $aOld $an) '系统架构' $aCols @($bcm,$others)
    $bcm[9]="$($ids[0])、$($ids[3])";SetBook (Join-Path $arc "baseline\$an") '系统架构' $aCols @($bcm,$others)
    $stepCfg=Join-Path $swe 'config\project.json';$sc=LoadJson $stepCfg
    $sc.architecture=[pscustomobject]@{dir='..\02_SYS3_ARCH\baseline';files=@($an);elements=@('SYS_ARC_COM_002')}
    PutText $stepCfg (JsonText $sc)
    $scopeFile=Join-Path $swe "config\cases\$case.json"
    $scope=[ordered]@{upstream=@{previous_dir='..\01_SYS2_REQ\前一版'};architecture=@{previous_dir='..\02_SYS3_ARCH\前一版'}}
    PutText $scopeFile (JsonText $scope)
    $static=Join-Path $swe 'references\BCM接口.txt';PutText $static '接口定义版本 V1'
    $argsSw=@{Step='SWE1';Case=$case;Workspace=$work}
    & $entry advance @argsSw|Out-Null
    $r1=Join-Path $swe "runs\$case\r01";$snap=LoadJson (Join-Path $r1 'meta\snapshot.json')
    $items=@{};foreach($it in $snap.system){$items[$it.id]=$it}
    Check ($snap.mode -ceq '增量' -and @($snap.system|Where-Object focus).Count -eq 4) '无需上游 CR 表即可确定四个需处理的 ID'
    Check ($items[$ids[0]].change.op -ceq '变更' -and $items[$ids[1]].obsolete -and $items[$ids[1]].change.op -ceq '废止' -and $items[$ids[2]].change.op -ceq '新增' -and !$items[$ids[2]].focus) '新增、物理移除、分配给其他软件'
    Check ($items[$ids[3]].change.op -ceq '关联变化' -and $items[$ids[4]].attributes.'安全等级' -ceq 'ASIL A' -and $items[$ids[4]].change.op -ceq '变更') '仅架构分配或属性变化也进入分析'
    Check ((FileHash $static) -ceq (FileHash (Join-Path $r1 'input\_参考资料\BCM接口.txt'))) '常驻参考资料随轮次归档'
    $task=[IO.File]::ReadAllText((Join-Path $r1 'task.md'));$json=$task.Substring($task.LastIndexOf('```json')+7).Trim().TrimEnd([char]96);$v=ConvertFrom-Json $json
    Check (@($v.system_requirements|Where-Object index_only).Count -eq 120 -and @($v.system_requirements|Where-Object {$_.focus -and $_.index_only}).Count -eq 0) '大任务保留全部 focus 正文，背景仅作索引'
    $fullCase='CR-FULLVIEW';$scope.task_context='full';PutText (Join-Path $swe "config\cases\$fullCase.json") (JsonText $scope)
    & $entry pack -Workspace $work -Step SWE1 -Case $fullCase|Out-Null
    $full=[IO.File]::ReadAllText((Join-Path $swe "runs\$fullCase\r01\task.md"))
    Check ($task.Length -lt $full.Length*0.5) "实际发给 AI 的任务包应减少至少一半：$($task.Length)/$($full.Length)"
    "SWE.1：任务正文 $($full.Length) → $($task.Length) 字符，保留 4 条 focus 和完整快照"
    $a=@{key='A';op='add';module='灯光管理';title='灯光门限';text='BCM 应检查灯光门限。';criterion='以 20 ms 检查';upstream=@($ids[0],$ids[3]);refs=@($ids[0],$ids[3],'SYS_ARC_COM_002');why='按分配更新';impact='对应单元与测试';confidence='高'}
    $b=@{key='B';op='add';module='雨刮管理';title='诊断';text='BCM 应检查输入有效性。';criterion='验证故障上报';upstream=@($ids[4]);refs=@($ids[4]);why='属性变更';impact='测试';confidence='中'}
    $draft=@{changes=@($a,$b);questions=@();resolved=@();other=@(@{kind='not_applicable';why='旧需求已经移除';refs=@($ids[1])});handoff='供评审'}
    $a.refs+='SYS_REQ_EXTL_010';SendDraft 'r01' $draft
    Refuses {& $entry export @argsSw} '仅有索引'
    $expandCase='CR-EXPAND';$expandConfig=Join-Path $swe "config\cases\$expandCase.json"
    $scope.task_context='related';PutText $expandConfig (JsonText $scope)
    & $entry pack -Workspace $work -Step SWE1 -Case $expandCase|Out-Null
    $expandRound=Join-Path $swe "runs\$expandCase\r01"
    PutText (Join-Path $expandRound 'reply.json') '{}'
    $scope.context_ids=@('SYS_REQ_EXTL_010');PutText $expandConfig (JsonText $scope)
    & $entry advance -Workspace $work -Step SWE1 -Case $expandCase|Out-Null
    $expanded=LoadJson (Join-Path $expandRound 'meta\snapshot.json')
    Check ($expanded.context_index -cnotcontains 'SYS_REQ_EXTL_010' -and @($expanded.project.context_ids) -ccontains 'SYS_REQ_EXTL_010' -and @(Get-ChildItem (Join-Path $swe "runs\$expandCase\_未完成") -Filter reply.json -Recurse).Count -eq 1) '调整范围后保留旧回复、重打包，不反复导入失效回复'
    $a.refs=@($ids[0],$ids[3],'SYS_ARC_COM_002')
    SendDraft 'r01' $draft;& $entry advance @argsSw|Out-Null
    $cr1=Join-Path $r1 "CR_${case}_r01.xlsx"
    EditRows $cr1 'CR' {param($rows,$h)foreach($row in $rows){$row[$h['评审结论']]='采纳';$row[$h['评审人']]='测试评审人'}}
    & $entry pack @argsSw|Out-Null;SendDraft 'r02' $draft;& $entry export @argsSw|Out-Null
    $r2=Join-Path $swe "runs\$case\r02";$cr2=Join-Path $r2 "CR_${case}_r02.xlsx"
    $reviews=@(RecordRows $cr2 'CR' @('评审人','评审结论'))
    Check (@($reviews|Where-Object {$_.data['评审人'] -ceq '测试评审人' -and $_.data['评审结论'] -ceq '采纳'}).Count -eq 2) '完全相同的草案、基线和依据可沿用明确的人审结论'
    PutText $static '接口定义版本 V2'
    & $entry pack @argsSw|Out-Null;SendDraft 'r03' $draft;& $entry export @argsSw|Out-Null
    $r3=Join-Path $swe "runs\$case\r03";$cr3=Join-Path $r3 "CR_${case}_r03.xlsx"
    Check (!@(RecordRows $cr3 'CR' @('评审人')|Where-Object {$_.data['评审人']}).Count) '参考资料变化后必须重新审核，不能复制签名'
    Refuses {& $entry merge @argsSw} '评审结论'
    EditRows $cr3 'CR' {param($rows,$h)foreach($row in $rows){$row[$h['评审结论']]='采纳';$row[$h['评审人']]='本轮评审人'}}
    & $entry advance @argsSw|Out-Null
    $out=Join-Path $r3 '合入';$manifest=LoadJson (Join-Path $out 'release.json')
    Check ($manifest.files.Count -eq 2 -and @($manifest.files|Where-Object updated).Count -eq 2) '生成两份审核后的基线而不是直接发布'
    $one=Join-Path $swe "baseline\$($manifest.files[0].file)";$two=Join-Path $swe "baseline\$($manifest.files[1].file)"
    & $entry publish @argsSw|Out-Null;Check ((FileHash $one) -ceq $manifest.files[0].before) '预检不写基线'
    $original=[IO.File]::ReadAllBytes($two);[IO.File]::AppendAllText($two,'模拟另一个 CR 写入')
    Refuses {& $entry publish @argsSw -Apply} '被其他变更修改'
    Check ((FileHash $one) -ceq $manifest.files[0].before) '第二份发生冲突时第一份也不应写入'
    [IO.File]::WriteAllBytes($two,$original)
    & $entry publish @argsSw -Apply|Out-Null;& $entry publish @argsSw -Apply|Out-Null
    Check ((FileHash $one) -ceq $manifest.files[0].after -and (FileHash $two) -ceq $manifest.files[1].after -and @(Get-ChildItem (Join-Path $r3 '发布备份') -File -Recurse).Count -eq 2) '显式发布可重复执行，不产生重复备份'
    $edges=@(& $entry trace -Workspace $work -Step SYS2 -Id $ids[0])
    Check (@($edges|Where-Object {$_.downstream -like 'SWE1:*' -and $_.state -ceq '与审核依据一致'}).Count -eq 1) '从系统需求反查已发布的软件需求，核对实际引用的上游版本'
    $upBook=Join-Path $sys 'baseline\灯光_系统需求.xlsx';$saved=[IO.File]::ReadAllBytes($upBook)
    EditRows $upBook '系统需求' {param($rows,$h) $rows[1][$h['需求内容']]='门限已改为 250 ms'}
    $stale=@(& $entry trace -Workspace $work -Step SYS2 -Id $ids[0]|Where-Object {$_.downstream -like 'SWE1:*'})
    Check ($stale[0].state -ceq '上游已变，待复核' -and $stale[0].current -ceq '当前上游内容一致') '当前同源不能证明下游按新版审核'
    [IO.File]::WriteAllBytes($upBook,$saved)
    & $entry advance -Workspace $work -Step SWE2 -Case $case|Out-Null
    $down=LoadJson (Join-Path $work "04_SWE2_ARCH\runs\$case\r01\meta\snapshot.json")
    Check ($down.mode -ceq '增量' -and @($down.up_items|Where-Object focus).Count -eq 2) '下游无需复制 CR 表，读取已发布版本'
    Check ((& $entry status @argsSw).state -like '已发布*') '全链看板显示发布记录'
    $priorSoftware=Join-Path $swe 'B0';[void][IO.Directory]::CreateDirectory($priorSoftware)
    foreach($bak in Get-ChildItem (Join-Path $r3 '发布备份') -File -Recurse){[IO.File]::Copy($bak.FullName,(Join-Path $priorSoftware $bak.Name))}
    PutText (Join-Path $work '04_SWE2_ARCH\config\cases\CR-SWDIFF.json') (JsonText @{upstream=@{previous_dir='..\03_SWE1_REQ\B0'}})
    & $entry advance -Workspace $work -Case CR-SWDIFF -Step SWE2|Out-Null
    $generic=LoadJson (Join-Path $work '04_SWE2_ARCH\runs\CR-SWDIFF\r01\meta\snapshot.json')
    Check ($generic.mode -ceq '增量' -and @($generic.up_items|Where-Object {$_.focus -and $_.change.op -ceq '新增'}).Count -eq 2) '通用引擎也能直接使用两版软件基线'
    PutText (Join-Path $work '04_SWE2_ARCH\config\cases\CR-NODIFF.json') (JsonText @{upstream=@{previous_dir='..\03_SWE1_REQ\baseline'}})
    $skip=@(& $entry advance -Workspace $work -Case CR-NODIFF -Step SWE2)
    Check (($skip -join '') -like '*没有需要本步骤处理的变化*' -and ![IO.Directory]::Exists((Join-Path $work '04_SWE2_ARCH\runs\CR-NODIFF\r01'))) '两版一致不创建空轮次、不退成全量'

    $archRound=Join-Path $arc 'runs\CR-ARCH\r01'
    [void][IO.Directory]::CreateDirectory((Join-Path $archRound '合入'));[void][IO.Directory]::CreateDirectory((Join-Path $archRound 'meta'))
    $archBook=Join-Path $archRound 'CR_CR-ARCH_r01.xlsx'
    SetBook $archBook 'CR' @('系统架构ID','评审结论') @(,@('SYS_ARC_COM_002','采纳'))
    $asnap=Join-Path $archRound 'meta\snapshot.json'
    PutText $asnap (JsonText @{project=$shared;baseline=@(@{id='SYS_ARC_COM_002';type='系统元素';fields=@{'元素类别'='软件'};upstream=@($ids[0],$ids[4])})})
    PutText (Join-Path $archRound '合入\release.json') (JsonText @{case='CR-ARCH';run='r01';review=(FileHash $archBook);snapshot=(FileHash $asnap);files=@(@{file=$an;after=(FileHash (Join-Path $arc "baseline\$an"))})})
    $sc.architecture|Add-Member -NotePropertyName cr_dir -NotePropertyValue '..\02_SYS3_ARCH\runs' -Force
    PutText $stepCfg (JsonText $sc)
    & $entry advance -Workspace $work -Case CR-ARCH -Step SWE1|Out-Null
    $archRun=Join-Path $swe 'runs\CR-ARCH\r01'
    $archFocus=@((LoadJson (Join-Path $archRun 'meta\snapshot.json')).system|Where-Object focus|ForEach-Object id)
    Check ($archFocus.Count -eq 3 -and $archFocus -ccontains $ids[4] -and $archFocus -ccontains $ids[3] -and (FileHash $archBook) -ceq (FileHash (Join-Path $archRun 'input\_上游CR\SYS.3\CR_CR-ARCH_r01.xlsx'))) '同一 CR 的 SYS.3 前后分配均触发 SWE.1'

    $testArgs=@{Workspace=$work;Step='SWE6';Case=$case}
    & $entry advance @testArgs|Out-Null
    $testRound=Join-Path $work "08_SWE6_VT\runs\$case\r01"
    $testSnap=LoadJson (Join-Path $testRound 'meta\snapshot.json');$swIds=@($testSnap.up_items|ForEach-Object id)
    $changes=@(foreach($i in 0..2){
        $u=$swIds[$i%2]
        @{key="T-$i";op='add';module='灯光管理';title="场景 $i";fields=@{'测试方法'='需求测试';'测试环境'='SIL';'测试步骤'="读出信号 $i";'预期结果'="信号值等于 $i"};upstream=@($u);refs=@($u);why='按软件需求验证';impact='软件验证';confidence='高'}
    })
    $testDraft=@{token=(HashText ([IO.File]::ReadAllText((Join-Path $testRound 'meta\snapshot.json'))));changes=$changes;other=@();questions=@();resolved=@();handoff='待审核'}
    PutText (Join-Path $testRound 'reply.json') (JsonText $testDraft)
    & $entry advance @testArgs|Out-Null
    EditRows (Join-Path $testRound "CR_${case}_r01.xlsx") 'CR' {param($rows,$h)foreach($row in $rows){$row[$h['评审结论']]='采纳';$row[$h['评审人']]='测试评审人'}}
    & $entry advance @testArgs|Out-Null
    $xf=Join-Path $testRound "合入\测试结果_${case}_r01.xlsx";$before=FileHash $xf
    $testIds=@((LoadJson (Join-Path $testRound 'meta\execution.json')).rows|ForEach-Object id)
    $xml=Join-Path $work 'test-results.xml';$import=@{Results=$xml;Version='1.0';Tester='CI';Date='2026-01-02'}
    PutText $xml "<testsuite><testcase name='$($testIds[0])'/><testcase name='UNKNOWN'/></testsuite>"
    Refuses {& $entry import-results @testArgs @import} '不在本轮执行范围';Check ((FileHash $xf) -ceq $before) '未知 ID 导致整次导入拒绝'
    PutText $xml "<testsuite failures='1'><testcase name='$($testIds[0])'/></testsuite>"
    Refuses {& $entry import-results @testArgs @import} '汇总与逐用例结果不一致'
    foreach($counts in @("tests='1' skipped='1'","tests='2'","disabled='1'")){
        PutText $xml "<testsuites $counts><testsuite><testcase name='$($testIds[0])'/></testsuite></testsuites>"
        Refuses {& $entry import-results @testArgs @import} '汇总与逐用例结果不一致'
        Check ((FileHash $xf) -ceq $before) '矛盾的汇总不得改变原执行表'
    }
    PutText $xml "<testsuite><testcase name='$($testIds[0])'/><testcase name='$($testIds[1])'><failure message='期望值不符'/></testcase><testcase name='$($testIds[2])'><skipped/></testcase></testsuite>"
    & $entry import-results @testArgs @import|Out-Null;Refuses {& $entry import-results @testArgs @import} '不覆盖'
    $result=@(RecordRows $xf '测试结果' @('执行结果','实际结果','软件版本'))
    Check ($result[0].data['执行结果'] -ceq '通过' -and $result[1].data['实际结果'] -ceq '期望值不符' -and $result[2].data['执行结果'] -ceq '未执行') 'JUnit 不得把失败或跳过当成通过'
    & $entry report @testArgs|Out-Null
    Check ((& $entry status @testArgs).state -ceq '已有报告：不通过') '失败结论'
    EditRows $xf '测试结果' {param($rows,$h)foreach($row in $rows){$row['F']='通过'};$rows[0]['H']='2.0'}
    Check ((& $entry status @testArgs).state -like '报告待更新*') '过期报告不能作为本次结论'
    & $entry report @testArgs|Out-Null
    Check ((& $entry status @testArgs).state -ceq '已有报告：未完成') '即使行行通过，混版本也不能出通过报告'
    '工作区、外部差异、架构分配、索引、评审、发布、追溯、JUnit 到报告自检通过。'
}finally{if([IO.Directory]::Exists($work)){[IO.Directory]::Delete($work,$true)}}
