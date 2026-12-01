[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('^[A-Z0-9]{2,8}$')][string]$Step,
    [Parameter(Mandatory)][string]$StepRoot,
    [Parameter(Mandatory,Position=0)][ValidateSet('run','pack','export','merge','show','status','report','templates')][string]$Action,
    [ValidatePattern('^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$')][string]$Case,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Run,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Previous
)
# 通用步骤引擎：按 common\steps\<步骤>.json 的定义执行 V 模型中的一个步骤——读取上游基线与上游 CR 表、生成任务包、
# 校验 AI 回复、生成 CR／PR 表、按审核结论合入新版基线（测试类步骤另有测试结果记录与测试报告）。
# 由各步骤目录下的脚本（如 swe6.ps1）调用；templates 为维护用动作，按步骤定义重新生成 templates\ 下的模板。
$ErrorActionPreference='Stop'
if($PSVersionTable.PSEdition -eq 'Core'){
    # 基于 Windows PowerShell 5.1 开发和验证；在 PowerShell 7 中调用时转交 Windows PowerShell 执行，保证结果一致
    $wps=Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if(!(Test-Path -LiteralPath $wps)){throw '本工具需要 Windows PowerShell 5.1（powershell.exe）'}
    $relay=@('-NoProfile','-ExecutionPolicy','Bypass','-File',$PSCommandPath,'-Step',$Step,'-StepRoot',$StepRoot,'-Action',$Action)
    foreach($k in 'Case','Run','Previous'){if($PSBoundParameters.ContainsKey($k)){$relay+=@("-$k",[string]$PSBoundParameters[$k])}}
    & $wps @relay
    if($LASTEXITCODE){throw "执行失败（退出码 $LASTEXITCODE）"}
    return
}
$root=[IO.Path]::GetFullPath($StepRoot)
$common=$PSScriptRoot
. (Join-Path $common 'OfficeXml.ps1')
. (Join-Path $common 'Inputs.ps1')
. (Join-Path $common 'AiClient.ps1')

function Arr($x){$x|Where-Object {$null -ne $_}}
function StepSpec($code){
    $p=Join-Path $common "steps\$code.json"
    if(!(Test-Path -LiteralPath $p)){throw "找不到步骤定义：common\steps\$code.json"}
    LoadJson $p
}
# 基线标准列：章节号、标题、ID、各字段、追溯列（有时）、来源追溯
function FmtCols($fmt){$c=@('章节号','标题',[string]$fmt.id_col)+@($fmt.fields|ForEach-Object {[string]$_.name});if($fmt.up_col){$c+=[string]$fmt.up_col};$c+'来源追溯'}

$spec=StepSpec $Step
if($spec.external){throw "$($spec.step) 由其自身的脚本执行，不使用通用步骤引擎"}
$ToolVersion=[string]$spec.version
$Tool=".\$($spec.script)"
$StepTitle="$($spec.step) $($spec.title)"
$IsTest=($spec.kind -ceq 'test')
$Item=[string]$spec.item
$IdCol=[string]$spec.id_col;$UpCol=[string]$spec.up_col
$TypeField=[string]$spec.type_field
$Fields=@($spec.fields)
$FN=@($Fields|ForEach-Object {[string]$_.name})
$FieldOf=@{};foreach($f in $Fields){$FieldOf[[string]$f.name]=$f}
$MainField=[string](@($Fields|Where-Object {$_.main})[0].name)
$RefFields=@($Fields|Where-Object {$_.ref})
$BaseCols=@(FmtCols $spec)
$UpSpec=StepSpec $spec.upstream.format
$UpName=[string]$spec.upstream.name
$UpTypes=@(Arr $spec.upstream.types)
$UpRequired=[bool]$spec.upstream.required
$CtxSpec=$null;$CtxName=''
if($spec.context){$CtxSpec=StepSpec $spec.context.format;$CtxName=[string]$spec.context.name}
# 字段取值：步骤定义中的默认取值；可配置的字段可由项目 config 的 field_values 覆盖
$FieldVals=@{};foreach($f in $Fields){if($f.values){$FieldVals[[string]$f.name]=@($f.values|ForEach-Object {[string]$_})}}

$crH=@('CR编号','轮次','条目键','操作','AI置信度','模块','基线文档','章节号',$IdCol,'标题','变更前内容')+$FN+@("变更前$UpCol",$UpCol,'属性','变更理由','影响分析','审核关注点','依据来源','评审结论','评审意见','评审人')
$crW=@(16,8,22,8,10,10,22,9,20,22,44)+@($Fields|ForEach-Object {if($_.width){[int]$_.width}else{30}})+@(22,22,22,36,30,30,44,14,30,12)
$prH=@('CR编号','轮次','PR编号','模块','待澄清问题','影响范围','依据来源','建议选项（可空）','项目方答复','答复人','修订输入位置（可空）')
$prW=@(16,8,22,10,50,40,44,40,48,16,30)
# 评审人可编辑的列（工作表其余单元格锁定；保护不设密码，仅防误改）
$crEdit=@('章节号','标题')+$FN+@($UpCol,'属性','变更理由','影响分析','审核关注点','评审结论','评审意见','评审人')
$prEdit=@('项目方答复','答复人','修订输入位置（可空）')
# 合入时与 AI 草案比对、评审人改动后须选「修改后采纳」的列
$crReviewEdit=@('章节号','标题')+$FN+@($UpCol,'属性')
# 废止的条目：主字段加此前缀，ID 保留、不再复用
$ObsoleteMark='【已废止】'
# 写法自动检查：占位词直接退回 AI 修正；模糊用语写入审核关注点
$PlaceholderPattern='待定|待确认|TBD|TBC|XXX'
$VaguePattern='尽量|尽可能|适当|合理|大约|约\s*\d|左右|等等|及时|快速|友好'
$confLevels=@('高','中','低')
$reviewValues=@('采纳','修改后采纳','退回')
$trH=@('来源编号','类型','文件','位置','原文','本轮变化','处理结果','对应条目','说明')
$trW=@(22,10,26,18,60,12,14,30,44)
# 测试类步骤：合入时生成的测试结果记录表（回归范围内的用例），测试人员填写后运行 report 生成测试报告
$exH=@($IdCol,'标题','基线文档',$UpCol,'本 CR 变化','执行结果','实际结果','软件版本','执行日期','执行人','备注')
$exW=@(22,26,24,26,10,10,44,14,12,12,30)
$exEdit=@('执行结果','实际结果','软件版本','执行日期','执行人','备注')
$exValues=@('通过','失败','阻塞','未执行')

function LintText($t){
    $v=@([regex]::Matches($t,$VaguePattern)|ForEach-Object Value|Select-Object -Unique)
    if($v.Count){"含模糊用语「$($v -join '」「')」，请确认可验证"}
}
function CI($name){$i=[array]::IndexOf($crH,$name);if($i -lt 0){throw "CR 表没有「$name」列"};$i}
function ColNums($headers,$names){@(foreach($n in $names){$i=[array]::IndexOf($headers,$n);if($i -lt 0){throw "表头没有「$n」列"};$i+1})}
function CrSheet($rows){@{name='CR';headers=$crH;widths=$crW;rows=$rows;highlight=@(@{col=(CI 'AI置信度')+1;values=[ordered]@{'低'=0;'中'=1}});dropdown=@(@{col=(CI '评审结论')+1;list=$reviewValues});editable=(ColNums $crH $crEdit);protect=$true}}
function PrSheet($rows){@{name='PR';headers=$prH;widths=$prW;rows=$rows;editable=(ColNums $prH $prEdit);protect=$true}}
function ExSheet($rows){@{name='测试结果';headers=$exH;widths=$exW;rows=$rows;highlight=@(@{col=[array]::IndexOf($exH,'执行结果')+1;values=[ordered]@{'失败'=0;'阻塞'=1}});dropdown=@(@{col=[array]::IndexOf($exH,'执行结果')+1;list=$exValues});editable=(ColNums $exH $exEdit);protect=$true}}
function Need($o,$fields,$where){
    foreach($f in $fields){
        if($o.$f -isnot [string] -or [string]::IsNullOrWhiteSpace($o.$f)){throw "$where 缺少非空文本字段：$f"}
    }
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
function ChapterKey($ch){
    if(!$ch){return 'ZZZZZZZZ'}
    (@($ch.Split('.')|ForEach-Object {if($_ -match '^[0-9]+$'){'{0:D6}' -f [int]$_}else{$_}}) -join '.')
}
# 判断两份配置是否一致（CR 编号与 AI 接口设置不影响分析结果，不参与比较）
function ProjectSig($p){$o=[ordered]@{};foreach($x in $p.PSObject.Properties){if(@('case','ai') -cnotcontains $x.Name){$o[$x.Name]=$x.Value}};JsonText $o}
function CustomerFiles($dir){
    if(!(Test-Path -LiteralPath $dir -PathType Container)){return}
    $all=@(Get-ChildItem -LiteralPath $dir -File -Recurse|Where-Object {!$_.Name.StartsWith('.') -and !$_.Name.StartsWith('~$') -and $_.Name -cne 'README.md'})
    $rel=@{};foreach($f in $all){$rel[$f.FullName.Substring($dir.Length).TrimStart('\')]=$f}
    [string[]]$names=@($rel.Keys);[Array]::Sort($names,[StringComparer]::Ordinal)
    foreach($n in $names){[pscustomobject]@{rel=$n;file=$rel[$n]}}
}
# ID 列表：单元格中用「、」、逗号、分号或空白分隔
function SplitIds($s){([string]$s) -split '[、,，;；\s]+'|ForEach-Object {$_.Trim()}|Where-Object {$_}}
function IdList($ids){(@($ids)|Where-Object {$_}) -join '、'}
function IdKey($ids){[string[]]$a=@(@($ids)|Where-Object {$_}|Select-Object -Unique);[Array]::Sort($a,[StringComparer]::Ordinal);$a -join '、'}
function Applies($f,$type){$t=@(Arr $f.types);!$t.Count -or ($t -ccontains $type)}
# 字段值：从对象（快照中的 PSCustomObject 或有序字典）取出全部字段，缺少的为空字符串
function FieldMap($o){
    $m=[ordered]@{}
    foreach($n in $FN){
        $v=''
        if($null -ne $o){if($o -is [Collections.IDictionary]){if($o.Contains($n)){$v=[string]$o[$n]}}else{$p=$o.PSObject.Properties[$n];if($p){$v=[string]$p.Value}}}
        $m[$n]=$v
    }
    $m
}
function FieldsText($m){(@(foreach($n in $FN){if([string]$m[$n]){"$($n)：$($m[$n])"}})) -join "`n"}
function AttrMap($o){$m=[ordered]@{};if($o){if($o -is [Collections.IDictionary]){foreach($k in $o.Keys){$m[$k]=[string]$o[$k]}}else{foreach($p in $o.PSObject.Properties){$m[$p.Name]=[string]$p.Value}}};$m}
function FullPath($p,$base){if([IO.Path]::IsPathRooted($p)){[IO.Path]::GetFullPath($p)}else{[IO.Path]::GetFullPath((Join-Path $base $p))}}
# 紧凑 JSON：数组中每个元素占一行，便于按行分段阅读，又不含缩进空白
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

# ---------- 模板（维护用）：按步骤定义生成基线、CR、PR 表（测试类另有测试结果记录表）模板 ----------
function BaselineGuide{
    $r=@(
        ,@('用途',"$StepTitle 的$($Item)基线（标准格式）。每个模块（或一组相关模块）一份，放在项目库的固定位置，由 config\project.json 的 baseline_dir、modules 指定。")
        ,@('工作表',"「$($spec.sheet)」为数据表，名称不可修改；本页「填写说明」可删除。")
        ,@('固定列',"第 1 行为表头，A–$(ColumnName $BaseCols.Count) 列依次为：$($BaseCols -join '、')。列名和顺序不可修改。")
        ,@('章节标题行',"只填「章节号」和「标题」。章节号由数字和点组成（如 1、1.2），不重复，下级章节位于上级之后。")
        ,@('条目行',"「$IdCol」为本文档所属模块的 ID 前缀加数字（前缀见 config 的 modules，如前缀 XX_ 时为 XX_001）；「章节号」与其上方最近的章节标题行相同；「$MainField」不能为空。")
    )
    foreach($f in $Fields){
        $d=@();$t=@(Arr $f.types)
        if($t.Count){$d+="仅「$TypeField」为 $($t -join '、') 时填写"}
        $d+=if($f.required){'必填'}else{'可空'}
        if($f.values){$d+="取值：$(@($f.values) -join '／')$(if($f.configurable){'（项目可在 config 的 field_values 中调整）'})"}
        if($f.ref){$d+="填本文档或其他$($Item)基线中「$TypeField」为 $(@($f.ref.types) -join '／') 的条目 ID$(if($f.ref.multi){'，多个用「、」分隔'})"}
        if($f.hint){$d+=[string]$f.hint}
        $r+=,@("「$($f.name)」",($d -join '；'))
    }
    $r+=,@("「$UpCol」","追溯的$($UpName) ID，多个用「、」分隔$(if($UpTypes.Count){"；只能是类型为 $($UpTypes -join '／') 的条目"})$(if($UpRequired){'；每条至少一个'})。")
    $r+=,@('「来源追溯」','合入时由工具追加「CR 编号：依据 …」，无需手工填写。')
    $r+=,@('废止',"不删除行：「$MainField」开头加「$ObsoleteMark」，ID 保留、不再复用（由工具合入时处理）。")
    $r+=,@('属性列与自定义列',"$(ColumnName ($BaseCols.Count+1)) 列及之后可放项目配置的条目属性列（表头为属性名，取值见 config 的 attributes）和项目自定义列，工具原样保留。")
    $r+=,@('不支持','合并单元格、超链接、批注、套用表格格式。')
    ,$r
}
function WriteTemplates{
    $dir=Join-Path $root 'templates';[void][IO.Directory]::CreateDirectory($dir)
    $names=@($spec.baseline_template,'CR表_模板.xlsx','PR表_模板.xlsx');if($IsTest){$names+='测试结果_模板.xlsx'}
    foreach($n in $names){$p=Join-Path $dir $n;if(Test-Path -LiteralPath $p){[IO.File]::Delete($p)}}
    $bw=@(9,22,20)+@($Fields|ForEach-Object {if($_.width){[int]$_.width}else{30}})+@(24,36)
    WriteWorkbook (Join-Path $dir $spec.baseline_template) @(@{name=$spec.sheet;headers=$BaseCols;widths=$bw;rows=@()},@{name='填写说明';headers=@('项目','说明');widths=@(18,110);rows=(BaselineGuide);keyBold=$true})
    $cr=CrSheet @();$cr.protect=$false;WriteWorkbook (Join-Path $dir 'CR表_模板.xlsx') @($cr)
    $pr=PrSheet @();$pr.protect=$false;WriteWorkbook (Join-Path $dir 'PR表_模板.xlsx') @($pr)
    if($IsTest){$ex=ExSheet @();$ex.protect=$false;WriteWorkbook (Join-Path $dir '测试结果_模板.xlsx') @($ex)}
    "已生成模板：$((@($names)) -join '、')（templates\）"
}
if($Action -eq 'templates'){WriteTemplates;return}

# ---------- 配置 ----------
$cfgPath=Join-Path $root 'config\project.json'
if(!(Test-Path -LiteralPath $cfgPath)){throw '缺少 config\project.json'}
$cfg=LoadJson $cfgPath
if($Case){$cfg|Add-Member -NotePropertyName case -NotePropertyValue $Case -Force}
Need $cfg @('project','variant','baseline_version','software') 'config\project.json'
# 上游、关联基线：上游步骤合入后的新版基线（项目库中的固定位置，只读）；cr_dir 为上游步骤的 runs 目录，用于自动查找本 CR 的上游 CR 表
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
    $pre=@(Arr $c.prefixes|ForEach-Object {([string]$_).Trim()}|Where-Object {$_})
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
    [pscustomobject]@{key=$key;label=$label;fmt=$fmt;dir=$dir;docs=$docs;prefixes=$pre;crDir=$crDir;exclude=$exc}
}
function InScope($src,$id){!$src.prefixes.Count -or [bool]@($src.prefixes|Where-Object {$id.StartsWith($_,[StringComparison]::Ordinal)}).Count}
$UpSrc=SourceConfig $cfg.upstream 'upstream' $UpName $UpSpec
$CtxSrc=$null
if($CtxSpec -and $cfg.context -and $cfg.context.dir -is [string] -and $cfg.context.dir.Trim()){$CtxSrc=SourceConfig $cfg.context 'context' $CtxName $CtxSpec}
# 本步骤的基线：按模块分开的标准格式文档
if($cfg.baseline_dir -isnot [string] -or [string]::IsNullOrWhiteSpace($cfg.baseline_dir)){throw "config\project.json 的 baseline_dir 未填写：请填$($Item)基线文档所在目录（项目库中的固定位置，可写绝对路径或相对本步骤目录的路径）"}
$baseDir=FullPath $cfg.baseline_dir.Trim() $root
$modules=[ordered]@{};$prefixes=@{};$docs=[ordered]@{};$docOf=@{}
foreach($m in @($cfg.modules)){
    Need $m @('name','prefix','baseline_file') 'config\project.json 的 modules'
    if($modules.Contains($m.name)){throw "模块名重复：$($m.name)"}
    if($m.prefix -cnotmatch '^[A-Za-z][A-Za-z0-9_]*_$'){throw "模块 $($m.name) 的 ID 前缀须以字母开头、以下划线结尾：$($m.prefix)"}
    if($prefixes.ContainsKey($m.prefix)){throw "ID 前缀重复：$($m.prefix)"}
    if("$($m.digits)" -notmatch '^[1-9]$' -or "$($m.start)" -notmatch '^[1-9][0-9]{0,8}$'){throw "模块 $($m.name)：digits 应为 1–9，start 应为正整数"}
    if($null -ne $m.description -and $m.description -isnot [string]){throw "模块 $($m.name) 的 description 须为文本"}
    if($m.baseline_file -notlike '*.xlsx'){throw "模块 $($m.name) 的 baseline_file 须为 .xlsx 文件：$($m.baseline_file)"}
    $modules[$m.name]=$m;$prefixes[$m.prefix]=$true
    $path=FullPath $m.baseline_file.Trim() $baseDir;$dk=$path.ToLowerInvariant()
    if(!$docs.Contains($dk)){$docs[$dk]=[ordered]@{file=[IO.Path]::GetFileName($path);path=$path;modules=@()}}
    $docs[$dk].modules+=$m.name;$docOf[$m.name]=$docs[$dk].file
}
if(!$modules.Count){throw 'config\project.json 至少要配置一个模块'}
$docNames=@($docs.Values|ForEach-Object file);if(@($docNames|Select-Object -Unique).Count -ne $docNames.Count){throw '不同模块的基线文档不能同名但位于不同目录，请区分文件名'}
# 条目属性（可选）：基线标准列之后、表头为属性名的列；取值固定为枚举，AI 给出、工具校验、合入时写入
$attrs=[ordered]@{}
foreach($a in @(Arr $cfg.attributes)){
    Need $a @('name') 'config\project.json 的 attributes'
    if($attrs.Contains($a.name)){throw "属性重复：$($a.name)"}
    if($BaseCols -contains $a.name){throw "属性「$($a.name)」与基线标准列同名"}
    $vals=@(Arr $a.values|ForEach-Object {([string]$_).Trim()})
    if(!$vals.Count -or @($vals|Where-Object {!$_}).Count -or @($vals|Where-Object {$_ -match '[；;：:]'}).Count){throw "属性「$($a.name)」须配置取值列表 values（非空，且不含分号、冒号）"}
    if($null -ne $a.required -and $a.required -isnot [bool]){throw "属性「$($a.name)」的 required 须为 true 或 false"}
    $attrs[$a.name]=[ordered]@{name=$a.name;values=$vals;required=[bool]$a.required;description=[string]$a.description}
}
function AttrText($av){(@(foreach($k in $attrs.Keys){if($av -and $av.Contains($k) -and $av[$k]){"$k：$($av[$k])"}})) -join '；'}
if($null -ne $cfg.field_values){
    if($cfg.field_values -isnot [Management.Automation.PSCustomObject]){throw 'config\project.json 的 field_values 须为对象，如 {"测试环境": ["HIL", "台架"]}'}
    $can=@($Fields|Where-Object {$_.configurable}|ForEach-Object name)
    foreach($p in $cfg.field_values.PSObject.Properties){
        $f=$FieldOf[$p.Name]
        if(!$f -or !$f.configurable){throw "config\project.json 的 field_values 中「$($p.Name)」不是可配置取值的字段$(if($can.Count){"（可配置：$($can -join '、')）"})"}
        $v=@(Arr $p.Value|ForEach-Object {([string]$_).Trim()})
        if(!$v.Count -or @($v|Where-Object {!$_ -or $_ -match '[、,，;；\s]'}).Count -or @($v|Select-Object -Unique).Count -ne $v.Count){throw "config\project.json 的 field_values 中「$($p.Name)」须为不重复的非空取值列表，取值中不含分隔符和空格"}
        $FieldVals[$p.Name]=$v
    }
}
$ai=AiSettings $cfg

if(!$cfg.case){
    if($Action -eq 'status'){
        $dirs=@(if(Test-Path -LiteralPath (Join-Path $root 'runs')){Get-ChildItem -LiteralPath (Join-Path $root 'runs') -Directory|Where-Object {$_.Name -cmatch '^CR-'}})
        if(!$dirs.Count){"尚无任何 CR。运行 $Tool run -Case CR-编号 开始。";return}
        foreach($d in $dirs){"$($d.Name)：$(@(Get-ChildItem -LiteralPath $d.FullName -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}).Count) 轮（查看详情：$Tool status -Case $($d.Name)）"};return
    }
    throw "请指定 CR 编号：$Tool run -Case CR-012（一般与上游步骤的 CR 编号相同；也可在 config\project.json 填写 case 作为默认值）"
}
if($cfg.case -cnotmatch '^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$'){throw 'CR 编号应为 CR- 开头的英文数字编号，如 CR-012'}

$caseDir=Join-Path $root "runs\$($cfg.case)"
function RunDirs{
    if(!(Test-Path -LiteralPath $caseDir)){return}
    Get-ChildItem -LiteralPath $caseDir -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}|Sort-Object {[int]$_.Name.Substring(1)}
}
function IsExported($dir){Test-Path -LiteralPath (Join-Path $dir 'meta\register.json')}
function RoundTool($dir){$f=Join-Path $dir 'meta\snapshot.json';if(!(Test-Path -LiteralPath $f)){return ''};[string](LoadJson $f).tool}
function OutName($kind,$run){"${kind}_$($cfg.case)_$run.xlsx"}


# ---------- 读取上游或关联基线（标准格式，只读）：只取范围（prefixes）内的条目 ----------
function ReadSource($src){
    $fmt=$src.fmt;$cols=@(FmtCols $fmt);$items=New-Object 'System.Collections.Generic.List[object]';$list=@();$seen=@{}
    $fnames=@($fmt.fields|ForEach-Object {[string]$_.name});$tf=[string]$fmt.type_field
    $mainName=[string](@($fmt.fields|Where-Object {$_.main})[0].name)
    foreach($name in $src.docs.Keys){
        $path=$src.docs[$name]
        if(!(Test-Path -LiteralPath $path -PathType Leaf)){throw "找不到$($src.label)基线：$path`n请检查 config\project.json 的 $($src.key).dir 与 $($src.key).files（应指向 $($fmt.step) 合入后、项目库中的$($src.label)基线）。"}
        $rows=@(ReadSheets $path $fmt.sheet)
        $hdr=@($rows|Where-Object {$_.row -eq 1})[0]
        for($i=0;$i -lt $cols.Count;$i++){
            $col=ColumnName ($i+1);$got=if($hdr){([string]$hdr.cells[$col]).Trim()}else{''}
            if($got -cne $cols[$i]){throw "$($src.label)基线 $name 不是 $($fmt.step) 标准格式：工作表「$($fmt.sheet)」第 1 行 A–$(ColumnName $cols.Count) 列应依次为 $($cols -join '、')，$($col)1 现为「$got」"}
        }
        $n=0
        foreach($r in $rows){
            if($r.row -le 1){continue}
            $v=@(for($i=1;$i -le $cols.Count;$i++){([string]$r.cells[(ColumnName $i)]).Trim()})
            $id=$v[2];if(!$id){continue}
            $fm=[ordered]@{};for($j=0;$j -lt $fnames.Count;$j++){$fm[$fnames[$j]]=$v[3+$j]}
            if(!$fm[$mainName]){Warn "$($src.label)基线 $name 第 $($r.row) 行：$id 的「$mainName」为空，已跳过";continue}
            if(!(InScope $src $id)){continue}
            if($seen.ContainsKey($id)){throw "$($src.label) ID 重复：$id（$name 第 $($r.row) 行；另见 $($seen[$id])）"}
            $seen[$id]="$name 第 $($r.row) 行";$n++
            $it=[ordered]@{id=$id;file=$name;chapter=$v[0];title=$v[1]}
            if($tf){$it.type=$fm[$tf]}
            $it.fields=$fm
            if($fmt.up_col){$it.upstream=@(SplitIds $v[3+$fnames.Count])}
            if($fm[$mainName].StartsWith($ObsoleteMark)){$it.obsolete=$true}
            $items.Add($it)
        }
        $list+=[ordered]@{file=$name;sha256=(FileHash $path);count=$n}
    }
    @{items=$items;docs=$list}
}

# ---------- 读取一份本步骤基线文档并检查结构 ----------
# 返回 rows（全部行，含项目自定义列，供合入时原样保留）、items（条目）、chapters（章节目录）、attrCols（属性列）
function ReadBaseline($d){
    $all=@(ReadSheets $d.path $spec.sheet)
    $hdr=@($all|Where-Object {$_.row -eq 1})[0]
    $nb=$BaseCols.Count
    for($i=0;$i -lt $nb;$i++){
        $col=ColumnName ($i+1);$got=if($hdr){([string]$hdr.cells[$col]).Trim()}else{''}
        if($got -cne $BaseCols[$i]){throw "$($Item)基线 $($d.file) 不是标准格式：工作表「$($spec.sheet)」第 1 行 A–$(ColumnName $nb) 列应依次为 $($BaseCols -join '、')，$($col)1 现为「$got」。请按 templates\$($spec.baseline_template) 调整（属性列和项目自定义列放在 $(ColumnName ($nb+1)) 列及之后）。"}
    }
    $attrCols=[ordered]@{}
    if($attrs.Count){
        foreach($c in $hdr.cells.Keys){$h=([string]$hdr.cells[$c]).Trim();if($attrs.Contains($h) -and (ColumnIndex $c) -gt $nb){if($attrCols.Contains($h)){throw "$($Item)基线 $($d.file) 的属性列「$h」重复"};$attrCols[$h]=$c}}
        $miss=@($attrs.Keys|Where-Object {!$attrCols.Contains($_)})
        if($miss.Count){throw "$($Item)基线 $($d.file) 缺少属性列：$($miss -join '、')。请在 $(ColumnName ($nb+1)) 列之后增加这些列，第 1 行写属性名（见 config\project.json 的 attributes）"}
    }
    $rows=New-Object 'System.Collections.Generic.List[object]';$items=@();$chapters=[ordered]@{};$cur=''
    foreach($r in $all){
        if($r.row -le 1){continue}
        $v=@(for($i=1;$i -le $nb;$i++){([string]$r.cells[(ColumnName $i)]).Trim()})
        $ch=$v[0];$ti=$v[1];$id=$v[2];$fm=[ordered]@{};for($j=0;$j -lt $FN.Count;$j++){$fm[$FN[$j]]=$v[3+$j]};$upv=$v[3+$FN.Count]
        $any=[bool](@($fm.Values|Where-Object {$_}).Count) -or [bool]$upv
        $at="$($Item)基线 $($d.file) 第 $($r.row) 行"
        $kind='other';$mod=''
        if(!$id -and !$any){
            if($ch -or $ti){
                if(!$ch){throw "$($at)：只填标题的行是章节标题行，须填写章节号"}
                if($ch -notmatch '^[0-9]+(\.[0-9]+)*$'){throw "$($at)：章节号「$ch」格式不对，应为用点分隔的数字，如 1、1.2、1.2.3"}
                if(!$ti){throw "$($at)：章节标题行须填写标题"}
                if($chapters.Contains($ch)){throw "$($at)：章节号 $ch 重复"}
                if($ch.Contains('.')){$par=$ch.Substring(0,$ch.LastIndexOf('.'));if(!$chapters.Contains($par)){throw "$($at)：章节 $ch 的上级章节 $par 不存在，或位于其后"}}
                $chapters[$ch]=$ti;$cur=$ch;$kind='heading'
            }
        }else{
            if(!$id -or !$fm[$MainField]){throw "$($at)：「$IdCol」与「$MainField」须同时填写（章节标题行只填章节号和标题）"}
            if($ch -cne $cur){
                if($cur){throw "$($at)：条目行的章节号（$ch）须与其上方最近的章节标题行（$cur）一致"}
                throw "$($at)：条目行上方没有章节标题行，章节号应留空；或先补充章节标题行"
            }
            foreach($mn in $d.modules){if($id -cmatch ('^'+[regex]::Escape($modules[$mn].prefix)+'[0-9]+$')){$mod=$mn}}
            if(!$mod){throw "$($at)：「$IdCol」的「$id」应为本文档所属模块的前缀加数字（$((@($d.modules|ForEach-Object {"$_ $($modules[$_].prefix)<数字>"})) -join '；')）"}
            $kind='item'
            $it=[ordered]@{id=$id;module=$mod;file=$d.file;chapter=$ch;title=$ti}
            if($TypeField){$it.type=$fm[$TypeField]}
            $it.fields=$fm;$it.upstream=@(SplitIds $upv);$it.row=$r.row
            if($attrs.Count){
                $av=[ordered]@{}
                foreach($n in $attrCols.Keys){$x=([string]$r.cells[$attrCols[$n]]).Trim();if($x){if($attrs[$n].values -cnotcontains $x){throw "$($at)：属性「$n」的值「$x」不在配置的取值（$($attrs[$n].values -join '／')）中。请修正基线，或在 config\project.json 的 attributes 中补充该取值"};$av[$n]=$x}}
                $it.attributes=$av
            }
            if($fm[$MainField].StartsWith($ObsoleteMark)){$it.obsolete=$true}
            else{
                # 有效条目的类型与枚举字段须为配置的取值，便于后续校验引用与适用字段
                foreach($f in $Fields){
                    $n=[string]$f.name;$x=$fm[$n]
                    if($x -and $FieldVals.ContainsKey($n) -and $FieldVals[$n] -cnotcontains $x){throw "$($at)：「$n」的值「$x」不在取值（$($FieldVals[$n] -join '／')）中。请修正基线$(if($f.configurable){'，或在 config\project.json 的 field_values 中补充该取值'})"}
                }
                if($TypeField -and !$fm[$TypeField]){throw "$($at)：须填写「$TypeField」"}
            }
            $items+=$it
        }
        $cells=[ordered]@{};foreach($c in $r.cells.Keys){$cells[$c]=[string]$r.cells[$c]}
        $rows.Add([pscustomobject]@{kind=$kind;chapter=$ch;id=$id;cells=$cells})
    }
    @{rows=$rows;items=$items;chapters=$chapters;attrCols=$attrCols}
}

# ---------- 上游步骤的 CR 表：按列名识别（ID 列、操作、评审结论），返回各行；不是该格式的 CR 表时返回 $null ----------
function ReadCrTable($path,$fmt){
    if(@('.xlsx','.xlsm') -notcontains [IO.Path]::GetExtension($path).ToLowerInvariant()){return $null}
    try{$rows=@(ReadSheets $path 'CR')}catch{return $null}
    if(!$rows.Count){return $null}
    $map=@{};foreach($c in $rows[0].cells.Keys){$map[([string]$rows[0].cells[$c]).Trim()]=$c}
    foreach($n in @([string]$fmt.cr_id_col,'操作','评审结论')){if(!$map.ContainsKey($n)){return $null}}
    $get={param($r,$n)if($map.ContainsKey($n)){([string]$r.cells[$map[$n]]).Trim()}else{''}}
    $out=New-Object 'System.Collections.Generic.List[object]'
    foreach($r in @($rows|Select-Object -Skip 1)){
        $id=& $get $r $fmt.cr_id_col;if(!$id){continue}
        $before=& $get $r '变更前内容';$bc=& $get $r '变更前验收准则';if($bc){$before=(@($before,"验收准则：$bc")|Where-Object {$_}) -join "`n"}
        $out.Add([pscustomobject]@{row=$r.row;id=$id;op=(& $get $r '操作');concl=(& $get $r '评审结论');before=$before})
    }
    ,$out
}
# 把一份上游 CR 表的变化记入 $changed（退回的跳过）；CR 中的条目须已合入对应基线
function ApplyCr($rows,$name,$src,$map,$changed){
    $cnt=0
    foreach($x in $rows){
        if($x.concl -ceq '退回'){continue}
        if(!$x.concl){Warn "$name 第 $($x.row) 行（$($x.id)）尚未填写评审结论，仍按变化处理"}
        $op=if(@('新增','变更','废止') -ccontains $x.op){$x.op}else{''}
        if(!$op){Warn "$name 第 $($x.row) 行的操作「$($x.op)」无法识别，已跳过";continue}
        if(!(InScope $src $x.id)){continue}
        if(!$map.ContainsKey($x.id)){throw "$($src.label)基线中找不到 $($x.id)（$name 第 $($x.row) 行）：该 $($src.fmt.step) CR 可能尚未合入。请先用 $($src.fmt.step) 合入后的新版$($src.label)基线替换项目库中的文件，再运行。"}
        $s=$map[$x.id]
        if($op -ceq '废止' -and !$s.obsolete){throw "$($src.label) $($x.id) 在 $name 中为废止，但$($src.label)基线中尚未废止：该 $($src.fmt.step) CR 可能尚未合入"}
        if($op -cne '废止' -and $s.obsolete){Warn "$($src.label) $($x.id) 在 $name 中为$op，但基线中已废止，按已废止处理"}
        $changed[$x.id]=[ordered]@{op=$op;before=$x.before;source=$name}
        $cnt++
    }
    $cnt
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
    [pscustomobject]@{path=$f;step=[string]$src.fmt.step;name="$($src.fmt.step)：runs\$($cfg.case)\$($last.Name)\$([IO.Path]::GetFileName($f))"}
}

# ---------- 一轮的准备：读取上游、关联与本步骤基线、上游 CR 表和参考资料，生成快照与任务包 ----------
function PackRound{
    $list=@(RunDirs)
    $runName=$Run;$prevName=$Previous
    if($list.Count -and !(IsExported $list[-1].FullName) -and !$runName){
        if($Action -ne 'run'){throw "上一轮 $($list[-1].Name) 尚未完成。人工方式请保存其 reply.json 后运行 $Tool export -Case $($cfg.case)；也可直接运行 $Tool run -Case $($cfg.case) 重新执行该轮。"}
        $bak=Join-Path $caseDir ('_未完成\{0}-{1:yyyyMMdd-HHmmss}' -f $list[-1].Name,(Get-Date))
        [void][IO.Directory]::CreateDirectory((Split-Path $bak));[IO.Directory]::Move($list[-1].FullName,$bak)
        Write-Host "上一轮 $($list[-1].Name) 未完成，已移到 runs\$($cfg.case)\_未完成\ 留档，本轮重新执行。"
        $list=@(RunDirs)
    }
    if(!$runName){$runName=if($list.Count){'r{0:d2}' -f ([int]$list[-1].Name.Substring(1)+1)}else{'r01'}}
    $rd=Join-Path $caseDir $runName
    if(Test-Path -LiteralPath $rd){throw "轮次 $runName 已存在，不覆盖历史记录。"}
    if(!$prevName){$lower=@($list|Where-Object {[int]$_.Name.Substring(1) -lt [int]$runName.Substring(1)});if($lower.Count){$prevName=$lower[-1].Name}}
    $Sys2Warnings.Clear()

    # 上游基线；不在追溯范围内的类型标记为 nontrace（只作依据，不能追溯）
    $up=ReadSource $UpSrc;$upMap=@{};foreach($s in $up.items){$upMap[$s.id]=$s}
    if(!$up.items.Count){throw "$($UpName)基线中没有属于本步骤范围的条目（upstream.prefixes：$(if($UpSrc.prefixes.Count){$UpSrc.prefixes -join '、'}else{'全部'})）"}
    if($UpTypes.Count){foreach($s in $up.items){if($UpTypes -cnotcontains [string]$s.type){$s.nontrace=$true}}}
    foreach($k in $UpSrc.exclude.Keys){foreach($s in $up.items){if($UpSrc.exclude[$k] -ccontains [string]$s.fields[$k]){$s.nontrace=$true}}}
    $ctx=$null;$ctxMap=@{}
    if($CtxSrc){$ctx=ReadSource $CtxSrc;foreach($s in $ctx.items){$ctxMap[$s.id]=$s}}

    # 本步骤基线：按模块分开的标准格式文档，只读读取
    $baseline=@();$seen=@{};$docList=@()
    foreach($d in $docs.Values){
        if(!(Test-Path -LiteralPath $d.path -PathType Leaf)){throw "找不到模块「$($d.modules -join '、')」的$($Item)基线：$($d.path)`n请检查 config\project.json 的 baseline_dir 与 baseline_file；新模块暂无基线时，可把 templates\$($spec.baseline_template) 复制到该位置并改名。"}
        $bd=ReadBaseline $d
        foreach($it in $bd.items){
            if($seen.ContainsKey($it.id)){throw "「$IdCol」重复：$($it.id)（$($it.file) 第 $($it.row) 行；另见 $($seen[$it.id])）"}
            $seen[$it.id]="$($it.file) 第 $($it.row) 行";$baseline+=$it
        }
        $docList+=[ordered]@{file=$d.file;modules=@($d.modules);sha256=(FileHash $d.path);chapters=@(foreach($k in $bd.chapters.Keys){[ordered]@{chapter=$k;title=$bd.chapters[$k]}})}
    }
    $live=@{};foreach($b in $baseline){if(!$b.obsolete){$live[$b.id]=[string]$b.type}}
    foreach($b in $baseline){
        if($b.obsolete){continue}
        if($UpRequired -and !@($b.upstream).Count){Warn "$($b.id)（$($b.file) 第 $($b.row) 行）未填写「$UpCol」"}
        foreach($u in @($b.upstream)){if(!$upMap.ContainsKey($u)){Warn "$($b.id) 的「$UpCol」$u 不在$($UpName)基线（本步骤范围）中"}}
        foreach($f in $RefFields){if(Applies $f $b.type){foreach($x in @(SplitIds $b.fields[$f.name])){if(!$live.ContainsKey($x)){Warn "$($b.id) 的「$($f.name)」引用的 $x 不在$($Item)基线中或已废止"}}}}
    }
    $baseSig=(@($docList|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")
    $upSig=(@($up.docs|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")
    $ctxSig=if($ctx){(@($ctx.docs|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")}else{''}

    # 本 CR 的输入：上游（及关联）步骤的 CR 表决定增量范围；其他文件作为参考资料
    $inDir=Join-Path $root "input\$($cfg.case)"
    $sources=@();$files=@();$crTables=@();$changed=[ordered]@{};$ctxChanged=[ordered]@{};$n=0;$inputs=@(CustomerFiles $inDir);$autoFiles=@()
    foreach($f in $inputs){
        $rows=ReadCrTable $f.file.FullName $UpSpec
        if($null -ne $rows){
            $files+=[ordered]@{key='';name=$f.rel;sha256=(FileHash $f.file.FullName);kind="$($UpSpec.step) CR 表"}
            $cnt=ApplyCr $rows $f.rel $UpSrc $upMap $changed
            $crTables+=[ordered]@{name=$f.rel;kind='upstream';changes=$cnt};continue
        }
        if($CtxSpec){
            $rows=ReadCrTable $f.file.FullName $CtxSpec
            if($null -ne $rows){
                if(!$CtxSrc){Warn "$($f.rel) 是 $($CtxSpec.step) 的 CR 表，但 config\project.json 未配置 context（$($CtxName)基线），已忽略";continue}
                $files+=[ordered]@{key='';name=$f.rel;sha256=(FileHash $f.file.FullName);kind="$($CtxSpec.step) CR 表"}
                $cnt=ApplyCr $rows $f.rel $CtxSrc $ctxMap $ctxChanged
                $crTables+=[ordered]@{name=$f.rel;kind='context';changes=$cnt};continue
            }
        }
        $n++;$key='D{0:d2}' -f $n
        $part=@(ReadCustomerFile $f.file.FullName $key $f.rel)
        $files+=[ordered]@{key=$key;name=$f.rel;sha256=(FileHash $f.file.FullName)}
        if(!$part.Count){Warn "$($f.rel)：没有可读取的文字，已跳过"}
        $sources+=$part
    }
    foreach($pair in @(@('upstream',$UpSrc,$UpSpec,$upMap,$changed),@('context',$CtxSrc,$CtxSpec,$ctxMap,$ctxChanged))){
        if(!$pair[1] -or @($crTables|Where-Object {$_.kind -ceq $pair[0]}).Count){continue}
        $a=AutoCr $pair[1];if(!$a){continue}
        $rows=ReadCrTable $a.path $pair[2]
        if($null -eq $rows){throw "$($a.path) 不是 $($pair[2].step) 的 CR 表"}
        $files+=[ordered]@{key='';name=$a.name;sha256=(FileHash $a.path);kind="$($pair[2].step) CR 表（自动查找）"}
        $cnt=ApplyCr $rows $a.name $pair[1] $pair[3] $pair[4]
        $crTables+=[ordered]@{name=$a.name;kind=$pair[0];changes=$cnt;auto=$true};$autoFiles+=$a
    }
    # 分析范围：有 CR 表时为增量——上游 CR 中变化的条目，加上追溯了关联 CR 中变化条目的上游条目（关联变化）；否则全量核对
    $mode=if($crTables.Count){'增量'}else{'全量'}
    $via=@{}
    if($ctxChanged.Count){foreach($s in $up.items){if($s.obsolete -or $s.nontrace -or $changed.Contains($s.id)){continue};$v=@(@($s.upstream)|Where-Object {$ctxChanged.Contains($_)});if($v.Count){$via[$s.id]=$v}}}
    if($mode -ceq '增量' -and !@($changed.Keys|Where-Object {!$upMap[$_].nontrace}).Count -and !$via.Count){
        throw "$((@($crTables|ForEach-Object name)) -join '、') 中没有需要本步骤处理的变化$(if($UpTypes.Count){"（本步骤只处理类型为 $($UpTypes -join '／') 的$($UpName)）"})。若本 CR 不涉及本步骤，无需运行；若要全量核对，请移走 CR 表（自动查找的请清空 cr_dir）后运行。"
    }
    $traced=@{};foreach($b in $baseline){if(!$b.obsolete){foreach($u in @($b.upstream)){$traced[$u]=$true}}}
    $upItems=@(foreach($s in $up.items){
        $o=[ordered]@{};foreach($k in $s.Keys){$o[$k]=$s[$k]}
        $focus=if($mode -ceq '增量'){($changed.Contains($s.id) -and !$s.nontrace) -or $via.ContainsKey($s.id)}else{!$s.nontrace -and (!$s.obsolete -or $traced.ContainsKey($s.id))}
        if($focus){$o.focus=$true}
        if($changed.Contains($s.id)){$o.change=$changed[$s.id]}elseif($via.ContainsKey($s.id)){$o.change=[ordered]@{op='关联变化';via=@($via[$s.id])}}
        $o
    })
    $ctxItems=@(if($ctx){foreach($s in $ctx.items){$o=[ordered]@{};foreach($k in $s.Keys){$o[$k]=$s[$k]};if($ctxChanged.Contains($s.id)){$o.change=$ctxChanged[$s.id]};$o}})

    # 其他 CR 已分配的候选 ID（尚未进入基线的）先预留，避免并行 CR 分到同一个 ID
    $reserved=@()
    $runsRoot=Join-Path $root 'runs'
    if(Test-Path -LiteralPath $runsRoot){
        foreach($cd in @(Get-ChildItem -LiteralPath $runsRoot -Directory|Where-Object {$_.Name -cmatch '^CR-' -and $_.Name -cne $cfg.case}|Sort-Object Name)){
            $lr=@(Get-ChildItem -LiteralPath $cd.FullName -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$' -and (IsExported $_.FullName)}|Sort-Object {[int]$_.Name.Substring(1)})|Select-Object -Last 1
            if($lr){foreach($a in @(Arr (LoadJson (Join-Path $lr.FullName 'meta\register.json')).allocations)){if(!$seen.ContainsKey($a.id)){$reserved+=[ordered]@{id=$a.id;case=$cd.Name}}}}
        }
    }

    $prior=$null;$answers=@();$revised=$false
    if($prevName){
        if([int]$prevName.Substring(1) -ge [int]$runName.Substring(1)){throw '-Previous 必须早于当前轮次'}
        $prevDir=Join-Path $caseDir $prevName
        if(!(IsExported $prevDir)){throw "上一轮 $prevName 尚未完成"}
        $prior=LoadJson (Join-Path $prevDir 'meta\register.json')
        $old=LoadJson (Join-Path $prevDir 'meta\snapshot.json')
        if($old.project.project -cne $cfg.project -or $old.project.variant -cne $cfg.variant -or $old.project.software -cne $cfg.software){throw '续轮必须保持同一项目、变体与软件；不同变体请使用新的 CR 编号'}
        $sig={param($x)(@($x|Where-Object {$_}|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")}
        $revised=((FileList $files) -cne (FileList $old.files)) -or ($baseSig -cne (& $sig $old.baselines)) -or ($upSig -cne (& $sig $old.upstream)) -or ($ctxSig -cne (& $sig $old.context))
        $openQ=@($prior.questions|Where-Object {$_})
        if($openQ.Count){
            $prFile=Join-Path $prevDir (OutName 'PR' $prevName)
            if(!(Test-Path -LiteralPath $prFile)){throw "找不到上一轮 PR 表：$prFile（请勿改名或移动）"}
            $keys=@($openQ|ForEach-Object key);$got=@{}
            foreach($r in (RecordRows $prFile 'PR' $prH)){
                $q=$r.data['PR编号'].Trim()
                if($keys -cnotcontains $q -or $got.ContainsKey($q)){throw "上一轮 PR 表中的 PR 编号被修改或重复：$q"}
                $got[$q]=$true
                $ans=$r.data['项目方答复'].Trim();$who=$r.data['答复人'].Trim()
                if($ans -and !$who){throw "PR $q 已填答复但未填答复人"}
                $answers+=[ordered]@{key=$q;answer=$ans;author=$who;revised_input=$r.data['修订输入位置（可空）'].Trim()}
            }
            if($got.Count -ne $keys.Count){throw '上一轮 PR 表缺少问题行。请保留全部原始行，只在答复相关列填写。'}
            if(!$revised -and !@($answers|Where-Object {$_.answer}).Count){Warn '上一轮的 PR 尚无答复，输入和基线也未变化，本轮结果预计与上一轮相同'}
        }
    }

    # 提示词：通用规则 + 步骤规则 + 字段说明（按步骤定义与配置生成）+ 项目提示词；回复格式按步骤定义生成
    $generic=[IO.File]::ReadAllText((Join-Path $common 'prompts\vstep.md'),$enc)
    $stepFile="prompts/common/$($Step.ToLowerInvariant()).md"
    $stepText=[IO.File]::ReadAllText((Join-Path $root $stepFile.Replace('/','\')),$enc)
    $fieldDoc=FieldDoc;$format=ReplyFormat
    $parts=@("## 通用规则（common/prompts/vstep.md）`n`n$((FillTokens $generic).Trim())","## 步骤规则（$stepFile）`n`n$($stepText.Trim())","## 本步骤的条目字段（由工具按步骤定义与项目配置生成）`n`n$fieldDoc")
    $promptFiles=@([ordered]@{file='common/prompts/vstep.md';sha256=(HashText $generic)},[ordered]@{file=$stepFile;sha256=(HashText $stepText)},[ordered]@{file='（字段说明与回复格式）';sha256=(HashText "$fieldDoc`n$format")})
    $pdir=Join-Path $root 'prompts\project'
    if(Test-Path -LiteralPath $pdir){
        $pf=@(Get-ChildItem -LiteralPath $pdir -File -Filter '*.md'|Where-Object {$_.Name -cne 'README.md'})
        [string[]]$pn=@($pf|ForEach-Object Name);[Array]::Sort($pn,[StringComparer]::Ordinal)
        foreach($name in $pn){
            $t=[IO.File]::ReadAllText((Join-Path $pdir $name),$enc)
            if([string]::IsNullOrWhiteSpace($t)){continue}
            $parts+="## 项目专用提示词（prompts/project/$name）`n`n$($t.Trim())"
            $promptFiles+=[ordered]@{file="prompts/project/$name";sha256=(HashText $t)}
        }
    }

    $proj=[ordered]@{};foreach($x in $cfg.PSObject.Properties){if($x.Name -cne 'ai'){$proj[$x.Name]=$x.Value}}
    $snap=[ordered]@{tool=$ToolVersion;step=$spec.step;project=$proj;run=$runName;previous=$prevName;mode=$mode;cr_tables=$crTables;upstream=$up.docs;up_items=$upItems;context=@(if($ctx){$ctx.docs});ctx_items=$ctxItems;baselines=$docList;baseline=$baseline;files=$files;sources=$sources;warnings=@($Sys2Warnings);prompt_files=$promptFiles;reserved=$reserved;previous_register=$prior;pr_answers=$answers;inputs_revised=$revised}
    $snapRaw=JsonText $snap;$token=HashText $snapRaw
    $meta=Join-Path $rd 'meta';[void][IO.Directory]::CreateDirectory($meta)
    PutText (Join-Path $meta 'snapshot.json') $snapRaw
    # 归档本轮输入（基线文档在项目库中，只记录指纹）；自动查找到的 CR 表按来源步骤归档到 input\_上游CR\<步骤>\（上游与关联步骤的 CR 表可能同名）
    foreach($f in $inputs){$dst=Join-Path (Join-Path $rd 'input') $f.rel;[void][IO.Directory]::CreateDirectory((Split-Path $dst));[IO.File]::WriteAllBytes($dst,(ReadAllBytesShared $f.file.FullName))}
    foreach($a in $autoFiles){$dst=Join-Path $rd "input\_上游CR\$($a.step)\$([IO.Path]::GetFileName($a.path))";[void][IO.Directory]::CreateDirectory((Split-Path $dst));[IO.File]::WriteAllBytes($dst,(ReadAllBytesShared $a.path))}
    $p=[ordered]@{run=$runName;previous=$prevName;rd=$rd;snap=(ConvertFrom-Json -InputObject $snapRaw);raw=$snapRaw;token=$token;parts=$parts;format=$format}
    $p.task=TaskText $p $p.snap $token ''
    PutText (Join-Path $rd 'task.md') $p.task
    $p
}
function FillTokens($t){
    $rule=if($UpRequired){'新增条目必填，至少一个；'}else{'新增条目填写它承担或覆盖的上游 ID；不承担任何上游条目的（如只作为接口端点的外部元素）可写空数组；'}
    $t.Replace('{{step}}',[string]$spec.step).Replace('{{title}}',[string]$spec.title).Replace('{{item}}',$Item).Replace('{{upstream}}',$UpName).Replace('{{up_col}}',$UpCol).Replace('{{upstream_rule}}',$rule)
}
function FieldDoc{
    $l=@("- 条目：$Item；基线工作表「$($spec.sheet)」；ID 列「$IdCol」；追溯列「$UpCol」，填 upstream_items 中的$($UpName) ID$(if($UpTypes.Count){"（只能是类型为 $($UpTypes -join '／') 的条目）"})，每条$($Item)$(if($UpRequired){'必须'}else{'一般应'})至少追溯一条。",
        '- `fields` 中的字段（键为字段名）：')
    foreach($f in $Fields){
        $p=@();$t=@(Arr $f.types)
        if($t.Count){$p+="仅「$TypeField」为 $($t -join '、') 时填写，其他类型留空"}
        $p+=if($f.required){'必填'}else{'可空'}
        if($FieldVals.ContainsKey($f.name)){$p+="取值：$($FieldVals[$f.name] -join '／')"}
        if($f.ref){$p+="填$(if($f.ref.multi){'一个或多个（用「、」分隔）'}else{'一个'})本步骤条目 ID（或本轮新增条目的 key），被引用条目的「$TypeField」须为 $(@($f.ref.types) -join '／')"}
        $x="  - ``$($f.name)``：$($p -join '；')。";if($f.hint){$x+="$($f.hint)。"};$l+=$x
    }
    $l -join "`n"
}
function ReplyFormat{
    $x=$spec.example
    $fx=[ordered]@{};foreach($n in $FN){$v=$x.fields.PSObject.Properties[$n];if($v){$fx[$n]=[string]$v.Value}}
    $q=@($x.question_refs)
    @('{','  "token": "原样复制本轮 token",','  "changes": [','    {',
      "      `"key`": $(CJ ([string]$x.key)),",
      '      "op": "add（新增）、change（变更）或 delete（废止）",',
      "      `"module`": $(CJ ([string]$x.module)),",
      '      "target": "新增留空；变更、废止填条目 ID",',
      '      "chapter": "新增填所选模块基线中的章节号，如 1.2；变更、废止留空",',
      '      "chapter_title": "仅当新增条目需要新建章节时填写新章节名称；否则写空字符串",',
      "      `"title`": $(CJ ([string]$x.title)),",
      "      `"fields`": $(CJ $fx),",
      "      `"upstream`": $(CJ @($x.upstream)),",
      '      "attributes": {"属性名（见 project.attributes）": "该属性的取值之一；未配置属性时写 {}"},',
      '      "why": "新增、修改或废止的依据",',
      '      "impact": "影响分析：对本步骤其他条目和下游步骤的影响；没有时写「无」",',
      '      "confidence": "高、中 或 低",',
      '      "attention": "提示评审人重点核对的内容；没有时写空字符串",',
      "      `"refs`": $(CJ @($x.refs))",
      '    }','  ],','  "questions": [','    {',
      "      `"key`": $(CJ ([string]$x.question_key)),",
      '      "module": "模块名；无法确定时写「待定」",',
      "      `"question`": $(CJ ([string]$x.question)),",
      '      "options": "A. …；B. …（仅供参考）；无依据时写空字符串",',
      '      "impact": "受影响的上游条目、本步骤条目及暂缓原因",',
      "      `"refs`": $(CJ $q)",
      '    }','  ],','  "other": [','    {',
      '      "kind": "unchanged（已有条目已覆盖）、not_applicable（不需要本步骤的条目）、context（参考资料中的背景）；分组子任务中还可用 out_of_scope",',
      '      "target": "unchanged 填已覆盖这些上游条目的本步骤条目 ID；其他留空",',
      '      "why": "原因",',
      "      `"refs`": $(CJ $q)",
      '    }','  ],','  "resolved": [','    {',
      '      "key": "上一轮 PR 编号",','      "reason": "依据的答复或修订输入，以及处理结论",',
      "      `"refs`": $(CJ $q)",
      '    }','  ],','  "handoff": "本轮差异、待决事项与评审重点"','}') -join "`n"
}
function TaskText($p,$snapObj,$token,$scopeNote){
    $scope=if($scopeNote){"## 子任务范围`n`n$scopeNote`n"}else{''}
    @(
        "# $StepTitle 任务｜$($cfg.case) $($p.run)",'',
        "> 人工方式：把本文件全文发送给项目批准的 AI（建议新会话），把返回的 JSON 原样保存为同目录下的 reply.json，再运行 $Tool run -Case $($cfg.case)（自动导入）。",'',
        ($p.parts -join "`n`n"),'',$scope,
        '## 回复格式（字段示例）','',$p.format.Trim(),'',
        '## 本轮 token','',$token,'',
        '## 输入数据','','（JSON；数组中每个元素占一行）','','```json',((JsonLines (AiView $snapObj) 0) -join "`n"),'```'
    ) -join "`n"
}
# 发给 AI 的输入数据：只保留分析需要的字段（不含文件指纹、行号、本地路径、其他 CR 的预留 ID）
function ItemView($x,[switch]$Own){
    $o=[ordered]@{id=$x.id}
    if($Own){$o.module=$x.module}
    $o.file=$x.file;$o.chapter=$x.chapter;$o.title=$x.title
    if($x.type){$o.type=$x.type}
    $fv=[ordered]@{};if($x.fields){foreach($p in $x.fields.PSObject.Properties){if([string]$p.Value){$fv[$p.Name]=[string]$p.Value}}};$o.fields=$fv
    if($null -ne $x.upstream){$o.upstream=@(Arr $x.upstream)}
    if($Own -and $x.attributes -and @($x.attributes.PSObject.Properties).Count){$o.attributes=$x.attributes}
    if($x.obsolete){$o.obsolete=$true}
    if($x.nontrace){$o.trace=$false}
    if($x.focus){$o.focus=$true}
    if($x.change){$c=[ordered]@{op=$x.change.op};if($x.change.before){$c.before=$x.change.before};if($x.change.via){$c.via=@($x.change.via)};$o.change=$c}
    $o
}
function AiView($s){
    $v=[ordered]@{}
    $v.project=[ordered]@{project=$s.project.project;variant=$s.project.variant;baseline_version=$s.project.baseline_version;software=$s.project.software
        modules=@(Arr $s.project.modules|ForEach-Object {[ordered]@{name=$_.name;prefix=$_.prefix;description=[string]$_.description;baseline_file=[IO.Path]::GetFileName([string]$_.baseline_file)}})}
    $at=@(Arr $s.project.attributes);if($at.Count){$v.project.attributes=@($at|ForEach-Object {[ordered]@{name=$_.name;values=@(Arr $_.values);required=[bool]$_.required;description=[string]$_.description}})}
    $fv=[ordered]@{};foreach($f in $Fields){if($f.configurable){$fv[[string]$f.name]=@($FieldVals[[string]$f.name])}};if($fv.Count){$v.project.field_values=$fv}
    $v.run=$s.run;$v.previous=$s.previous;$v.mode=$s.mode
    $v.upstream_items=@(Arr $s.up_items|ForEach-Object {ItemView $_})
    if(@(Arr $s.ctx_items).Count){$v.context_items=@(Arr $s.ctx_items|ForEach-Object {ItemView $_})}
    $v.baselines=@(Arr $s.baselines|ForEach-Object {[ordered]@{file=$_.file;modules=@(Arr $_.modules);chapters=@(Arr $_.chapters)}})
    $v.baseline=@(Arr $s.baseline|ForEach-Object {ItemView $_ -Own})
    if(@(Arr $s.other_items).Count){$v.other_items=@(Arr $s.other_items)}
    $v.files=@(Arr $s.files|Where-Object {$_.key}|ForEach-Object {[ordered]@{key=$_.key;name=$_.name}})
    $v.references=@(Arr $s.sources)
    $v.warnings=@(Arr $s.warnings)
    if($s.previous_register){
        $pr=$s.previous_register
        $v.previous_register=[ordered]@{changes=@(Arr $pr.changes);questions=@(Arr $pr.questions);resolved=@(Arr $pr.resolved);allocations=@(Arr $pr.allocations)}
        $v.pr_answers=@(Arr $s.pr_answers);$v.inputs_revised=[bool]$s.inputs_revised
    }
    $v
}


# ---------- 校验 AI 回复并生成 CR／PR 行；$scope 不为空时按子任务范围校验 ----------
# 回复中的 fields：只能是本步骤的字段；数组（多个 ID）合并为「、」分隔的文本
function InFields($c,$what){
    $o=[ordered]@{}
    if($null -eq $c.fields){return $o}
    if($c.fields -isnot [Management.Automation.PSCustomObject]){throw "$what 的 fields 须为对象，如 {`"$($FN[0])`": `"…`"}；废止条目写 {}"}
    foreach($p in $c.fields.PSObject.Properties){
        if($FN -cnotcontains $p.Name){throw "$what 的 fields 中「$($p.Name)」不是本步骤的字段（可用：$($FN -join '、')）"}
        $v=$p.Value
        if($v -is [array]){foreach($e in $v){if($e -isnot [string]){throw "$what 的「$($p.Name)」须为文本"}};$v=IdList @($v|ForEach-Object {$_.Trim()})}
        elseif($null -eq $v){$v=''}
        elseif($v -isnot [string]){throw "$what 的「$($p.Name)」须为文本"}
        $o[$p.Name]=$v.Trim()
    }
    $o
}
function InAttrs($c,$what){
    $av=[ordered]@{}
    if($null -eq $c.attributes){return $av}
    if($c.attributes -isnot [Management.Automation.PSCustomObject]){throw "$what 的 attributes 须为对象，如 {`"属性名`":`"取值`"}；没有时写 {}"}
    foreach($x in $c.attributes.PSObject.Properties){
        if(!$attrs.Contains($x.Name)){throw "$what 的属性「$($x.Name)」不在配置中$(if($attrs.Count){"（可用：$(@($attrs.Keys) -join '、')）"}else{'（本项目未配置属性，attributes 写 {}）'})"}
        $val=([string]$x.Value).Trim()
        if($attrs[$x.Name].values -cnotcontains $val){throw "$what 的属性「$($x.Name)」取值「$val」不在 $($attrs[$x.Name].values -join '／') 中"}
        $av[$x.Name]=$val
    }
    $av
}
# upstream：未给出时返回 $null（变更条目沿用基线）；给出时返回数组（可为空数组）
function InUpstream($c,$what){
    if($null -eq $c.upstream){return $null}
    if($c.upstream -isnot [array]){throw "$what 的 upstream 须为数组，如 [`"$(@($spec.example.upstream)[0])`"]"}
    ,@(@(foreach($u in $c.upstream){if($u -isnot [string] -or !$u.Trim()){throw "$what 的 upstream 须为 ID 文本"};$u.Trim()})|Select-Object -Unique)
}
# 字段规则：类型、适用范围、必填、取值（引用另行检查）
function CheckFields($fm,$type,$what){
    if($TypeField){
        if(!$type){throw "$what 须填写「$TypeField」"}
        if($FieldVals[$TypeField] -cnotcontains $type){throw "$what 的「$TypeField」取值「$type」不在 $($FieldVals[$TypeField] -join '／') 中"}
    }
    foreach($f in $Fields){
        $n=[string]$f.name;$x=([string]$fm[$n]).Trim()
        if(!(Applies $f $type)){if($x){throw "$what 的「$n」只适用于「$TypeField」为 $(@($f.types) -join '、') 的条目，本条为「$type」，请留空"};continue}
        if($f.required -and !$x){throw "$what 缺少「$n」"}
        if($x -and $n -cne $TypeField -and $FieldVals.ContainsKey($n) -and $FieldVals[$n] -cnotcontains $x){throw "$what 的「$n」取值「$x」不在 $($FieldVals[$n] -join '／') 中"}
    }
}
function BuildOutputs($snap,$reply,$scope){
    foreach($k in 'changes','questions','other','resolved'){if($reply.$k -isnot [array]){throw "回复须包含数组字段：$k（无内容时写 []）"}}
    Need $reply @('handoff') '回复'
    $upMap=@{};$focus=[ordered]@{};$cover=@{};$cited=@{}
    foreach($s in @(Arr $snap.up_items)){$upMap[$s.id]=$s;if($s.focus){$focus[$s.id]=$true}}
    $ctxMap=@{};foreach($s in @(Arr $snap.ctx_items)){$ctxMap[$s.id]=$s}
    $refMap=@{};foreach($s in @(Arr $snap.sources)){$refMap[$s.ref]=$s}
    # 依据：上游 ID、关联条目 ID 或参考资料段落；$noCover 为真时不计入 focus 上游条目的覆盖（如关闭 PR）
    $refText={param($entry,$what,$noCover)
        if($entry.refs -isnot [array] -or !$entry.refs.Count){throw "$what 缺少依据 refs（填所依据的上游 ID、关联条目 ID，或 references 中的 ref）"}
        $names=foreach($r in $entry.refs){
            if($r -isnot [string]){throw "$what 的 refs 须为文本"}
            if($upMap.ContainsKey($r)){if(!$noCover){$cover[$r]=$true};$cited[$r]=$true;$r}
            elseif($ctxMap.ContainsKey($r)){$cited[$r]=$true;$r}
            elseif($refMap.ContainsKey($r)){$cited[$r]=$true;$x=$refMap[$r];"$r $($x.file) $($x.locator)"}
            else{throw "$what 引用了不存在的依据：$r（refs 只能是 upstream_items、context_items 中的 ID，或 references 中的 ref）"}
        }
        $names -join '；'
    }
    $checkUp={param($ids,$what)
        foreach($u in $ids){
            if(!$upMap.ContainsKey($u)){throw "$what 的「$UpCol」$u 不在$($UpName)基线（本步骤范围）中"}
            if($upMap[$u].obsolete){throw "$what 的「$UpCol」$u 已废止，不能再追溯"}
            if($upMap[$u].nontrace){throw "$what 的「$UpCol」$u 类型为「$($upMap[$u].type)」，只能追溯类型为 $($UpTypes -join '／') 的$($UpName)"}
        }
    }
    $BL=@{};$taken=@{};$alloc=[ordered]@{};$max=@{};$chSet=@{};$docRank=@{}
    foreach($b in @(Arr $snap.baseline)){
        $BL[$b.id]=[pscustomobject]@{id=$b.id;module=$b.module;file=[string]$b.file;chapter=[string]$b.chapter;title=[string]$b.title;type=[string]$b.type;fields=(FieldMap $b.fields);upstream=@(Arr $b.upstream);attrs=(AttrMap $b.attributes);obsolete=[bool]$b.obsolete}
        $taken[$b.id]=$true
    }
    $k=0;foreach($d in @($snap.baselines)){if($d){$docRank[$d.file]=$k++;$chSet[$d.file]=@{};foreach($c in @($d.chapters)){if($c){$chSet[$d.file][$c.chapter]=$true}}}}
    if($snap.previous_register){foreach($a in @($snap.previous_register.allocations)){if($a){$alloc[$a.key]=$a;$taken[$a.id]=$true}}}
    $resv=@{};foreach($x in @(Arr $snap.reserved)){$resv[$x.id]=$x.case;$taken[$x.id]=$true}
    foreach($m in $modules.Values){
        $max[$m.name]=[long]$m.start-1
        foreach($id in $taken.Keys){if($id -cmatch ('^'+[regex]::Escape($m.prefix)+'([0-9]+)$')){$max[$m.name]=[math]::Max([long]$max[$m.name],[long]$Matches[1])}}
    }
    # 本 CR 之后仍有效的条目（ID → 类型），用于检查引用；分组子任务另带其他模块的条目
    $after=@{};foreach($b in $BL.Values){if(!$b.obsolete){$after[$b.id]=$b.type}}
    foreach($x in @(Arr $snap.other_items)){$after[$x.id]=[string]$x.type}
    $used=@{};$targeted=@{};$keyId=@{};$pend=New-Object 'System.Collections.Generic.List[object]'
    $stat=[ordered]@{adds=0;chgs=0;dels=0;lint=0;conf=[ordered]@{'高'=0;'中'=0;'低'=0};byModule=[ordered]@{};idNotes=@()}
    $newCh=[ordered]@{}
    $trace=@{}
    $mark={param($refs,$kind,$target,$why)foreach($x in $refs){if(!$trace.ContainsKey($x)){$trace[$x]=New-Object 'System.Collections.Generic.List[object]'};$trace[$x].Add(@($kind,[string]$target,[string]$why))}}
    foreach($c in $reply.changes){
        Need $c @('key','op','module','why','impact') 'changes 条目'
        $w="条目 $($c.key)"
        $rt=& $refText $c $w $false
        if($used.ContainsKey($c.key)){throw "条目键重复：$($c.key)"};$used[$c.key]=$true
        if(!$modules.Contains($c.module)){throw "$w 的模块不在配置中：$($c.module)"}
        if($scope -and $scope -cnotcontains $c.module){throw "$w 的模块 $($c.module) 超出本子任务范围（$($scope -join '、')）；其他模块的内容请写入 other，kind 为 out_of_scope"}
        if($confLevels -cnotcontains $c.confidence){throw "$w 的 confidence 须为 高、中 或 低"}
        foreach($f in 'chapter','chapter_title','title','attention'){if($null -ne $c.$f -and $c.$f -isnot [string]){throw "$w 的 $f 须为文本"}}
        $fin=InFields $c $w;$av=InAttrs $c $w;$upIn=InUpstream $c $w
        $m=$modules[$c.module];$notes=@()
        $ch=([string]$c.chapter).Trim();$ti=([string]$c.title).Trim()
        switch -CaseSensitive ($c.op){
            'change'{
                $id=$c.target
                if(!$id -or !$BL.ContainsKey($id)){throw "变更$w 必须引用基线中已有的 ID：$id"}
                if($id -cnotmatch ('^'+[regex]::Escape($m.prefix)+'[0-9]+$')){throw "变更$w 的 ID $id 与所选模块 $($c.module) 的前缀不符"}
                $o=$BL[$id]
                if($o.obsolete){throw "变更$w 的目标 $id 已废止，不能变更；需要时请按新增处理"}
                if($ch -and $ch -cne $o.chapter){throw "变更$w 不调整章节（$id 原属章节 $($o.chapter)），chapter 请留空；如需调整章节，请在 attention 中说明"}
                $fa=[ordered]@{};foreach($n in $FN){$fa[$n]=$o.fields[$n]};foreach($n in $fin.Keys){$fa[$n]=$fin[$n]}
                if($TypeField -and $fa[$TypeField] -cne $o.type){throw "$w 不能修改「$TypeField」（$id 为「$($o.type)」）；类型不同时请废止原条目后新增"}
                $up=@(if($null -ne $upIn){$upIn}else{$o.upstream})
                if($UpRequired -and !$up.Count){throw "变更$($w)：须至少追溯一条$($UpName)，请在 upstream 中给出"}
                & $checkUp $up "变更$w$(if($null -eq $upIn){'（沿用基线中的追溯；需调整时请在 upstream 中给出完整列表）'})"
                $at=[ordered]@{};foreach($n in $o.attrs.Keys){$at[$n]=$o.attrs[$n]};foreach($n in $av.Keys){$at[$n]=$av[$n]}
                $chg=@($FN|Where-Object {$fa[$_].Trim() -cne $o.fields[$_].Trim()})
                $sameTi=(!$ti -or $ti -ceq $o.title);$sameAt=((AttrText $at) -ceq (AttrText $o.attrs));$sameUp=((IdKey $up) -ceq (IdKey $o.upstream))
                if(!$chg.Count -and $sameTi -and $sameAt -and $sameUp){throw "$w 的内容、标题、属性和「$UpCol」均与基线 $id 相同，应列为 unchanged，不进入 CR"}
                $what=@($chg)+@(if(!$sameTi){'标题'})+@(if(!$sameAt){'属性'})+@(if(!$sameUp){$UpCol})
                $notes+="本条修改：$($what -join '、')"
                if(!$sameAt){$notes+="属性由「$(AttrText $o.attrs)」改为「$(AttrText $at)」"}
                if(!$sameUp){$notes+="「$UpCol」由「$(IdList $o.upstream)」改为「$(IdList $up)」"}
                $doc=$o.file;$ch=$o.chapter;$type=$o.type;$before=FieldsText $o.fields;$oldUp=$o.upstream
                $tiOut=if($sameTi){$o.title}elseif($o.title){"$($o.title) → $ti"}else{$ti}
                $op='变更';$stat.chgs++
            }
            'delete'{
                $id=$c.target
                if(!$id -or !$BL.ContainsKey($id)){throw "废止$w 必须引用基线中已有的 ID：$id"}
                if($id -cnotmatch ('^'+[regex]::Escape($m.prefix)+'[0-9]+$')){throw "废止$w 的 ID $id 与所选模块 $($c.module) 的前缀不符"}
                $o=$BL[$id]
                if($o.obsolete){throw "废止$w 的目标 $id 已经废止"}
                $fa=[ordered]@{};foreach($n in $FN){$fa[$n]=$o.fields[$n]};$fa[$MainField]="$ObsoleteMark$($o.fields[$MainField])"
                $up=$o.upstream;$at=$o.attrs;$doc=$o.file;$ch=$o.chapter;$type=$o.type;$before=FieldsText $o.fields;$oldUp=$o.upstream;$tiOut=$o.title
                $op='废止';$stat.dels++;$after.Remove($id)
            }
            'add'{
                if($c.target){throw "新增$w 的 target 应留空，ID 由脚本分配"}
                $doc=$docOf[$c.module];$set=$chSet[$doc]
                if($set -and $set.Count){
                    if(!$ch){throw "新增$w 须在 chapter 中填写所属章节（模块 $($c.module) 的基线 $doc 中的章节号）"}
                    if(!$set.ContainsKey($ch)){
                        $ct=([string]$c.chapter_title).Trim()
                        if(!$ct){throw "新增$w 的章节号 $ch 不在基线 $doc 中：请选用该文档已有章节；确需新建章节时，同时在 chapter_title 中填写新章节名称"}
                        if($ch -notmatch '^[0-9]+(\.[0-9]+)*$'){throw "新增$w 的新章节号「$ch」格式不对，应为用点分隔的数字，如 1.3"}
                        if($ch.Contains('.')){$par=$ch.Substring(0,$ch.LastIndexOf('.'));if(!$set.ContainsKey($par)){throw "新增$w 的新章节 $ch 的上级章节 $par 不在基线 $doc 中"}}
                        if(!$newCh.Contains($doc)){$newCh[$doc]=[ordered]@{}}
                        if($newCh[$doc].Contains($ch) -and $newCh[$doc][$ch] -cne $ct){throw "新章节 $ch 在不同条目中的名称不一致：「$($newCh[$doc][$ch])」与「$ct」"}
                        $newCh[$doc][$ch]=$ct;$notes+="新建章节 $ch「$ct」"
                    }
                }elseif($ch){throw "基线 $doc 未提供章节号，新增$w 的 chapter 应留空"}
                if(!$ti){throw "新增$w 须填写 title（标题）"}
                $fa=[ordered]@{};foreach($n in $FN){$fa[$n]=if($fin.Contains($n)){$fin[$n]}else{''}}
                $type=if($TypeField){$fa[$TypeField]}else{''}
                $up=@(if($null -ne $upIn){$upIn})
                if($UpRequired -and !$up.Count){throw "新增$w 须在 upstream 中给出所追溯的$($UpName) ID"}
                & $checkUp $up "新增$w"
                $miss=@($attrs.Keys|Where-Object {$attrs[$_].required -and !$av.Contains($_)})
                if($miss.Count){throw "新增$w 须在 attributes 中给出属性：$($miss -join '、')"}
                $at=$av;$id=$null;$idNote=''
                if($alloc.Contains($c.key)){
                    # 沿用上一轮分配的 ID；若已被基线占用（如其他 CR 已合入）或模块改变，则重新分配并注明
                    $a=$alloc[$c.key];$why=''
                    if($a.module -cne $c.module){$why="模块由 $($a.module) 改为 $($c.module)"}
                    elseif($BL.ContainsKey($a.id)){$why='已被基线中的其他条目占用'}
                    if($why){$idNote="ID 由 $($a.id) 改为 {0}（原 ID $why）"}else{$id=$a.id}
                    if(!$why -and $resv.ContainsKey($id)){$idNote="候选 ID $id 同时被 $($resv[$id]) 分配，合入前请协调"}
                }
                if(!$id){
                    $max[$c.module]++
                    $id=$m.prefix+([long]$max[$c.module]).ToString("D$($m.digits)")
                    $alloc[$c.key]=[ordered]@{key=$c.key;id=$id;module=$c.module}
                    if($idNote){$idNote=$idNote -f $id}
                }
                if($idNote){$stat.idNotes+="$($c.key)：$idNote";$notes=@($idNote)+$notes}
                $doc=$docOf[$c.module];$before='';$oldUp=@();$tiOut=$ti
                $op='新增';$stat.adds++;$keyId[$c.key]=$id;$after[$id]=$type
            }
            default{throw "$w 的 op 只能是 add、change 或 delete：$($c.op)"}
        }
        if($op -cne '废止'){
            CheckFields $fa $type $w
            # 只检查本条新写或改动的内容；基线中原有、本条未改动的内容不在此拦截
            foreach($n in $FN){
                if($op -cne '新增' -and $fa[$n].Trim() -ceq $BL[$id].fields[$n].Trim()){continue}
                if($fa[$n] -cmatch $PlaceholderPattern){throw "$w 的「$n」含占位词「$($Matches[0])」；信息不足时请提 PR，不要写占位词"}
                if($FieldOf[$n].lint -and $fa[$n]){$l=@(LintText $fa[$n]);if($l.Count){$stat.lint++;$notes+="【自动检查】「$n」$($l -join '；')"}}
            }
            if($ti -and ($op -ceq '新增' -or $ti -cne $BL[$id].title) -and $ti -cmatch $PlaceholderPattern){throw "$w 的标题含占位词「$($Matches[0])」"}
            if($fa[$MainField].StartsWith($ObsoleteMark)){throw "$w 的「$MainField」不能以 $ObsoleteMark 开头；废止请用 op=delete"}
        }
        if($targeted.ContainsKey($id)){throw "同一条目在 CR 中出现两次：$id"};$targeted[$id]=$true
        $stat.conf[$c.confidence]++;$stat.byModule[$c.module]=1+[int]$stat.byModule[$c.module]
        & $mark $c.refs $op "$id（$($c.key)）" $c.why
        $pend.Add([pscustomobject]@{key=$c.key;op=$op;conf=$c.confidence;module=$c.module;doc=$doc;chapter=$ch;id=$id;title=$tiOut;before=$before;fields=$fa;type=$type;oldUp=$oldUp;up=$up;attrs=$at;why=$c.why;impact=$c.impact;notes=$notes;attention=([string]$c.attention).Trim();rt=$rt})
    }
    # 引用其他条目的字段：key 换成分配的 ID；被引用的条目须在本 CR 之后仍有效、类型符合
    foreach($p in $pend){
        if($p.op -ceq '废止'){continue}
        foreach($f in $RefFields){
            if(!(Applies $f $p.type)){continue}
            $res=@()
            foreach($x in @(SplitIds $p.fields[$f.name])){
                $rid=if($keyId.ContainsKey($x)){$keyId[$x]}else{$x}
                if(!$after.ContainsKey($rid)){throw "条目 $($p.key) 的「$($f.name)」引用的 $x 不存在或已废止（只能引用$($Item)基线中未废止的条目，或本轮新增条目的 key）"}
                if(@(Arr $f.ref.types).Count -and @($f.ref.types) -cnotcontains $after[$rid]){throw "条目 $($p.key) 的「$($f.name)」引用的 $rid 类型为「$($after[$rid])」，应为 $(@($f.ref.types) -join '／')"}
                $res+=$rid
            }
            $res=@($res|Select-Object -Unique)
            if(!$f.ref.multi -and $res.Count -gt 1){throw "条目 $($p.key) 的「$($f.name)」只能填一个条目"}
            $p.fields[$f.name]=IdList $res
        }
    }
    $deleted=@{};foreach($p in $pend){if($p.op -ceq '废止'){$deleted[$p.id]=$true}}
    if($deleted.Count){
        foreach($b in $BL.Values){
            if($b.obsolete -or $targeted.ContainsKey($b.id)){continue}
            foreach($f in $RefFields){if(Applies $f $b.type){foreach($x in @(SplitIds $b.fields[$f.name])){if($deleted.ContainsKey($x)){throw "条目 $($b.id) 的「$($f.name)」引用了本轮废止的 $($x)：请同时变更或废止 $($b.id)"}}}}
        }
    }
    $cr=New-Object 'System.Collections.Generic.List[object]'
    foreach($p in $pend){
        $att=(@($p.notes)+@($p.attention)|Where-Object {$_}) -join '；'
        $row=@{'CR编号'=$cfg.case;'轮次'=$snap.run;'条目键'=$p.key;'操作'=$p.op;'AI置信度'=$p.conf;'模块'=$p.module;'基线文档'=$p.doc;'章节号'=$p.chapter;'标题'=$p.title;'变更前内容'=$p.before
            '属性'=(AttrText $p.attrs);'变更理由'=$p.why;'影响分析'=$p.impact;'审核关注点'=$att;'依据来源'=$p.rt}
        $row[$IdCol]=$p.id;foreach($n in $FN){$row[$n]=$p.fields[$n]}
        $row["变更前$UpCol"]=if($p.op -cne '新增'){IdList $p.oldUp}else{''};$row[$UpCol]=IdList $p.up
        $cr.Add(@(foreach($h in $crH){[string]$row[$h]}))
    }
    $iDoc=CI '基线文档';$iCh=CI '章节号';$iId=CI $IdCol
    $sorted=@(foreach($r in $cr){[pscustomobject]@{d=('{0:D3}' -f [int]$docRank[$r[$iDoc]]);k=(ChapterKey $r[$iCh]);id=$r[$iId];r=$r}})|Sort-Object d,k,id
    $crRows=New-Object 'System.Collections.Generic.List[object]';foreach($x in $sorted){$crRows.Add($x.r)}
    # 本 CR 之后各条目追溯的上游（用于废止一致性、不适用冲突与追溯缺口）
    $ownUp=@{};foreach($b in $BL.Values){if(!$b.obsolete -and (!$scope -or $scope -ccontains $b.module)){$ownUp[$b.id]=@($b.upstream)}}
    foreach($p in $pend){if($p.op -ceq '废止'){$ownUp.Remove($p.id)}else{$ownUp[$p.id]=@($p.up)}}

    $pr=New-Object 'System.Collections.Generic.List[object]';$open=@{};$closed=@{};$oldQ=@{};$openRefs=@{}
    if($snap.previous_register){foreach($q in @($snap.previous_register.questions)){if($q){$oldQ[$q.key]=$q}}}
    foreach($q in $reply.questions){
        Need $q @('key','module','question','impact') 'questions 条目'
        $rt=& $refText $q "PR $($q.key)" $false
        if($open.ContainsKey($q.key)){throw "PR 编号重复：$($q.key)"};$open[$q.key]=$true
        foreach($r in $q.refs){$openRefs[$r]=$true}
        $ans=@($snap.pr_answers|Where-Object {$_ -and $_.key -ceq $q.key})|Select-Object -First 1
        & $mark $q.refs 'PR' $q.key $q.question
        $pr.Add(@($cfg.case,$snap.run,$q.key,$q.module,$q.question,$q.impact,$rt,[string]$q.options,[string]$ans.answer,[string]$ans.author,[string]$ans.revised_input))
    }
    $na=[ordered]@{}
    foreach($o in $reply.other){
        Need $o @('kind','why') 'other 条目'
        $null=& $refText $o 'other 条目' $false
        $upRefs=@($o.refs|Where-Object {$upMap.ContainsKey($_)})
        switch -CaseSensitive ($o.kind){
            'unchanged'{
                $t=[string]$o.target
                if(!$t -or !$BL.ContainsKey($t)){throw "unchanged 条目须在 target 中填已覆盖这些上游条目的$($Item) ID：$t"}
                if($BL[$t].obsolete){throw "unchanged 条目的 target $t 已废止"}
                if($targeted.ContainsKey($t)){throw "$t 同时出现在 CR 与 unchanged 中"}
                if(!$upRefs.Count){throw "unchanged 条目（$t）的 refs 须包含它覆盖的上游 ID"}
                foreach($s in $upRefs){if(@($BL[$t].upstream) -cnotcontains $s){throw "$t 未追溯 $($s)：若 $t 已覆盖 $s，请用 change 在 upstream 中补充 $s；否则请改用其他处理"}}
                & $mark $o.refs '已覆盖' $t $o.why
            }
            'not_applicable'{
                if($o.target){throw 'not_applicable 条目的 target 应留空'}
                if(!$upRefs.Count -or $upRefs.Count -ne @($o.refs).Count){throw "not_applicable 条目的 refs 只能填不需要本步骤条目的上游 ID"}
                foreach($s in $upRefs){$na[$s]=$true}
                & $mark $o.refs '不适用' '' $o.why
            }
            'context'{
                if($o.target -or @($o.refs|Where-Object {!$refMap.ContainsKey($_)}).Count){throw 'context 条目只用于参考资料中的背景内容：refs 只填 references 中的 ref，target 留空'}
                & $mark $o.refs '背景' '' $o.why
            }
            'out_of_scope'{if(!$scope){throw 'out_of_scope 只用于分组子任务；整体分析时请按 unchanged／not_applicable 处理或提 PR'}}
            default{throw "other 条目的 kind 只能是 unchanged、not_applicable 或 context：$($o.kind)"}
        }
    }
    foreach($s in $na.Keys){foreach($k in $ownUp.Keys){if(@($ownUp[$k]) -ccontains $s){throw "上游 $s 被判为不需要本步骤条目，但 $k 追溯了它：请统一结论"}}}
    foreach($r in $reply.resolved){
        Need $r @('key','reason') 'resolved 条目'
        $null=& $refText $r "已解决 PR $($r.key)" $true
        if(!$oldQ.ContainsKey($r.key)){throw "resolved 引用了上一轮不存在的 PR：$($r.key)"}
        if($closed.ContainsKey($r.key) -or $open.ContainsKey($r.key)){throw "PR $($r.key) 不能同时为已解决和未决，或重复关闭"}
        $hasAnswer=@($snap.pr_answers|Where-Object {$_ -and $_.key -ceq $r.key -and ![string]::IsNullOrWhiteSpace($_.answer)}).Count
        if(!$hasAnswer -and !$snap.inputs_revised){throw "PR $($r.key) 无答复且输入未修订，不能关闭，请继续列入 questions"}
        $closed[$r.key]=$true
        & $mark $r.refs 'PR 已关闭' $r.key $r.reason
    }
    foreach($k in $oldQ.Keys){if(!$closed.ContainsKey($k) -and !$open.ContainsKey($k)){throw "上一轮 PR $k 既未继续也未关闭：仍未解决请原编号列入 questions，已解决请列入 resolved"}}
    $missing=@($focus.Keys|Where-Object {!$cover.ContainsKey($_)})
    if($missing.Count){throw "以下上游条目未被处理（每条 focus 为 true 的上游条目都须出现在 changes、questions 或 other 的 refs 中）：$($missing -join '，')"}
    # 废止一致性：上游条目废止后，追溯它的条目须废止或调整追溯
    foreach($s in $focus.Keys){
        if(!$upMap[$s].obsolete){continue}
        foreach($k in @($ownUp.Keys)){if(@($ownUp[$k]) -ccontains $s){throw "上游 $s 已废止，追溯它的 $k 须废止（op=delete）或调整追溯（op=change，upstream 中去掉 $s）"}}
    }
    # 追溯缺口：本 CR 之后仍没有条目追溯、且本轮未判为不适用或待澄清的上游条目（在追溯范围内、未废止）
    $tracedAfter=@{};foreach($k in $ownUp.Keys){foreach($u in @($ownUp[$k])){$tracedAfter[$u]=$true}}
    $gap=@(Arr $snap.up_items|Where-Object {!$_.obsolete -and !$_.nontrace -and !$tracedAfter.ContainsKey($_.id) -and !$na.Contains($_.id) -and !$openRefs.ContainsKey($_.id)}|ForEach-Object id)
    $tr=New-Object 'System.Collections.Generic.List[object]'
    $row4={param($id,$type,$file,$loc,$text,$chg)$l=@($trace[$id]|Where-Object {$_});@($id,$type,$file,$loc,$text,$chg,((@($l|ForEach-Object {$_[0]})|Select-Object -Unique) -join '、'),((@($l|ForEach-Object {$_[1]}|Where-Object {$_})|Select-Object -Unique) -join "`n"),((@($l|ForEach-Object {$_[2]})|Select-Object -Unique) -join "`n"))}
    foreach($s in @(Arr $snap.up_items)){if($s.focus -or $cited.ContainsKey($s.id)){$tr.Add((& $row4 $s.id $UpName $s.file "章节 $($s.chapter)" "$($s.title)`n$(FieldsTextOf $s.fields)" $(if($s.change){$s.change.op}else{'—'})))}}
    foreach($s in @(Arr $snap.ctx_items)){if($cited.ContainsKey($s.id)){$tr.Add((& $row4 $s.id $CtxName $s.file "章节 $($s.chapter)" "$($s.title)`n$(FieldsTextOf $s.fields)" $(if($s.change){$s.change.op}else{'—'})))}}
    foreach($x in @(Arr $snap.sources)){if($cited.ContainsKey($x.ref)){$tr.Add((& $row4 $x.ref '参考资料' $x.file $x.locator $x.text ''))}}
    [ordered]@{cr=$crRows;pr=$pr;alloc=$alloc;stat=$stat;trace=$tr;newCh=$newCh;gap=$gap;na=@($na.Keys)}
}
# 上游、关联条目的字段文字（各格式字段不同，按对象中的字段原样列出）
function FieldsTextOf($o){if(!$o){return ''};(@(foreach($p in $o.PSObject.Properties){if([string]$p.Value){"$($p.Name)：$($p.Value)"}})) -join "`n"}


# ---------- 写出 CR 表（含概览页）、PR 表与登记 ----------
function ScopeText($snap){
    $ups=@(Arr $snap.up_items);$fo=@($ups|Where-Object {$_.focus});$n=$fo.Count
    if($snap.mode -ceq '增量'){
        $ops=@($fo|Where-Object {$_.change}|ForEach-Object {$_.change.op})
        $cnt={param($x)@($ops|Where-Object {$_ -ceq $x}).Count}
        $via=& $cnt '关联变化'
        "增量：依据 $((@($snap.cr_tables|ForEach-Object name)) -join '、')；需处理的$($UpName) $n 条（新增 $(& $cnt '新增')、变更 $(& $cnt '变更')、废止 $(& $cnt '废止')$(if($via){"、关联变化 $via"})）"
    }else{"全量核对：未提供上游 CR 表，核对范围内的$($UpName) $n 条$(if($UpTypes.Count){"（类型为 $($UpTypes -join '／')）"})"}
}
function WriteOutputs($rd,$snap,$reply,$res,$how){
    $run=$snap.run;$crName=OutName 'CR' $run;$prName=OutName 'PR' $run;$meta=Join-Path $rd 'meta'
    foreach($nm in $crName,$prName){if(Test-Path -LiteralPath (Join-Path $rd $nm)){throw "已存在 $nm，但本轮未完成导出。请删除该文件后重试。"}}
    $st=$res.stat;$c=$st.conf;$lowMid=$c['中']+$c['低']
    $refFiles=@(Arr $snap.files|Where-Object {$_.key})
    $docText=(@($snap.baselines|ForEach-Object {$f=$_.file;"$f（$($_.modules -join '、')，$(@($snap.baseline|Where-Object {$_.file -ceq $f}).Count) 条）"}) -join '；')
    $warn=@($snap.warnings|Where-Object {$_})
    $ctxDocs=@(Arr $snap.context)
    $overview=@(
        @('CR 编号',"$($cfg.case)　第 $run 轮$(if($snap.previous){"（接续 $($snap.previous)）"})"),
        @('步骤',"$StepTitle（$ToolVersion）"),
        @('生成方式',$how),
        @('分析范围',(ScopeText $snap)),
        @("$($UpName)基线","$((@($snap.upstream|ForEach-Object {"$($_.file)（范围内 $($_.count) 条）"})) -join '；')$(if($UpSrc.prefixes.Count){"；范围：ID 前缀 $($UpSrc.prefixes -join '、')"})$(if($UpSrc.exclude.Count){"；不需本步骤覆盖：$((@($UpSrc.exclude.Keys|ForEach-Object {"$_ 为 $($UpSrc.exclude[$_] -join '／')"})) -join '，')"})")
    )
    if($CtxSpec){$overview+=,@("$($CtxName)基线（关联）",$(if($ctxDocs.Count){(@($ctxDocs|ForEach-Object {"$($_.file)（$($_.count) 条）"})) -join '；'}else{'未配置'}))}
    $overview+=@(
        @('参考资料',$(if($refFiles.Count){"$($refFiles.Count) 份（$((@($refFiles|ForEach-Object name)) -join '、')），共 $(@($snap.sources).Count) 段，按需引用"}else{'无'})),
        @("$($Item)基线",$docText),
        @('CR 条目',"共 $($res.cr.Count) 条：新增 $($st.adds)，变更 $($st.chgs)，废止 $($st.dels)$(if($st.byModule.Count){'；'+((@($st.byModule.Keys|ForEach-Object {"$_ $($st.byModule[$_])"})) -join '，')})"),
        @('AI 置信度',"高 $($c['高'])，中 $($c['中'])，低 $($c['低'])"),
        @('不适用',$(if($res.na.Count){"$($res.na.Count) 条$($UpName)判为不需要本步骤条目：$($res.na -join '、')（理由见「追溯」页）"}else{'无'})),
        @('追溯缺口',$(if($res.gap.Count){"$($res.gap.Count) 条范围内的$($UpName)尚无$($Item)追溯（不含本轮判为不适用、待澄清的）：$($res.gap -join '、')。请确认是否不需要本步骤条目，或需在后续 CR 中补充"}else{'无'})),
        @('新建章节',$(if($res.newCh.Count){(@(foreach($d in $res.newCh.Keys){foreach($k in $res.newCh[$d].Keys){"$d：$k $($res.newCh[$d][$k])"}})) -join "`n"}else{'无'})),
        @('自动检查',$(if($st.lint){"$($st.lint) 条有措辞提示（审核关注点中以【自动检查】开头），请顺带核对"}else{'无'})),
        @('ID 调整',$(if($st.idNotes.Count){$st.idNotes -join "`n"}else{'无'})),
        @('建议审核方式',$(if($lowMid){"先看「AI置信度」为中、低的 $lowMid 条（已标色）及「审核关注点」，核对「$UpCol」是否完整；再抽查置信度为高的条目；在「评审结论」列下拉选择 采纳／修改后采纳／退回"}else{"条目置信度均为高，可按「审核关注点」抽查，并核对「$UpCol」后批量采纳；在「评审结论」列下拉选择结论"})),
        @('未决 PR',$(if($res.pr.Count){"$($res.pr.Count) 个，见 $prName。在「项目方答复」列作答（或更新输入、上游基线）后运行 $Tool run -Case $($cfg.case) 继续"}else{"无。审核完成后运行 $Tool merge -Case $($cfg.case) 生成合入后的新版基线"})),
        @('输入追溯',"本轮需处理的$($UpName)和被引用的关联条目、参考资料逐条列出处理结果（新增、变更、废止、已覆盖、不适用、PR），见「追溯」页"),
        @('读取提示',$(if($warn.Count){$warn -join "`n"}else{'无'})),
        @('AI 交接说明',[string]$reply.handoff)
    )
    $stage=Join-Path $rd ('.export-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($stage)
    try{
        WriteWorkbook (Join-Path $stage $crName) @(
            @{name='概览';headers=@('项目','内容');widths=@(18,110);rows=$overview;keyBold=$true},
            (CrSheet $res.cr),
            @{name='追溯';headers=$trH;widths=$trW;rows=$res.trace;highlight=@(@{col=7;values=[ordered]@{'PR'=1;'不适用'=1}})}
        )
        if($res.pr.Count){WriteWorkbook (Join-Path $stage $prName) @(PrSheet $res.pr)}
        $reg=[ordered]@{case=$cfg.case;run=$run;how=$how;mode=$snap.mode;changes=$reply.changes;questions=$reply.questions;resolved=$reply.resolved;not_applicable=$res.na;allocations=@($res.alloc.Values);handoff=$reply.handoff}
        PutText (Join-Path $stage 'register.json') (JsonText $reg)
        [IO.File]::Move((Join-Path $stage $crName),(Join-Path $rd $crName))
        if($res.pr.Count){[IO.File]::Move((Join-Path $stage $prName),(Join-Path $rd $prName))}
        [IO.File]::Move((Join-Path $stage 'register.json'),(Join-Path $meta 'register.json'))
    }finally{if(Test-Path -LiteralPath $stage){[IO.Directory]::Delete($stage,$true)}}
    "已完成 $($cfg.case) $run：CR $($res.cr.Count) 条（新增 $($st.adds)、变更 $($st.chgs)$(if($st.dels){"、废止 $($st.dels)"})；AI 置信度 高 $($c['高'])／中 $($c['中'])／低 $($c['低'])），未决 PR $($res.pr.Count) 个。"
    "  CR 表：runs\$($cfg.case)\$run\$crName（先看「概览」页）"
    if($res.pr.Count){
        "  PR 表：runs\$($cfg.case)\$run\$prName"
        "下一步：在 PR 表「项目方答复」「答复人」列作答，或更新输入，然后运行 $Tool run -Case $($cfg.case)。"
    }else{"下一步：在 CR 表「评审结论」「评审人」列完成审核后，运行 $Tool merge -Case $($cfg.case) 生成合入后的新版基线。"}
}

# ---------- 自动调用 AI：对话、本地校验、自动修正 ----------
function ParseReply($text){
    try{$r=ConvertFrom-Json -InputObject (ExtractJson $text)}catch{throw "回复不是有效的 JSON：$($_.Exception.Message)"}
    if($r -isnot [pscustomobject]){throw '回复须为一个 JSON 对象'}
    $r
}
function Converse($p,$text,$snap,$scope,$label,$token){
    $logDir=Join-Path $p.rd 'ai';[void][IO.Directory]::CreateDirectory($logDir)
    $sys="你是汽车电子系统与软件工程师的助手。严格按用户消息中的规则完成 $StepTitle，只输出一个 JSON 对象，不加任何说明文字。"
    $messages=New-Object 'System.Collections.Generic.List[object]'
    $messages.Add([ordered]@{role='system';content=$sys});$messages.Add([ordered]@{role='user';content=$text})
    for($i=0;$i -le $ai.max_repair;$i++){
        $resp=InvokeChat $ai $messages.ToArray()
        PutText (Join-Path $logDir "$label-$i.txt") $resp.content
        if($resp.finish -eq 'length'){return @{truncated=$true}}
        try{
            $reply=ParseReply $resp.content
            $reply|Add-Member -NotePropertyName token -NotePropertyValue $token -Force
            $null=BuildOutputs $snap $reply $scope
            return @{reply=$reply;model=$resp.model;repairs=$i}
        }catch{
            $err=$_.Exception.Message
            PutText (Join-Path $logDir "$label-$i.error.txt") $err
            if($i -ge $ai.max_repair){throw "AI 回复经 $i 次自动修正仍未通过校验：$err`n记录见 runs\$($cfg.case)\$($p.run)\ai\。可调整提示词后重试，或改用人工方式：把 task.md 发给 AI，返回内容保存为 reply.json 后运行 $Tool run -Case $($cfg.case)。"}
            "  校验未通过，已请 AI 自动修正（第 $($i+1) 次）：$err"|Write-Host
            $messages.Add([ordered]@{role='assistant';content=$resp.content})
            $messages.Add([ordered]@{role='user';content="上一次输出未通过本地校验：$err`n请修正后重新输出完整的 JSON 对象（包含全部条目，不要只输出修改部分），不要附加说明文字。"})
        }
    }
}
# 按基线文档分组生成子任务快照：只带本组的条目（其他模块的条目只带 ID、类型、标题，供引用），上游与关联条目全部带上
function SubSnapshot($p,$group,$first){
    $s=ConvertFrom-Json -InputObject $p.raw
    $mods=@($group.modules)
    $others=@($s.baseline|Where-Object {$_ -and $_.file -cne $group.file -and !$_.obsolete}|ForEach-Object {[ordered]@{id=$_.id;module=$_.module;type=[string]$_.type;title=$_.title}})
    $s|Add-Member -NotePropertyName other_items -NotePropertyValue $others -Force
    $s.baselines=@($s.baselines|Where-Object {$_.file -ceq $group.file})
    $s.baseline=@($s.baseline|Where-Object {$_ -and $_.file -ceq $group.file})
    if($s.previous_register){
        $s.previous_register.questions=@($s.previous_register.questions|Where-Object {$_ -and (($mods -ccontains $_.module) -or ($first -and !$modules.Contains($_.module)))})
        $s.previous_register.changes=@($s.previous_register.changes|Where-Object {$_ -and $mods -ccontains $_.module})
        $keys=@($s.previous_register.questions|ForEach-Object key)
        $s.pr_answers=@($s.pr_answers|Where-Object {$_ -and $keys -ccontains $_.key})
    }
    $raw=JsonText $s
    @{snap=(ConvertFrom-Json -InputObject $raw);raw=$raw;token=(HashText $raw)}
}
function ScopeNote($group,$first,$snap){
    $t="本子任务只负责模块：$($group.modules -join '、')（基线文档 $($group.file)）。输入数据中的 baseline 只包含这些模块的条目；other_items 为其他模块的有效条目（只有 ID、类型和标题），可在引用字段中引用。`n"+
       "请处理全部 focus 上游条目：需要本范围模块的条目覆盖的，按规则输出（一条上游条目可能同时需要多个模块的条目，只输出本范围的部分）；完全由其他模块覆盖的，写入 other，kind 为 out_of_scope，refs 填该上游 ID，target 留空。changes 中的 module 只能是本范围的模块。"
    if($first){$t+="`n确定不需要本步骤任何条目的上游条目，由本子任务写 not_applicable；上一轮模块为「待定」的 PR 也由本子任务续答或关闭。"}else{
        $t+="`n不要使用 not_applicable：本范围不涉及的上游条目一律写 out_of_scope。"
        # 「待定」PR 只交给第 1 组续答或关闭；其答复可能把上游条目归入本组的模块，因此一并告知本组
        $pend=@(if($snap.previous_register){@($snap.previous_register.questions)|Where-Object {$_ -and !$modules.Contains([string]$_.module)}})
        if($pend.Count){
            $t+="`n上一轮有模块为「待定」的 PR（由第 1 组续答或关闭，本子任务不要列入 questions 或 resolved）。若答复要求把其中的上游条目归入本范围的模块，请在本子任务中按规则输出对应条目："
            foreach($q in $pend){
                $a=@($snap.pr_answers|Where-Object {$_ -and $_.key -ceq $q.key -and $_.answer})|Select-Object -First 1
                $t+="`n- $($q.key)：$($q.question)（涉及 $(IdList @($q.refs))）$(if($a){"答复：$($a.answer)（$($a.author)）"}else{'尚无答复'})"
            }
        }
    }
    $t
}
# 合并各组结果；所有组都未认领的 focus 上游条目自动生成「待定」PR
function MergeReplies($p,$results){
    $m=[ordered]@{token=$p.token;changes=@();questions=@();other=@();resolved=@();handoff=''}
    $ck=@{};$qk=@{};$hand=@();$covered=@{};$i=0
    foreach($x in $results){
        # 条目键与前面分组重复时改名，并同步改写本组引用字段中的该键（引用字段可用本轮新增条目的 key）
        $ren=@{}
        foreach($c in @($x.reply.changes)){if($c){$k=$c.key;$j=2;while($ck.ContainsKey($k)){$k="$($c.key)-$j";$j++};$ck[$k]=$true;if($k -cne $c.key){$ren[$c.key]=$k};$c.key=$k;$m.changes+=$c;foreach($r in $c.refs){$covered[$r]=$true}}}
        if($ren.Count){
            foreach($c in @($x.reply.changes)){
                if(!$c -or !$c.fields){continue}
                foreach($f in $RefFields){
                    $fp=$c.fields.PSObject.Properties[$f.name];if(!$fp){continue}
                    $ids=@(SplitIds $(if($fp.Value -is [array]){$fp.Value -join '、'}else{$fp.Value}))
                    if(@($ids|Where-Object {$ren.ContainsKey($_)}).Count){$fp.Value=IdList @($ids|ForEach-Object {if($ren.ContainsKey($_)){$ren[$_]}else{$_}})}
                }
            }
        }
        foreach($q in @($x.reply.questions)){if($q){$k=$q.key;$j=2;while($qk.ContainsKey($k)){$k="$($q.key)-$j";$j++};$qk[$k]=$true;$q.key=$k;$m.questions+=$q;foreach($r in $q.refs){$covered[$r]=$true}}}
        foreach($o in @($x.reply.other)){if($o -and $o.kind -cne 'out_of_scope' -and !($o.kind -ceq 'not_applicable' -and $i -gt 0)){$m.other+=$o;foreach($r in $o.refs){$covered[$r]=$true}}}
        foreach($r in @($x.reply.resolved)){if($r){$m.resolved+=$r}}
        if($x.reply.handoff){$hand+="［$($x.group.modules -join '、')］$($x.reply.handoff)"}
        $i++
    }
    $left=@($p.snap.up_items|Where-Object {$_.focus -and !$covered.ContainsKey($_.id)}|ForEach-Object id)
    if($left.Count){
        $uk='Q-UNASSIGNED-UP'
        $q0=@($m.questions|Where-Object {$_.key -ceq $uk})|Select-Object -First 1
        if($q0){
            # 第 1 组续答了上一轮的「待定」PR：本轮仍未认领的条目并入该 PR
            $q0|Add-Member -NotePropertyName refs -NotePropertyValue @(@($q0.refs|Where-Object {$_})+$left) -Force
            $q0.question="$($q0.question)（本轮另有未被任何模块认领的$($UpName)：$($left -join '、')）"
        }else{
            # 上一轮的「待定」PR 已关闭时用新编号，避免与已关闭的 PR 重号
            $rk=@{};foreach($r in $m.resolved){$rk[[string]$r.key]=$true}
            $k=$uk;$j=2;while($qk.ContainsKey($k) -or $rk.ContainsKey($k)){$k="$uk-$j";$j++}
            $m.questions+=[pscustomobject]@{key=$k;module='待定';question="以下$($UpName)未被任何模块认领：$($left -join '、')。是否不需要本步骤的条目，或需要新增模块？";options='A. 不需要本步骤的条目；B. 新增模块（请在配置中添加后重跑）；C. 归入某个已有模块（请注明）';impact='这些上游条目本轮未处理';refs=$left}
        }
    }
    $m.handoff=($hand -join "`n");if(!$m.handoff){$m.handoff='分组处理完成。'}
    [pscustomobject]$m
}
# 导入 AI 回复（export；run 遇到已保存 reply.json 的未完成轮次时也自动调用）
function ExportRound($rd){
    $meta=Join-Path $rd 'meta';$name=Split-Path $rd -Leaf
    if(!(Test-Path -LiteralPath (Join-Path $meta 'snapshot.json'))){throw "找不到轮次 $name"}
    if(IsExported $rd){throw "$name 已完成。如需重新分析，请答复 PR 或更新输入后运行 $Tool run 生成下一轮。"}
    $raw=[IO.File]::ReadAllText((Join-Path $meta 'snapshot.json'),$enc);$snap=ConvertFrom-Json -InputObject $raw
    if([string]$snap.tool -cne $ToolVersion){throw "$name 的任务包由旧版工具（$($snap.tool)）生成，回复格式已变化。请运行 $Tool run -Case $($cfg.case) 按新版重新执行本轮（旧轮次会自动留档到 _未完成）。"}
    if((ProjectSig $snap.project) -cne (ProjectSig $cfg)){throw 'config\project.json 在打包后被修改。请恢复原配置，或重新运行 run 生成新一轮。'}
    $replyPath=Join-Path $rd 'reply.json'
    if(!(Test-Path -LiteralPath $replyPath)){throw "请把 AI 返回的 JSON 保存为 runs\$($cfg.case)\$name\reply.json"}
    try{$text=[IO.File]::ReadAllText($replyPath,$enc)}catch{throw 'reply.json 须为 UTF-8 编码（记事本「另存为」时选择 UTF-8）'}
    $reply=ParseReply $text
    if($reply.token -cne (HashText $raw)){throw 'reply.json 的 token 与本轮不一致：可能把其他轮次的任务发给了 AI，或回复被改动。请重新发送本轮 task.md。'}
    $res=BuildOutputs $snap $reply $null
    WriteOutputs $rd $snap $reply $res 'AI 回复由人工粘贴导入'
}


# ---------- 合入：按审核后的 CR 表生成新版基线（标准格式），不修改项目库中的原文件 ----------
function MdCell($t){[string]$t -replace '\r?\n','<br>'}
# CR 表「属性」列：「属性名：取值；属性名：取值」
function ParseAttrs($s,$at){
    $o=[ordered]@{}
    foreach($part in @(([string]$s) -split '[；;\r\n]+'|ForEach-Object {$_.Trim()}|Where-Object {$_})){
        if($part -notmatch '^(.+?)\s*[：:]\s*(.+)$'){throw "$($at)：「属性」应写成「属性名：取值；属性名：取值」，无法识别「$part」"}
        $n=$Matches[1].Trim();$x=$Matches[2].Trim()
        if(!$attrs.Contains($n)){throw "$($at)：属性「$n」不在配置中"}
        if($attrs[$n].values -cnotcontains $x){throw "$($at)：属性「$n」的取值「$x」不在 $($attrs[$n].values -join '／') 中"}
        $o[$n]=$x
    }
    $o
}
function MergeRound($rd){
    $name=Split-Path $rd -Leaf
    if(!(IsExported $rd)){throw "$name 尚未完成，不能合入"}
    $out=Join-Path $rd '合入'
    if(Test-Path -LiteralPath $out){throw "$name 已生成过合入结果（runs\$($cfg.case)\$name\合入\）。如需按修改后的评审结论重新生成，请先删除该目录。"}
    $raw=[IO.File]::ReadAllText((Join-Path $rd 'meta\snapshot.json'),$enc);$snap=ConvertFrom-Json -InputObject $raw
    if([string]$snap.tool -cne $ToolVersion){throw "$name 由旧版工具（$($snap.tool)）生成，CR 表格式已变化，不能直接合入。请运行 $Tool run -Case $($cfg.case) 生成新一轮（PR 答复与已分配的 ID 会延续），审核后再合入。"}
    if((ProjectSig $snap.project) -cne (ProjectSig $cfg)){throw 'config\project.json 在本轮之后被修改。请运行 run 生成新一轮，审核后再合入。'}
    $later=@(RunDirs|Where-Object {[int]$_.Name.Substring(1) -gt [int]$name.Substring(1)})
    if($later.Count){throw "$name 之后已有轮次 $($later[-1].Name)，请合入最后一轮。"}
    $reg=LoadJson (Join-Path $rd 'meta\register.json')
    $open=@($reg.questions|Where-Object {$_})
    if($open.Count){throw "本轮仍有 $($open.Count) 个未决 PR（$((@($open|ForEach-Object key)) -join '、')）。请答复或更新输入后运行 run 进入下一轮；某个问题决定不在本 CR 处理时，可在 PR 表中答复「本 CR 不处理」，下一轮会将其关闭。"}
    foreach($b in @($snap.upstream)){
        $path=$UpSrc.docs[$b.file]
        if(!$path -or !(Test-Path -LiteralPath $path -PathType Leaf)){throw "找不到$($UpName)基线：$($b.file)"}
        if((FileHash $path) -cne $b.sha256){throw "$($UpName)基线 $($b.file) 在本轮分析之后已被修改（可能合入了其他 CR）。请运行 $Tool run -Case $($cfg.case) 基于新基线生成新一轮，审核后再合入。"}
    }
    foreach($b in @($snap.baselines)){
        $d=@($docs.Values|Where-Object {$_.file -ceq $b.file})[0]
        if(!$d -or !(Test-Path -LiteralPath $d.path -PathType Leaf)){throw "找不到$($Item)基线：$($b.file)"}
        if((FileHash $d.path) -cne $b.sha256){throw "$($Item)基线 $($b.file) 在本轮分析之后已被修改（可能已合入其他 CR）。请运行 $Tool run -Case $($cfg.case) 基于新基线生成新一轮，审核后再合入。"}
    }
    $reply=ParseReply ([IO.File]::ReadAllText((Join-Path $rd 'reply.json'),$enc))
    $res=BuildOutputs $snap $reply $null
    $expect=@{};foreach($r in $res.cr){$e=[ordered]@{};for($i=0;$i -lt $crH.Count;$i++){$e[$crH[$i]]=[string]$r[$i]};$expect[$e['条目键']]=$e}
    $upMap=@{};foreach($s in @(Arr $snap.up_items)){$upMap[$s.id]=$s}
    $ctxIds=@{};foreach($s in @(Arr $snap.ctx_items)){$ctxIds[$s.id]=$true}
    $srcMap=@{};foreach($s in @(Arr $snap.sources)){$srcMap[$s.ref]=$s}
    $refsOf=@{};foreach($c in @($reply.changes)){$refsOf[$c.key]=@($c.refs)}
    $chOf=@{};foreach($b in @($snap.baselines)){$chOf[$b.file]=@(@($b.chapters)|Where-Object {$_}|ForEach-Object chapter)}
    $BL=@{};foreach($b in @(Arr $snap.baseline)){$BL[$b.id]=[pscustomobject]@{id=$b.id;type=[string]$b.type;title=[string]$b.title;file=[string]$b.file;chapter=[string]$b.chapter;fields=(FieldMap $b.fields);upstream=@(Arr $b.upstream);obsolete=[bool]$b.obsolete}}

    # 读取审核后的 CR 表：工具生成的列不可修改，可编辑章节号（仅新增）、标题、各字段、追溯列、属性与评审列
    $crFile=Join-Path $rd (OutName 'CR' $name)
    $fixed=@($crH|Where-Object {$crEdit -cnotcontains $_ -and $_ -cne '条目键'})
    $got=@{};$items=@()
    foreach($row in (RecordRows $crFile 'CR' $crH)){
        $v=$row.data;$k=$v['条目键'].Trim();$at="CR 表第 $($row.row) 行（$k）"
        if(!$k -and !(@($v.Values|Where-Object {$_.Trim()}).Count)){continue}
        if(!$expect.ContainsKey($k) -or $got.ContainsKey($k)){throw "$($at)：条目键被修改或重复。请保留工具生成的全部行，只修改可编辑的列。"}
        $got[$k]=$true;$e=$expect[$k]
        foreach($n in $fixed){if($v[$n].Trim() -cne $e[$n].Trim()){throw "$($at)：「$n」列由工具生成，不可修改"}}
        $concl=$v['评审结论'].Trim();$who=$v['评审人'].Trim()
        if($reviewValues -cnotcontains $concl){throw "$($at)：「评审结论」须为 $($reviewValues -join '／')$(if($concl){"（现为「$concl」）"}else{'（未填写）'})。全部条目审核后才能合入。"}
        if(!$who){throw "$($at)：未填写评审人"}
        if($concl -ceq '修改后采纳' -and !$v['评审意见'].Trim()){throw "$($at)：「修改后采纳」须在「评审意见」中说明修改内容"}
        $attrNow=if($concl -ceq '退回'){[ordered]@{}}else{ParseAttrs $v['属性'] $at}
        $upNow=@(SplitIds $v[$UpCol])
        $fNow=[ordered]@{};foreach($n in $FN){$x=$v[$n].Trim();if($FieldOf[$n].ref){$x=IdList @(SplitIds $x)};$fNow[$n]=$x}
        # 评审人改动了 AI 草案时须明确选「修改后采纳」，改动前后写入合入说明
        $diff=@(foreach($n in $crReviewEdit){
            $a=$e[$n].Trim()
            $b=if($n -ceq '属性'){if($concl -ceq '退回'){$v[$n].Trim()}else{AttrText $attrNow}}elseif($n -ceq $UpCol){IdList $upNow}elseif($fNow.Contains($n)){$fNow[$n]}else{$v[$n].Trim()}
            if($a -cne $b){[pscustomobject]@{col=$n;from=$a;to=$b}}
        })
        if($e['操作'] -ceq '废止' -and ($diff.Count -or $concl -ceq '修改后采纳')){throw "$($at)：废止条目只能选「采纳」或「退回」，不能修改内容"}
        if($diff.Count -and $concl -ceq '采纳'){throw "$($at)：已修改「$((@($diff|ForEach-Object col)) -join '」「')」，评审结论请选「修改后采纳」并在「评审意见」中说明；如不想修改，请恢复为工具生成的内容"}
        $type=if($TypeField){$fNow[$TypeField]}else{''}
        $it=[pscustomobject]@{key=$k;op=$e['操作'];doc=$e['基线文档'];id=$e[$IdCol];chapter=$v['章节号'].Trim();title=$v['标题'].Trim();fields=$fNow;type=$type;upstream=$upNow;attrs=$attrNow;concl=$concl;who=$who;diff=$diff;note=$v['评审意见'].Trim()}
        if($concl -cne '退回'){
            if($it.op -cne '废止'){
                CheckFields $fNow $type $at
                if($it.op -ceq '变更' -and $TypeField -and $type -cne $BL[$it.id].type){throw "$($at)：不能修改「$TypeField」（原为「$($BL[$it.id].type)」）"}
                foreach($n in $FN){
                    if($it.op -ceq '变更' -and $fNow[$n] -ceq $BL[$it.id].fields[$n].Trim()){continue}
                    if($fNow[$n] -cmatch $PlaceholderPattern){throw "$($at)：「$n」含占位词「$($Matches[0])」，请补全后再合入"}
                }
                if($fNow[$MainField].StartsWith($ObsoleteMark)){throw "$($at)：「$MainField」不能以 $ObsoleteMark 开头"}
                if($UpRequired -and !$upNow.Count){throw "$($at)：「$UpCol」不能为空，每条$($Item)须至少追溯一条$($UpName)"}
                foreach($u in $upNow){
                    if(!$upMap.ContainsKey($u)){throw "$($at)：「$UpCol」中的 $u 不在$($UpName)基线（本步骤范围）中"}
                    if($upMap[$u].obsolete){throw "$($at)：「$UpCol」中的 $u 已废止"}
                    if($upMap[$u].nontrace){throw "$($at)：「$UpCol」中的 $u 类型为「$($upMap[$u].type)」，只能追溯类型为 $($UpTypes -join '／') 的$($UpName)"}
                }
            }
            if($it.op -ceq '变更'){
                if($it.chapter -cne $e['章节号']){throw "$($at)：变更条目不调整章节，章节号应为 $($e['章节号'])"}
                # 标题列为「原标题 → 新标题」（标题未变时为原标题）：只去掉原标题前缀，标题本身含「 → 」时不受影响
                $pre="$($BL[$it.id].title) → ";if($BL[$it.id].title -and $it.title.StartsWith($pre,[StringComparison]::Ordinal)){$it.title=$it.title.Substring($pre.Length).Trim()}
            }elseif($it.op -ceq '新增'){
                $set=@($chOf[$it.doc]);$nc=$res.newCh[$it.doc]
                if($set.Count -and $set -cnotcontains $it.chapter -and !($nc -and $nc.Contains($it.chapter))){throw "$($at)：章节号「$($it.chapter)」不在基线 $($it.doc) 中，也不是本轮 AI 提议的新章节（需要其他新章节时，请先在项目库的基线中建好章节标题行，再运行 run 生成新一轮）"}
                if(!$set.Count -and $it.chapter){throw "$($at)：基线 $($it.doc) 没有章节，章节号应留空"}
                if(!$it.title){throw "$($at)：新增条目须填写标题"}
                $miss=@($attrs.Keys|Where-Object {$attrs[$_].required -and !$attrNow.Contains($_)})
                if($miss.Count){throw "$($at)：新增条目须在「属性」中给出：$($miss -join '、')"}
            }
        }
        $basis=@(foreach($r in $refsOf[$k]){if($upMap.ContainsKey($r) -or $ctxIds.ContainsKey($r)){$r}elseif($srcMap.ContainsKey($r)){"$($srcMap[$r].file) $($srcMap[$r].locator)"}})|Select-Object -Unique
        $it|Add-Member -NotePropertyName trace -NotePropertyValue ("$($cfg.case)：依据 "+($basis -join '；'))
        $items+=$it
    }
    $miss=@($expect.Keys|Where-Object {!$got.ContainsKey($_)})
    if($miss.Count){throw "CR 表缺少条目：$($miss -join '、')。请保留工具生成的全部行，退回的条目在「评审结论」中选择「退回」。"}
    $acc=@($items|Where-Object {$_.concl -cne '退回'});$back=@($items|Where-Object {$_.concl -ceq '退回'})
    # 追溯缺口按审核后的结果重新计算：退回的条目不生效，修改后采纳的以审核后的追溯为准
    $upAfter=@{};foreach($b in $BL.Values){if(!$b.obsolete){$upAfter[$b.id]=@($b.upstream)}}
    foreach($it in $acc){if($it.op -ceq '废止'){$upAfter.Remove($it.id)}else{$upAfter[$it.id]=@($it.upstream)}}
    $tracedNow=@{};foreach($l in $upAfter.Values){foreach($u in @($l)){$tracedNow[$u]=$true}}
    $gapNow=@(Arr $snap.up_items|Where-Object {!$_.obsolete -and !$_.nontrace -and !$tracedNow.ContainsKey($_.id) -and @($res.na) -cnotcontains $_.id}|ForEach-Object id)
    # 引用检查（按审核后的内容）：被引用的条目合入后须仍有效、类型符合；被退回的新增条目不能被引用
    $final=@{};foreach($b in $BL.Values){if(!$b.obsolete){$final[$b.id]=$b.type}}
    foreach($it in $acc){if($it.op -ceq '废止'){$final.Remove($it.id)}elseif($it.op -ceq '新增'){$final[$it.id]=$it.type}}
    $backAdd=@{};foreach($it in $back){if($it.op -ceq '新增'){$backAdd[$it.id]=$true}}
    foreach($it in $acc){
        if($it.op -ceq '废止'){continue}
        foreach($f in $RefFields){
            if(!(Applies $f $it.type)){continue}
            $ids=@(SplitIds $it.fields[$f.name])
            if(!$f.ref.multi -and $ids.Count -gt 1){throw "CR 表中 $($it.id)（$($it.key)）的「$($f.name)」只能填一个条目"}
            foreach($x in $ids){
                if($backAdd.ContainsKey($x)){throw "CR 表中 $($it.id)（$($it.key)）的「$($f.name)」引用的 $x 为本轮新增但已退回：请一并退回，或修改引用"}
                if(!$final.ContainsKey($x)){throw "CR 表中 $($it.id)（$($it.key)）的「$($f.name)」引用的 $x 不存在或已废止"}
                if(@(Arr $f.ref.types).Count -and @($f.ref.types) -cnotcontains $final[$x]){throw "CR 表中 $($it.id)（$($it.key)）的「$($f.name)」引用的 $x 类型为「$($final[$x])」，应为 $(@($f.ref.types) -join '／')"}
            }
        }
    }
    $accDel=@{};$touched=@{};foreach($it in $acc){$touched[$it.id]=$true;if($it.op -ceq '废止'){$accDel[$it.id]=$true}}
    if($accDel.Count){foreach($b in $BL.Values){if($b.obsolete -or $touched.ContainsKey($b.id)){continue};foreach($f in $RefFields){if(Applies $f $b.type){foreach($x in @(SplitIds $b.fields[$f.name])){if($accDel.ContainsKey($x)){throw "$($b.id) 的「$($f.name)」引用了本轮废止的 $($x)，而 $($b.id) 的变更或废止未被采纳：请统一评审结论"}}}}}}

    $colF=@{};for($j=0;$j -lt $FN.Count;$j++){$colF[$FN[$j]]=ColumnName (4+$j)};$colUp=ColumnName (4+$FN.Count);$colTr=ColumnName (5+$FN.Count)
    [void][IO.Directory]::CreateDirectory($out)
    $notes=@();$docRows=@();$chDone=@();$exRows=@()
    try{
        foreach($grp in @($acc|Group-Object doc)){
            $d=@($docs.Values|Where-Object {$_.file -ceq $grp.Name})[0]
            $bd=ReadBaseline $d;$rows=$bd.rows
            $setAttrs={param($cells,$av)foreach($n in $bd.attrCols.Keys){$col=$bd.attrCols[$n];if($av.Contains($n)){$cells[$col]=$av[$n]}elseif($cells.Contains($col)){$cells.Remove($col)}}}
            foreach($it in @($grp.Group|Where-Object {$_.op -ceq '变更' -or $_.op -ceq '废止'})){
                $x=@($rows|Where-Object {$_.kind -eq 'item' -and $_.id -ceq $it.id})[0]
                if(!$x){throw "基线 $($d.file) 中找不到 $($it.id)"}
                if($it.op -ceq '变更'){
                    if($it.title){$x.cells['B']=$it.title}
                    foreach($n in $FN){$x.cells[$colF[$n]]=$it.fields[$n]}
                    $x.cells[$colUp]=IdList $it.upstream
                    & $setAttrs $x.cells $it.attrs
                }else{
                    # 废止：主字段加【已废止】前缀，ID 与追溯保留、不再复用
                    if(!$it.fields[$MainField].StartsWith($ObsoleteMark)){throw "合入失败：废止条目 $($it.id) 的「$MainField」应以 $ObsoleteMark 开头"}
                    $x.cells[$colF[$MainField]]=$it.fields[$MainField]
                }
                $x.cells[$colTr]=(@(([string]$x.cells[$colTr]).Trim(),$it.trace)|Where-Object {$_}) -join "`n"
            }
            # 新建章节：标题行插在第一个章节号更大的标题行之前
            $nc=$res.newCh[$d.file]
            foreach($chn in @($grp.Group|Where-Object {$_.op -ceq '新增' -and $_.chapter -and !$bd.chapters.Contains($_.chapter)}|ForEach-Object chapter|Select-Object -Unique|Sort-Object {ChapterKey $_})){
                $pos=$rows.Count;$ck=ChapterKey $chn
                for($i=0;$i -lt $rows.Count;$i++){if($rows[$i].kind -eq 'heading' -and [string]::CompareOrdinal((ChapterKey $rows[$i].chapter),$ck) -gt 0){$pos=$i;break}}
                $rows.Insert($pos,[pscustomobject]@{kind='heading';chapter=$chn;id='';cells=[ordered]@{A=$chn;B=$nc[$chn]}})
                $chDone+=,@($d.file,$chn,$nc[$chn])
            }
            foreach($it in @($grp.Group|Where-Object {$_.op -ceq '新增'}|Sort-Object id)){
                if(@($rows|Where-Object {$_.id -ceq $it.id}).Count){throw "基线 $($d.file) 中已存在 $($it.id)"}
                $req=-1;$head=-1
                for($i=0;$i -lt $rows.Count;$i++){$x=$rows[$i];if($x.kind -eq 'item' -and $x.chapter -ceq $it.chapter){$req=$i}elseif($x.kind -eq 'heading' -and $x.chapter -ceq $it.chapter){$head=$i}}
                $pos=if($req -ge 0){$req+1}elseif($head -ge 0){$head+1}else{$rows.Count}
                $cells=[ordered]@{A=$it.chapter;B=$it.title;C=$it.id}
                foreach($n in $FN){$cells[$colF[$n]]=$it.fields[$n]}
                $cells[$colUp]=IdList $it.upstream;$cells[$colTr]=$it.trace
                & $setAttrs $cells $it.attrs
                $rows.Insert($pos,[pscustomobject]@{kind='item';chapter=$it.chapter;id=$it.id;cells=$cells})
            }
            $dst=Join-Path $out $d.file
            $rn=RewriteSheet $d.path $dst $spec.sheet @($rows|ForEach-Object cells)
            foreach($n in @($rn)){$notes+=[string]$n}
            # 自检：新版基线仍符合标准格式，且包含全部采纳条目
            $chk=ReadBaseline @{path=$dst;file=$d.file;modules=$d.modules}
            foreach($it in $grp.Group){$y=@($chk.items|Where-Object {$_.id -ceq $it.id})[0];if(!$y -or $y.fields[$MainField] -cne $it.fields[$MainField]){throw "合入结果自检失败：$($d.file) 中 $($it.id) 未正确写入"}}
            $docRows+=,@($d.file,@($grp.Group|Where-Object {$_.op -ceq '新增'}).Count,@($grp.Group|Where-Object {$_.op -ceq '变更'}).Count,@($grp.Group|Where-Object {$_.op -ceq '废止'}).Count,@($chk.items).Count)
        }
        $exName=OutName '测试结果' $name
        if($IsTest){
            # 测试执行范围：本 CR 新增、变更的用例，以及追溯本轮需处理的上游条目、仍有效的其他用例（回归）
            $focusIds=@{};foreach($s in @(Arr $snap.up_items)){if($s.focus -and !$s.obsolete){$focusIds[$s.id]=$true}}
            $accMap=@{};foreach($it in $acc){$accMap[$it.id]=$it}
            $rank=@{};$k=0;foreach($b in @($snap.baselines)){$rank[$b.file]=$k++}
            foreach($b in @(Arr $snap.baseline)){
                if($b.obsolete){continue}
                $it=$accMap[$b.id];if($it -and $it.op -ceq '废止'){continue}
                $up=if($it){@($it.upstream)}else{@(Arr $b.upstream)}
                $chg=if($it){'变更'}elseif(@($up|Where-Object {$focusIds.ContainsKey($_)}).Count){'回归'}else{''}
                if($chg){$exRows+=[pscustomobject]@{id=$b.id;title=$(if($it -and $it.title){$it.title}else{[string]$b.title});doc=[string]$b.file;up=(IdList $up);chg=$chg;chapter=[string]$b.chapter}}
            }
            foreach($it in $acc){if($it.op -ceq '新增'){$exRows+=[pscustomobject]@{id=$it.id;title=$it.title;doc=$it.doc;up=(IdList $it.upstream);chg='新增';chapter=$it.chapter}}}
            $exRows=@($exRows|Sort-Object @{e={'{0:D3}' -f [int]$rank[$_.doc]}},@{e={ChapterKey $_.chapter}},id)
            WriteWorkbook (Join-Path $out $exName) @(ExSheet @($exRows|ForEach-Object {,@($_.id,$_.title,$_.doc,$_.up,$_.chg,'','','','','','')}))
            PutText (Join-Path $rd 'meta\execution.json') (JsonText ([ordered]@{rows=@($exRows|ForEach-Object {[ordered]@{id=$_.id;title=$_.title;doc=$_.doc;up=$_.up;chg=$_.chg}})}))
        }
        $md=@("# 合入说明｜$($cfg.case) $name（$StepTitle）",'',
            "- 生成时间：$((Get-Date).ToString('yyyy-MM-dd HH:mm'))",
            "- 依据：$(OutName 'CR' $name)（采纳 $(@($items|Where-Object {$_.concl -ceq '采纳'}).Count) 条，修改后采纳 $(@($items|Where-Object {$_.concl -ceq '修改后采纳'}).Count) 条，退回 $($back.Count) 条）",
            "- $($UpName)基线：$((@($snap.upstream|ForEach-Object file)) -join '、')（已核对与本轮分析时一致）",
            "- 原$($Item)基线：$((@($snap.baselines|ForEach-Object file)) -join '、')（已核对与本轮分析时一致）",'',
            "## 新版$($Item)基线",'','| 文件 | 新增 | 变更 | 废止 | 合入后条目数（含已废止） |','|---|---|---|---|---|')
        foreach($x in $docRows){$md+="| $($x[0]) | $($x[1]) | $($x[2]) | $($x[3]) | $($x[4]) |"}
        if(!$docRows.Count){$md+='| （无可合入条目） | | | | |'}
        if($chDone.Count){$md+=@('','## 新建章节','');foreach($x in $chDone){$md+="- $($x[0])：$($x[1]) $($x[2])"}}
        $md+=@('','## 条目','',"| $IdCol | 操作 | 标题 | $UpCol | 基线文档 | 章节号 | 评审结论 | 评审人 |",'|---|---|---|---|---|---|---|---|')
        foreach($it in @($items|Sort-Object doc,id)){$md+="| $($it.id) | $($it.op) | $(MdCell $it.title) | $(IdList $it.upstream) | $($it.doc) | $($it.chapter) | $($it.concl) | $($it.who) |"}
        $mod=@($items|Where-Object {$_.concl -ceq '修改后采纳'})
        if($mod.Count){
            $md+=@('','## 评审修改','','以下为评审人对 AI 草案的改动（合入时以改动后的内容为准）：','')
            foreach($it in @($mod|Sort-Object doc,id)){
                $md+="- **$($it.id)**（$($it.key)，$($it.who)）：$($it.note)"
                if(!$it.diff.Count){$md+='  - 未改动表中内容（仅在评审意见中说明）'}
                foreach($d in $it.diff){$md+="  - $($d.col)：「$(MdCell $d.from)」→「$(MdCell $d.to)」"}
            }
        }
        if($res.na.Count){$md+=@('','## 不需要本步骤条目的上游条目','',"$($res.na -join '、')（理由见 CR 表「追溯」页）")}
        if($gapNow.Count){$md+=@('','## 追溯缺口','',"以下范围内的$($UpName)在合入后尚无$($Item)追溯：$($gapNow -join '、')。请确认是否不需要本步骤条目，或在后续 CR 中补充。")}
        if($IsTest){$md+=@('','## 测试执行','',"本 CR 需执行的用例 $($exRows.Count) 条（新增 $(@($exRows|Where-Object {$_.chg -ceq '新增'}).Count)、变更 $(@($exRows|Where-Object {$_.chg -ceq '变更'}).Count)、回归 $(@($exRows|Where-Object {$_.chg -ceq '回归'}).Count)），已列入 $exName。执行后在其中填写执行结果，运行 $Tool report -Case $($cfg.case) 生成测试报告。")}
        if($notes.Count){$md+=@('','## 提示','');foreach($n in ($notes|Select-Object -Unique)){$md+="- $n"}}
        $md+=@('','## 下一步','',
            "1. 核对新版$($Item)基线：新增条目已按章节号插入对应章节末尾（新建的章节已按章节号插入标题行），变更条目在原行更新，废止条目的「$MainField」已加 $ObsoleteMark 前缀（ID 保留），「$UpCol」为追溯的$($UpName) ID，「来源追溯」列已追加本 CR 的依据；项目自定义列和其他工作表原样保留。",
            '2. 用新版文件替换项目库中的原文件，并按项目规定登记新的基线版本。之后的 CR 将基于新基线分析。',
            $(if($IsTest){"3. 按 $exName 执行测试并填写结果，运行 $Tool report -Case $($cfg.case) 生成测试报告。"}else{'3. 下游步骤可依据本 CR 的 CR 表做增量分析（同一 CR 编号；在下游步骤的配置中设置 cr_dir 时会自动找到本 CR 表）。'}))
        PutText (Join-Path $out '合入说明.md') (($md -join "`n")+"`n")
    }catch{[IO.Directory]::Delete($out,$true);throw}
    "已生成 $($cfg.case) $name 的合入结果：采纳 $($acc.Count) 条（退回 $($back.Count) 条），新版$($Item)基线 $($docRows.Count) 份。"
    foreach($x in $docRows){"  runs\$($cfg.case)\$name\合入\$($x[0])：新增 $($x[1])、变更 $($x[2])$(if($x[3]){"、废止 $($x[3])"})，合入后共 $($x[4]) 条"}
    if($IsTest){"  runs\$($cfg.case)\$name\合入\$($exName)：本 CR 需执行的用例 $($exRows.Count) 条"}
    foreach($n in ($notes|Select-Object -Unique)){"  提示：$n"}
    "下一步：核对 合入说明.md 与新版基线，然后用新版文件替换项目库中的原文件。$(if($IsTest){"测试执行后填写 $exName，运行 $Tool report -Case $($cfg.case) 生成测试报告。"})"
}

# ---------- 测试报告（测试类步骤）：按填写后的测试结果记录表统计执行情况与上游覆盖 ----------
function ReportRound($rd){
    $name=Split-Path $rd -Leaf;$exName=OutName '测试结果' $name
    $xf=Join-Path $rd "合入\$exName"
    if(!(Test-Path -LiteralPath $xf)){throw "找不到 runs\$($cfg.case)\$name\合入\$($exName)：请先审核 CR 表并运行 $Tool merge -Case $($cfg.case)，再在生成的测试结果记录表中填写执行结果"}
    $exp=@((LoadJson (Join-Path $rd 'meta\execution.json')).rows|Where-Object {$_})
    $snap=LoadJson (Join-Path $rd 'meta\snapshot.json');$reg=LoadJson (Join-Path $rd 'meta\register.json')
    $data=@(RecordRows $xf '测试结果' $exH|Where-Object {@($_.data.Values|Where-Object {$_.Trim()}).Count})
    if($data.Count -ne $exp.Count){throw "测试结果记录表的行数（$($data.Count)）与生成时（$($exp.Count)）不一致：请保留全部原始行，只填写执行结果相关列"}
    $res=@();$i=0
    foreach($r in $data){
        $v=$r.data;$e=$exp[$i];$i++;$at="测试结果记录表第 $($r.row) 行（$($e.id)）"
        foreach($pair in @(@($IdCol,$e.id),@('标题',$e.title),@('基线文档',$e.doc),@($UpCol,$e.up),@('本 CR 变化',$e.chg))){if($v[$pair[0]].Trim() -cne ([string]$pair[1]).Trim()){throw "$($at)：「$($pair[0])」列由工具生成，不可修改"}}
        $rv=$v['执行结果'].Trim()
        if($exValues -cnotcontains $rv){throw "$($at)：「执行结果」须为 $($exValues -join '／')$(if($rv){"（现为「$rv」）"}else{'（未填写；未执行的请选「未执行」）'})"}
        if($rv -ceq '失败' -and !$v['实际结果'].Trim()){throw "$($at)：执行结果为「失败」时须填写「实际结果」"}
        if($rv -cne '未执行' -and !$v['执行人'].Trim()){throw "$($at)：已执行的用例须填写「执行人」"}
        $res+=[pscustomobject]@{id=$e.id;title=$e.title;doc=$e.doc;up=@(SplitIds $e.up);chg=$e.chg;result=$rv;actual=$v['实际结果'].Trim();ver=$v['软件版本'].Trim();date=$v['执行日期'].Trim();who=$v['执行人'].Trim();note=$v['备注'].Trim()}
    }
    $cnt=[ordered]@{};foreach($x in $exValues){$cnt[$x]=@($res|Where-Object {$_.result -ceq $x}).Count}
    $na=@{};foreach($x in @(Arr $reg.not_applicable)){$na[$x]=$true}
    $cov=@(foreach($s in @(Arr $snap.up_items)){
        if(!$s.focus -or $s.obsolete){continue}
        $cs=@($res|Where-Object {$_.up -ccontains $s.id})
        $vd=if(!$cs.Count){if($na.ContainsKey($s.id)){'不适用'}else{'无用例'}}elseif(@($cs|Where-Object {$_.result -ceq '失败'}).Count){'不通过'}elseif(@($cs|Where-Object {$_.result -cne '通过'}).Count){'未完成'}else{'通过'}
        [pscustomobject]@{id=$s.id;title=[string]$s.title;change=$(if($s.change){[string]$s.change.op}else{''});cases=(IdList @($cs|ForEach-Object id));verdict=$vd}
    })
    $cv=[ordered]@{};foreach($x in '通过','不通过','未完成','无用例','不适用'){$cv[$x]=@($cov|Where-Object {$_.verdict -ceq $x}).Count}
    $overall=if($cnt['失败'] -or $cv['不通过']){'不通过'}elseif($cnt['阻塞'] -or $cnt['未执行'] -or $cv['未完成'] -or $cv['无用例']){'未完成'}else{'通过'}
    $bad=@($res|Where-Object {$_.result -ceq '失败' -or $_.result -ceq '阻塞'})
    $vers=@($res|ForEach-Object ver|Where-Object {$_}|Select-Object -Unique)
    $next=switch($overall){'通过'{'测试通过：请测试负责人确认报告后归档。'}'不通过'{'有失败用例：请分析失败原因（软件缺陷提缺陷单，用例问题走新的 CR），修复后重新执行并更新测试结果记录表，再运行 report。'}default{'尚有阻塞、未执行的用例或没有用例覆盖的上游条目：补充执行（或在后续 CR 中补充用例）后更新测试结果记录表，再运行 report。'}}
    $ov=@(
        @('CR 编号',"$($cfg.case)　第 $name 轮的合入结果"),@('步骤',$StepTitle),@('结论',$overall),
        @('执行情况',"共 $($res.Count) 条：通过 $($cnt['通过'])，失败 $($cnt['失败'])，阻塞 $($cnt['阻塞'])，未执行 $($cnt['未执行'])"),
        @('执行范围',"本 CR 新增 $(@($res|Where-Object {$_.chg -ceq '新增'}).Count)、变更 $(@($res|Where-Object {$_.chg -ceq '变更'}).Count)、回归 $(@($res|Where-Object {$_.chg -ceq '回归'}).Count)"),
        @('软件版本',$(if($vers.Count){$vers -join '、'}else{'未填写'})),
        @("$($UpName)覆盖","本 CR 需验证的$($UpName) $($cov.Count) 条：通过 $($cv['通过'])，不通过 $($cv['不通过'])，未完成 $($cv['未完成'])，无用例 $($cv['无用例'])，不适用 $($cv['不适用'])"),
        @('失败与阻塞',$(if($bad.Count){(@($bad|ForEach-Object {"$($_.id) $($_.title)：$($_.result)$(if($_.actual){"，实际结果：$($_.actual)"})"})) -join "`n"}else{'无'})),
        @('下一步',$next)
    )
    $dir=Join-Path $rd '报告';if(Test-Path -LiteralPath $dir){[IO.Directory]::Delete($dir,$true)};[void][IO.Directory]::CreateDirectory($dir)
    $rpName=OutName '测试报告' $name
    WriteWorkbook (Join-Path $dir $rpName) @(
        @{name='概览';headers=@('项目','内容');widths=@(18,110);rows=$ov;keyBold=$true},
        @{name='用例结果';headers=$exH;widths=$exW;rows=@($res|ForEach-Object {,@($_.id,$_.title,$_.doc,(IdList $_.up),$_.chg,$_.result,$_.actual,$_.ver,$_.date,$_.who,$_.note)});highlight=@(@{col=6;values=[ordered]@{'失败'=0;'阻塞'=1}})},
        @{name='上游覆盖';headers=@("$($UpName)ID",'标题','本轮变化','用例','结论');widths=@(24,32,10,44,10);rows=@($cov|ForEach-Object {,@($_.id,$_.title,$_.change,$_.cases,$_.verdict)});highlight=@(@{col=5;values=[ordered]@{'不通过'=0;'无用例'=0;'未完成'=1}})}
    )
    $md=@("# 测试报告｜$($cfg.case) $name（$StepTitle）",'',"- 生成时间：$((Get-Date).ToString('yyyy-MM-dd HH:mm'))","- 依据：合入\$exName","- **结论：$overall**",'',
        '## 执行情况','',"共 $($res.Count) 条：通过 $($cnt['通过'])，失败 $($cnt['失败'])，阻塞 $($cnt['阻塞'])，未执行 $($cnt['未执行'])。软件版本：$(if($vers.Count){$vers -join '、'}else{'未填写'})。",'',
        "## $($UpName)覆盖",'',"| $($UpName)ID | 标题 | 本轮变化 | 用例 | 结论 |",'|---|---|---|---|---|')
    foreach($x in $cov){$md+="| $($x.id) | $(MdCell $x.title) | $($x.change) | $($x.cases) | $($x.verdict) |"}
    if($bad.Count){$md+=@('','## 失败与阻塞','');foreach($x in $bad){$md+="- $($x.id) $($x.title)：$($x.result)$(if($x.actual){"；实际结果：$(MdCell $x.actual)"})$(if($x.note){"；备注：$(MdCell $x.note)"})"}}
    $md+=@('','## 下一步','',$next)
    PutText (Join-Path $dir '测试报告.md') (($md -join "`n")+"`n")
    "已生成 $($cfg.case) $name 的测试报告：结论「$overall」；用例 $($res.Count) 条（通过 $($cnt['通过'])、失败 $($cnt['失败'])、阻塞 $($cnt['阻塞'])、未执行 $($cnt['未执行'])），$($UpName)覆盖 $($cov.Count) 条（通过 $($cv['通过'])）。"
    "  runs\$($cfg.case)\$name\报告\$rpName、测试报告.md"
    "下一步：$next"
}

# ---------- 命令 ----------
if($Action -eq 'status'){
    $list=@(RunDirs)
    if(!$list.Count){"$($cfg.case)：尚无轮次。运行 $Tool run -Case $($cfg.case) 开始第一轮。";return}
    foreach($d in $list){
        if(IsExported $d.FullName){
            $r=LoadJson (Join-Path $d.FullName 'meta\register.json')
            $s="已完成（$($r.mode)）：CR $(@($r.changes).Count) 条，未决 PR $(@($r.questions).Count) 个"
            if(Test-Path -LiteralPath (Join-Path $d.FullName '合入')){$s+='；已生成合入后的新版基线'}
            if(Test-Path -LiteralPath (Join-Path $d.FullName '报告')){$s+='；已生成测试报告'}
        }elseif(Test-Path -LiteralPath (Join-Path $d.FullName 'reply.json')){$s="已保存 reply.json，待导入（运行 $Tool run -Case $($cfg.case)）"}
        else{$s='已生成任务包，待 AI 回复（人工方式：发送 task.md 并保存 reply.json）'}
        "$($cfg.case) $($d.Name)：$s"
    }
    return
}
if($Action -eq 'show'){
    # 以文字形式显示一轮的结果，便于在对话中汇报（如 VS Code 中的 Copilot 智能体）
    $list=@(RunDirs)
    if(!$Run){if(!$list.Count){throw "$($cfg.case) 尚无轮次"};$Run=$list[-1].Name}
    $rd=Join-Path $caseDir $Run
    if(!(Test-Path -LiteralPath $rd)){throw "找不到轮次 $Run"}
    if(!(IsExported $rd)){"$($cfg.case) $Run 尚未完成：$(if(Test-Path -LiteralPath (Join-Path $rd 'reply.json')){'已保存 reply.json，运行 run 导入'}else{'待 AI 回复（task.md 已生成）'})";return}
    $crFile=Join-Path $rd (OutName 'CR' $Run);$prFile=Join-Path $rd (OutName 'PR' $Run)
    "== 概览：$($cfg.case) $Run"
    foreach($r in (ReadSheets $crFile '概览'|Where-Object {$_.row -gt 1})){"$($r.cells['A'])：$($r.cells['B'])"}
    "";"== CR 条目（$crFile）"
    $hdrNames=@(@(ReadSheets $crFile 'CR')[0].cells.Values|ForEach-Object {([string]$_).Trim()})
    if((RoundTool $rd) -cne $ToolVersion){"（该轮由旧版工具 $(RoundTool $rd) 生成，以下只显示其 CR 表中已有的列）"}
    foreach($r in (RecordRows $crFile 'CR' @($crH|Where-Object {$hdrNames -ccontains $_}))){
        $v=$r.data
        "[$($v['操作'])｜置信度 $($v['AI置信度'])] $($v[$IdCol]) $($v['标题'])（$($v['基线文档']) 章节 $($v['章节号'])）"
        if($v['变更前内容']){"    变更前：$(([string]$v['变更前内容']) -replace '\r?\n','；')"}
        foreach($n in $FN){if($v.Contains($n) -and $v[$n]){"    $($n)：$(([string]$v[$n]) -replace '\r?\n','；')"}}
        "    $($UpCol)：$($v[$UpCol])$(if($v["变更前$UpCol"] -and $v["变更前$UpCol"] -cne $v[$UpCol]){"（原 $($v["变更前$UpCol"])）"})"
        if($v['属性']){"    属性：$($v['属性'])"}
        if($v['影响分析']){"    影响：$($v['影响分析'])"}
        if($v['审核关注点']){"    关注点：$($v['审核关注点'])"}
        if($v['评审结论']){"    评审：$($v['评审结论'])（$($v['评审人'])）$($v['评审意见'])"}
    }
    if(Test-Path -LiteralPath $prFile){
        "";"== 未决 PR（$prFile）"
        foreach($r in (RecordRows $prFile 'PR' $prH)){
            $v=$r.data
            "$($v['PR编号'])（$($v['模块'])）：$($v['待澄清问题'])"
            if($v['建议选项（可空）']){"    建议选项：$($v['建议选项（可空）'])"}
            if($v['项目方答复']){"    已答复：$($v['项目方答复'])（$($v['答复人'])）"}
        }
    }
    if(Test-Path -LiteralPath (Join-Path $rd '合入')){"";"== 已合入：$(Join-Path $rd '合入')（见 合入说明.md）"}
    if(Test-Path -LiteralPath (Join-Path $rd '报告')){"== 测试报告：$(Join-Path $rd '报告')（见 测试报告.md）"}
    return
}
if($Action -eq 'merge' -or $Action -eq 'report'){
    if($Action -eq 'report' -and !$IsTest){throw 'report 只用于测试类步骤（SWE.4、SWE.5、SWE.6、SYS.4、SYS.5）'}
    $list=@(RunDirs)
    if(!$Run){if(!$list.Count){throw "$($cfg.case) 尚无轮次"};$Run=$list[-1].Name}
    if($Action -eq 'merge'){MergeRound (Join-Path $caseDir $Run)}else{ReportRound (Join-Path $caseDir $Run)}
    return
}
function InputSummary($p){
    $s=$p.snap;$focusN=@(Arr $s.up_items|Where-Object {$_.focus}).Count
    "$(if($s.mode -ceq '增量'){"增量（CR 表 $(@($s.cr_tables).Count) 份）"}else{'全量核对'})：需处理的$($UpName) $focusN 条（范围内共 $(@($s.up_items).Count) 条）$(if(@($s.ctx_items).Count){"；关联的$($CtxName) $(@($s.ctx_items).Count) 条"})；参考资料 $(@(Arr $s.files|Where-Object {$_.key}).Count) 份共 $(@($s.sources).Count) 段；$($Item)基线 $(@($s.baselines).Count) 份共 $(@($s.baseline).Count) 条$(if($p.previous){"；接续 $($p.previous)"})"
}
if($Action -eq 'pack'){
    $p=PackRound
    "已生成 $($cfg.case) $($p.run) 的任务包：$(InputSummary $p)。"
    foreach($w in @($p.snap.warnings)){if($w){"  提示：$w"}}
    "人工方式：把 runs\$($cfg.case)\$($p.run)\task.md 全文发给 AI，返回内容保存为同目录 reply.json，然后再次运行 $Tool run -Case $($cfg.case)（自动导入）。"
    return
}
if($Action -eq 'run'){
    if($ai.mode -eq 'api'){
        if(!$ai.url){throw 'config\project.json 的 ai.mode 为 api，但 ai.url 未填写'}
        $null=AiKey $ai
    }
    $last=@(RunDirs)|Select-Object -Last 1
    if(!$Run -and $last -and !(IsExported $last.FullName) -and (Test-Path -LiteralPath (Join-Path $last.FullName 'reply.json')) -and (RoundTool $last.FullName) -cne $ToolVersion){
        "$($last.Name) 由旧版工具（$(RoundTool $last.FullName)）生成，回复格式已变化，按新版重新执行本轮。"
    }elseif(!$Run -and $last -and !(IsExported $last.FullName) -and (Test-Path -LiteralPath (Join-Path $last.FullName 'reply.json'))){
        "检测到 $($last.Name) 已保存 AI 回复（reply.json），直接导入："
        ExportRound $last.FullName
        return
    }
    $p=PackRound
    "已读取 $($cfg.case) $($p.run) 的输入：$(InputSummary $p)。"
    foreach($w in @($p.snap.warnings)){if($w){"  提示：$w"}}
    if($ai.mode -ne 'api'){
        '未配置 AI 接口（config\project.json 的 ai.mode 为 manual），转为人工方式：'
        "  把 runs\$($cfg.case)\$($p.run)\task.md 全文发给 AI，返回内容保存为同目录 reply.json，然后再次运行 $Tool run -Case $($cfg.case)（自动导入）。"
        return
    }
    $groups=@($docs.Values|ForEach-Object {@{file=$_.file;modules=@($_.modules)}})
    $split=($ai.split -eq 'always') -or ($ai.split -eq 'auto' -and $p.task.Length -gt $ai.split_threshold_chars)
    if($groups.Count -lt 2){$split=$false}
    $reply=$null;$models=@();$repairs=0
    if(!$split){
        '正在调用 AI 分析…'
        $r=Converse $p $p.task $p.snap $null 'main' $p.token
        if($r.truncated){
            if($ai.split -eq 'never' -or $groups.Count -lt 2){throw 'AI 输出被截断：输入过长。请改用输出上限更大的模型，或用 upstream.prefixes 缩小本步骤的上游范围。'}
            'AI 输出被截断，改为按基线文档分组处理…';$split=$true
        }else{$reply=$r.reply;$models+=$r.model;$repairs+=$r.repairs}
    }
    if($split){
        $results=@();$i=0
        foreach($g in $groups){
            $i++;"正在调用 AI 分析第 $i／$($groups.Count) 组：$($g.modules -join '、')…"
            $sub=SubSnapshot $p $g ($i -eq 1)
            $text=TaskText $p $sub.snap $sub.token (ScopeNote $g ($i -eq 1) $p.snap)
            [void][IO.Directory]::CreateDirectory((Join-Path $p.rd 'ai'));PutText (Join-Path $p.rd "ai\part$i-task.md") $text
            $r=Converse $p $text $sub.snap @($g.modules) "part$i" $sub.token
            if($r.truncated){throw "第 $i 组的 AI 输出仍被截断：请用 upstream.prefixes 缩小范围，或把上游变化拆成多个 CR 分别处理。"}
            $results+=@{reply=$r.reply;group=$g};$models+=$r.model;$repairs+=$r.repairs
        }
        $reply=MergeReplies $p $results
    }
    try{$res=BuildOutputs $p.snap $reply $null}catch{
        PutText (Join-Path $p.rd 'ai\merged.json') (JsonText $reply)
        throw "合并后的结果未通过校验：$($_.Exception.Message)`n合并结果见 runs\$($cfg.case)\$($p.run)\ai\merged.json：可人工修正后另存为同轮目录下的 reply.json 再运行 $Tool export -Case $($cfg.case)；或直接再次运行 run 重新执行。"
    }
    PutText (Join-Path $p.rd 'reply.json') (JsonText $reply)
    $model=(@($models|Where-Object {$_}|Select-Object -Unique) -join '、');if(!$model){$model=$ai.model}
    $how="AI 接口自动生成（模型 $model$(if($split){"，按 $($groups.Count) 组基线文档分组"})$(if($repairs){"，自动修正 $repairs 次"})）"
    WriteOutputs $p.rd $p.snap $reply $res $how
    return
}

# export：人工方式导入 AI 回复
$list=@(RunDirs)
if(!$Run){if(!$list.Count){throw "尚无可导出的轮次，请先运行 $Tool run -Case $($cfg.case)"};$Run=$list[-1].Name}
ExportRound (Join-Path $caseDir $Run)
