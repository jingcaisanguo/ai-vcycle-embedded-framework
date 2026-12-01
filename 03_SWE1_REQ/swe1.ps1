[CmdletBinding()]
param(
    [Parameter(Mandatory,Position=0)][ValidateSet('run','pack','export','merge','show','status')][string]$Action,
    [ValidatePattern('^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$')][string]$Case,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Run,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Previous
)
$ErrorActionPreference='Stop'
if($PSVersionTable.PSEdition -eq 'Core'){
    # 本工具基于 Windows PowerShell 5.1 开发和验证；在 PowerShell 7 中调用时转交 Windows PowerShell 执行，保证结果一致
    $wps=Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if(!(Test-Path -LiteralPath $wps)){throw '本工具需要 Windows PowerShell 5.1（powershell.exe）'}
    $relay=@('-NoProfile','-ExecutionPolicy','Bypass','-File',$PSCommandPath,$Action)
    foreach($k in 'Case','Run','Previous'){if($PSBoundParameters.ContainsKey($k)){$relay+=@("-$k",[string]$PSBoundParameters[$k])}}
    & $wps @relay
    exit $LASTEXITCODE
}
$root=$PSScriptRoot
$ToolVersion='SWE1-v1'
$common=Join-Path (Split-Path $root -Parent) 'common'
if(!(Test-Path -LiteralPath (Join-Path $common 'OfficeXml.ps1'))){throw "找不到共用工具目录 $common。复制本步骤目录时，请连同仓库根目录下的 common 目录一起复制（与步骤目录同级）。"}
. (Join-Path $common 'OfficeXml.ps1')
. (Join-Path $common 'Inputs.ps1')
. (Join-Path $common 'AiClient.ps1')
$crH=@('CR编号','轮次','条目键','操作','AI置信度','模块','基线文档','章节号','软件需求ID','需求标题','变更前内容','新增或变更后内容','变更前验收准则','验收准则','变更前上游需求','上游系统需求','需求属性','变更理由','影响分析','审核关注点','依据来源','评审结论','评审意见','评审人')
$crW=@(16,8,22,8,10,10,22,9,22,22,46,52,36,40,22,22,24,36,30,30,44,14,30,12)
$prH=@('CR编号','轮次','PR编号','模块','待澄清问题','影响范围','依据来源','建议选项（可空）','项目方答复','答复人','修订输入位置（可空）')
$prW=@(16,8,22,10,50,40,44,40,48,16,30)
# 评审人可编辑的列（工作表其余单元格锁定；保护不设密码，仅防误改）
$crEdit=@('章节号','需求标题','新增或变更后内容','验收准则','上游系统需求','需求属性','变更理由','影响分析','审核关注点','评审结论','评审意见','评审人')
$prEdit=@('项目方答复','答复人','修订输入位置（可空）')
# 合入时与 AI 草案比对、评审人改动后须选「修改后采纳」的列
$crReviewEdit=@('章节号','需求标题','新增或变更后内容','验收准则','上游系统需求','需求属性')
# 废止的需求：需求内容加此前缀，ID 保留、不再复用（与 SYS.2 相同）
$ObsoleteMark='【已废止】'
# 需求写法自动检查：占位词直接退回 AI 修正；模糊用语、「应」的用法写入审核关注点
$PlaceholderPattern='待定|待确认|TBD|TBC|XXX'
$VaguePattern='尽量|尽可能|适当|合理|大约|约\s*\d|左右|等等|及时|快速|友好'
function LintText($t){
    $out=@()
    $v=@([regex]::Matches($t,$VaguePattern)|ForEach-Object Value|Select-Object -Unique)
    if($v.Count){$out+="含模糊用语「$($v -join '」「')」，请确认可验证"}
    # 「应」：排除响应、对应、相应、感应、应用等词中的「应」
    $n=[regex]::Matches($t,'(?<![响对适反供相呼感效顺答])应(?![用答急对变])').Count+[regex]::Matches($t,'(?i)\bshall\b').Count
    if(!$n){$out+='未使用「应」表述要求'}elseif($n -gt 2){$out+="含 $n 处「应」，可考虑拆分"}
    $out
}
function CI($name){$i=[array]::IndexOf($crH,$name);if($i -lt 0){throw "CR 表没有「$name」列"};$i}
function ColNums($headers,$names){@(foreach($n in $names){$i=[array]::IndexOf($headers,$n);if($i -lt 0){throw "表头没有「$n」列"};$i+1})}
$confLevels=@('高','中','低')
# 固化的格式：软件需求基线（工作表名与 A–G 列）、上游的系统需求基线（SYS.2 标准格式 A–F 列）、评审结论取值、追溯页
$BaseSheet='软件需求'
$BH=[ordered]@{chapter='章节号';title='标题';id='需求ID';text='需求内容';criterion='验收准则';upstream='上游需求';trace='来源追溯'}
$UpSheet='系统需求'
$UH=@('章节号','标题','需求ID','需求内容','验收准则','来源追溯')
$reviewValues=@('采纳','修改后采纳','退回')
$trH=@('来源编号','类型','文件','位置','原文','本轮变化','处理结果','对应条目','说明')
$trW=@(22,10,26,18,60,10,14,30,44)
# SYS.2 的 CR 表（CR_<CR编号>_rNN.xlsx）：按列名识别，作为增量分析的变更范围
$Sys2CrCols=@('系统需求ID','操作','新增或变更后内容','评审结论')
function CrSheet($rows){@{name='CR';headers=$crH;widths=$crW;rows=$rows;highlight=@(@{col=(CI 'AI置信度')+1;values=[ordered]@{'低'=0;'中'=1}});dropdown=@(@{col=(CI '评审结论')+1;list=$reviewValues});editable=(ColNums $crH $crEdit);protect=$true}}
function PrSheet($rows){@{name='PR';headers=$prH;widths=$prW;rows=$rows;editable=(ColNums $prH $prEdit);protect=$true}}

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
function Arr($x){$x|Where-Object {$null -ne $_}}
# 上游需求ID 列表：单元格中用「、」、逗号、分号或换行分隔
function SplitIds($s){([string]$s) -split '[、,，;；\s]+'|ForEach-Object {$_.Trim()}|Where-Object {$_}}
function IdList($ids){(@($ids)|Where-Object {$_}) -join '、'}
function IdKey($ids){[string[]]$a=@(@($ids)|Where-Object {$_}|Select-Object -Unique);[Array]::Sort($a,[StringComparer]::Ordinal);$a -join '、'}
# 发给 AI 的输入数据：只保留分析需要的字段（不含文件指纹、行号、本地路径、其他 CR 的预留 ID）
function AiView($s){
    $v=[ordered]@{}
    $v.project=[ordered]@{project=$s.project.project;variant=$s.project.variant;baseline_version=$s.project.baseline_version;software=$s.project.software
        modules=@(Arr $s.project.modules|ForEach-Object {[ordered]@{name=$_.name;prefix=$_.prefix;description=[string]$_.description;baseline_file=[IO.Path]::GetFileName([string]$_.baseline_file)}})}
    $at=@(Arr $s.project.attributes);if($at.Count){$v.project.attributes=@($at|ForEach-Object {[ordered]@{name=$_.name;values=@(Arr $_.values);required=[bool]$_.required;description=[string]$_.description}})}
    $v.run=$s.run;$v.previous=$s.previous;$v.mode=$s.mode
    $v.system_requirements=@(Arr $s.system|ForEach-Object {
        $o=[ordered]@{id=$_.id;file=$_.file;chapter=$_.chapter;title=$_.title;text=$_.text;criterion=$_.criterion}
        if($_.obsolete){$o.obsolete=$true}
        if($_.focus){$o.focus=$true}
        if($_.change){$c=[ordered]@{op=$_.change.op};if($_.change.before){$c.before=$_.change.before};if($_.change.before_criterion){$c.before_criterion=$_.change.before_criterion};$o.change=$c}
        $o
    })
    $v.baselines=@(Arr $s.baselines|ForEach-Object {[ordered]@{file=$_.file;modules=@(Arr $_.modules);chapters=@(Arr $_.chapters)}})
    $v.baseline=@(Arr $s.baseline|ForEach-Object {
        $o=[ordered]@{id=$_.id;module=$_.module;file=$_.file;chapter=$_.chapter;title=$_.title;text=$_.text;criterion=$_.criterion;upstream=@(Arr $_.upstream)}
        if($_.attributes -and @($_.attributes.PSObject.Properties).Count){$o.attributes=$_.attributes}
        if($_.obsolete){$o.obsolete=$true};$o
    })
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

# ---------- 配置 ----------
$cfgPath=Join-Path $root 'config\project.json'
if(!(Test-Path -LiteralPath $cfgPath)){throw '缺少 config\project.json'}
$cfg=LoadJson $cfgPath
if($Case){$cfg|Add-Member -NotePropertyName case -NotePropertyValue $Case -Force}
Need $cfg @('project','variant','baseline_version','software') 'config\project.json'
function FullPath($p,$base){if([IO.Path]::IsPathRooted($p)){[IO.Path]::GetFullPath($p)}else{[IO.Path]::GetFullPath((Join-Path $base $p))}}
# 上游：SYS.2 输出的系统需求基线（需求库中的固定位置，只读）
$upCfg=$cfg.upstream
if(!$upCfg -or $upCfg.dir -isnot [string] -or [string]::IsNullOrWhiteSpace($upCfg.dir)){throw 'config\project.json 的 upstream.dir 未填写：请填系统需求基线（SYS.2 合入后的新版基线）所在目录，可写绝对路径或相对 03_SWE1_REQ 的路径'}
$upDir=FullPath $upCfg.dir.Trim() $root
$upDocs=[ordered]@{}
foreach($f in @(Arr $upCfg.files)){
    $f=([string]$f).Trim();if(!$f){continue}
    if($f -notlike '*.xlsx'){throw "config\project.json 的 upstream.files 须为 .xlsx 文件：$f"}
    $path=FullPath $f $upDir;$name=[IO.Path]::GetFileName($path)
    if($upDocs.Contains($name)){throw "upstream.files 中的文件重名：$name"}
    $upDocs[$name]=$path
}
if(!$upDocs.Count){throw 'config\project.json 的 upstream.files 未填写：请列出与本软件相关的系统需求基线文档（.xlsx）'}
$upPrefixes=@(Arr $upCfg.prefixes|ForEach-Object {([string]$_).Trim()}|Where-Object {$_})
# upstream.cr_dir：SYS.2 的 runs 目录；input\<CR>\ 中没有 SYS.2 CR 表时，自动使用本 CR 在 SYS.2 最后一轮（已合入）的 CR 表
$upCrDir=if($upCfg.cr_dir -is [string] -and $upCfg.cr_dir.Trim()){FullPath $upCfg.cr_dir.Trim() $root}else{''}
function InUpScope($id){!$upPrefixes.Count -or [bool]@($upPrefixes|Where-Object {$id.StartsWith($_,[StringComparison]::Ordinal)}).Count}
# 本软件的软件需求基线
if($cfg.baseline_dir -isnot [string] -or [string]::IsNullOrWhiteSpace($cfg.baseline_dir)){throw 'config\project.json 的 baseline_dir 未填写：请填软件需求基线文档所在目录（项目需求库中的固定位置，可写绝对路径或相对 03_SWE1_REQ 的路径）'}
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
    # 多个模块可共用一份软件需求基线文档
    $path=FullPath $m.baseline_file.Trim() $baseDir;$dk=$path.ToLowerInvariant()
    if(!$docs.Contains($dk)){$docs[$dk]=[ordered]@{file=[IO.Path]::GetFileName($path);path=$path;modules=@()}}
    $docs[$dk].modules+=$m.name;$docOf[$m.name]=$docs[$dk].file
}
if(!$modules.Count){throw 'config\project.json 至少要配置一个软件需求模块'}
$docNames=@($docs.Values|ForEach-Object file);if(@($docNames|Select-Object -Unique).Count -ne $docNames.Count){throw '不同模块的软件需求基线文档不能同名但位于不同目录，请区分文件名'}
# 需求属性（可选）：软件需求基线 H 列之后、表头为属性名的列；取值固定为枚举，AI 给出、工具校验、合入时写入
$attrs=[ordered]@{}
foreach($a in @(Arr $cfg.attributes)){
    Need $a @('name') 'config\project.json 的 attributes'
    if($attrs.Contains($a.name)){throw "需求属性重复：$($a.name)"}
    if(@($BH.Values) -contains $a.name){throw "需求属性「$($a.name)」与基线标准列同名"}
    $vals=@(Arr $a.values|ForEach-Object {([string]$_).Trim()})
    if(!$vals.Count -or @($vals|Where-Object {!$_}).Count -or @($vals|Where-Object {$_ -match '[；;：:]'}).Count){throw "需求属性「$($a.name)」须配置取值列表 values（非空，且不含分号、冒号）"}
    if($null -ne $a.required -and $a.required -isnot [bool]){throw "需求属性「$($a.name)」的 required 须为 true 或 false"}
    $attrs[$a.name]=[ordered]@{name=$a.name;values=$vals;required=[bool]$a.required;description=[string]$a.description}
}
function AttrText($av){(@(foreach($k in $attrs.Keys){if($av -and $av.Contains($k) -and $av[$k]){"$k：$($av[$k])"}})) -join '；'}
$ai=AiSettings $cfg

if(!$cfg.case){
    if($Action -eq 'status'){
        $dirs=@(if(Test-Path -LiteralPath (Join-Path $root 'runs')){Get-ChildItem -LiteralPath (Join-Path $root 'runs') -Directory|Where-Object {$_.Name -cmatch '^CR-'}})
        if(!$dirs.Count){'尚无任何 CR。运行 .\swe1.ps1 run -Case CR-编号 开始。';return}
        foreach($d in $dirs){"$($d.Name)：$(@(Get-ChildItem -LiteralPath $d.FullName -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}).Count) 轮（查看详情：.\swe1.ps1 status -Case $($d.Name)）"};return
    }
    throw '请指定 CR 编号：.\swe1.ps1 run -Case CR-012（一般与 SYS.2 的 CR 编号相同；也可在 config\project.json 填写 case 作为默认值）'
}
if($cfg.case -cnotmatch '^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$'){throw 'CR 编号应为 CR- 开头的英文数字编号，如 CR-012'}

$caseDir=Join-Path $root "runs\$($cfg.case)"
function RunDirs{
    if(!(Test-Path -LiteralPath $caseDir)){return}
    Get-ChildItem -LiteralPath $caseDir -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}|Sort-Object {[int]$_.Name.Substring(1)}
}
function IsExported($dir){Test-Path -LiteralPath (Join-Path $dir 'meta\register.json')}
# 轮次由哪个版本的工具生成（CR 表格式、回复字段随版本变化，旧版轮次不能直接导入或合入）
function RoundTool($dir){$f=Join-Path $dir 'meta\snapshot.json';if(!(Test-Path -LiteralPath $f)){return ''};[string](LoadJson $f).tool}
function OutName($kind,$run){"${kind}_$($cfg.case)_$run.xlsx"}

# ---------- 读取上游的系统需求基线（SYS.2 标准格式），只取本软件范围（upstream.prefixes）内的需求 ----------
function ReadUpstream{
    $items=New-Object 'System.Collections.Generic.List[object]';$list=@();$seen=@{}
    foreach($name in $upDocs.Keys){
        $path=$upDocs[$name]
        if(!(Test-Path -LiteralPath $path -PathType Leaf)){throw "找不到系统需求基线：$path`n请检查 config\project.json 的 upstream.dir 与 upstream.files（应指向 SYS.2 合入后、需求库中的系统需求基线）。"}
        $rows=@(ReadSheets $path $UpSheet)
        $hdr=@($rows|Where-Object {$_.row -eq 1})[0]
        for($i=0;$i -lt $UH.Count;$i++){
            $col=ColumnName ($i+1);$got=if($hdr){([string]$hdr.cells[$col]).Trim()}else{''}
            if($got -cne $UH[$i]){throw "系统需求基线 $name 不是 SYS.2 标准格式：工作表「$UpSheet」第 1 行 A–F 列应依次为 $($UH -join '、')，$($col)1 现为「$got」"}
        }
        $n=0
        foreach($r in $rows){
            if($r.row -le 1){continue}
            $v=@(for($i=1;$i -le 5;$i++){([string]$r.cells[(ColumnName $i)]).Trim()})
            if(!$v[2] -and !$v[3]){continue}
            if(!$v[2] -or !$v[3]){Warn "系统需求基线 $name 第 $($r.row) 行：需求ID 与需求内容只填了一项，已跳过";continue}
            if(!(InUpScope $v[2])){continue}
            if($seen.ContainsKey($v[2])){throw "系统需求ID 重复：$($v[2])（$name 第 $($r.row) 行；另见 $($seen[$v[2]])）"}
            $seen[$v[2]]="$name 第 $($r.row) 行";$n++
            $it=[ordered]@{id=$v[2];file=$name;chapter=$v[0];title=$v[1];text=$v[3];criterion=$v[4]}
            if($v[3].StartsWith($ObsoleteMark)){$it.obsolete=$true}
            $items.Add($it)
        }
        $list+=[ordered]@{file=$name;sha256=(FileHash $path);count=$n}
    }
    @{items=$items;docs=$list}
}

# ---------- 读取一份标准格式的软件需求基线文档并检查结构 ----------
# 返回 rows（全部行，含项目自定义列，供合入时原样保留）、items（需求条目）、chapters（章节目录）
function ReadBaseline($d){
    $all=@(ReadSheets $d.path $BaseSheet)
    $hdr=@($all|Where-Object {$_.row -eq 1})[0]
    $names=@($BH.Values)
    for($i=0;$i -lt $names.Count;$i++){
        $col=ColumnName ($i+1);$got=if($hdr){([string]$hdr.cells[$col]).Trim()}else{''}
        if($got -cne $names[$i]){throw "软件需求基线 $($d.file) 不是标准格式：工作表「$BaseSheet」第 1 行 A–G 列应依次为 $($names -join '、')，$($col)1 现为「$got」。请按 templates\软件需求基线_模板.xlsx 调整（需求属性列和项目自定义列放在 H 列及之后）。"}
    }
    # 需求属性列：按表头名称在 H 列之后查找
    $attrCols=[ordered]@{}
    if($attrs.Count){
        foreach($c in $hdr.cells.Keys){$h=([string]$hdr.cells[$c]).Trim();if($attrs.Contains($h) -and (ColumnIndex $c) -gt $names.Count){if($attrCols.Contains($h)){throw "软件需求基线 $($d.file) 的需求属性列「$h」重复"};$attrCols[$h]=$c}}
        $miss=@($attrs.Keys|Where-Object {!$attrCols.Contains($_)})
        if($miss.Count){throw "软件需求基线 $($d.file) 缺少需求属性列：$($miss -join '、')。请在 H 列之后增加这些列，第 1 行写属性名（见 config\project.json 的 attributes）"}
    }
    $rows=New-Object 'System.Collections.Generic.List[object]';$items=@();$chapters=[ordered]@{};$cur=''
    foreach($r in $all){
        if($r.row -le 1){continue}
        $v=@{};$k=0;foreach($f in $BH.Keys){$k++;$v[$f]=([string]$r.cells[(ColumnName $k)]).Trim()}
        $at="软件需求基线 $($d.file) 第 $($r.row) 行"
        $kind='other';$mod=''
        if(!$v.id -and !$v.text){
            if($v.chapter -or $v.title){
                if(!$v.chapter){throw "$($at)：需求ID、需求内容为空的行是章节标题行，须填写章节号"}
                if($v.chapter -notmatch '^[0-9]+(\.[0-9]+)*$'){throw "$($at)：章节号「$($v.chapter)」格式不对，应为用点分隔的数字，如 1、1.2、1.2.3"}
                if(!$v.title){throw "$($at)：章节标题行须填写标题"}
                if($chapters.Contains($v.chapter)){throw "$($at)：章节号 $($v.chapter) 重复"}
                if($v.chapter.Contains('.')){$par=$v.chapter.Substring(0,$v.chapter.LastIndexOf('.'));if(!$chapters.Contains($par)){throw "$($at)：章节 $($v.chapter) 的上级章节 $par 不存在，或位于其后"}}
                $chapters[$v.chapter]=$v.title;$cur=$v.chapter;$kind='heading'
            }
        }else{
            if(!$v.id -or !$v.text){throw "$($at)：需求ID 与需求内容须同时填写（章节标题行两者都留空）"}
            if($v.chapter -cne $cur){
                if($cur){throw "$($at)：需求行的章节号（$($v.chapter)）须与其上方最近的章节标题行（$cur）一致"}
                throw "$($at)：需求行上方没有章节标题行，章节号应留空；或先补充章节标题行"
            }
            foreach($mn in $d.modules){if($v.id -cmatch ('^'+[regex]::Escape($modules[$mn].prefix)+'[0-9]+$')){$mod=$mn}}
            if(!$mod){throw "$($at)：需求ID「$($v.id)」应为本文档所属模块的前缀加数字（$((@($d.modules|ForEach-Object {"$_ $($modules[$_].prefix)<数字>"})) -join '；')）"}
            $kind='req'
            $it=[ordered]@{id=$v.id;module=$mod;file=$d.file;chapter=$v.chapter;title=$v.title;text=$v.text;criterion=$v.criterion;upstream=@(SplitIds $v.upstream);row=$r.row}
            if($attrs.Count){
                $av=[ordered]@{}
                foreach($n in $attrCols.Keys){$x=([string]$r.cells[$attrCols[$n]]).Trim();if($x){if($attrs[$n].values -cnotcontains $x){throw "$($at)：需求属性「$n」的值「$x」不在配置的取值（$($attrs[$n].values -join '／')）中。请修正基线，或在 config\project.json 的 attributes 中补充该取值"};$av[$n]=$x}}
                $it.attributes=$av
            }
            if($v.text.StartsWith($ObsoleteMark)){$it.obsolete=$true}
            $items+=$it
        }
        $cells=[ordered]@{};foreach($c in $r.cells.Keys){$cells[$c]=[string]$r.cells[$c]}
        $rows.Add([pscustomobject]@{kind=$kind;chapter=$v.chapter;id=$v.id;cells=$cells})
    }
    @{rows=$rows;items=$items;chapters=$chapters;attrCols=$attrCols}
}

# SYS.2 的 CR 表：返回各行（系统需求ID、操作、评审结论、变更前内容等）；不是 CR 表时返回 $null
function ReadSys2Cr($path){
    if(@('.xlsx','.xlsm') -notcontains [IO.Path]::GetExtension($path).ToLowerInvariant()){return $null}
    try{$rows=@(ReadSheets $path|Where-Object {$_.sheet -ceq 'CR'})}catch{return $null}
    if(!$rows.Count){return $null}
    $map=@{};foreach($c in $rows[0].cells.Keys){$map[([string]$rows[0].cells[$c]).Trim()]=$c}
    foreach($n in $Sys2CrCols){if(!$map.ContainsKey($n)){return $null}}
    $out=New-Object 'System.Collections.Generic.List[object]'
    foreach($r in @($rows|Select-Object -Skip 1)){
        $g=@{};foreach($n in '系统需求ID','操作','评审结论','变更前内容','变更前验收准则','新增或变更后内容'){$g[$n]=if($map.ContainsKey($n)){([string]$r.cells[$map[$n]]).Trim()}else{''}}
        if(!$g['系统需求ID']){continue}
        $out.Add([pscustomobject]@{row=$r.row;id=$g['系统需求ID'];op=$g['操作'];concl=$g['评审结论'];before=$g['变更前内容'];before_criterion=$g['变更前验收准则'];after=$g['新增或变更后内容']})
    }
    ,$out
}

# ---------- 一轮的准备：读取系统需求基线、软件需求基线、SYS.2 CR 表与参考资料，生成快照与任务包 ----------
function PackRound{
    $list=@(RunDirs)
    $runName=$Run;$prevName=$Previous
    if($list.Count -and !(IsExported $list[-1].FullName) -and !$runName){
        if($Action -ne 'run'){throw "上一轮 $($list[-1].Name) 尚未完成。人工方式请保存其 reply.json 后运行 .\swe1.ps1 export -Case $($cfg.case)；也可直接运行 .\swe1.ps1 run -Case $($cfg.case) 重新执行该轮。"}
        # 未完成的轮次（如接口中断）移到 _未完成 目录留档，然后重新执行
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

    # 上游：系统需求基线
    $up=ReadUpstream;$sysMap=@{};foreach($s in $up.items){$sysMap[$s.id]=$s}
    if(!$up.items.Count){throw "系统需求基线中没有属于本软件范围的需求（upstream.prefixes：$(if($upPrefixes.Count){$upPrefixes -join '、'}else{'全部'})）"}
    $upSig=(@($up.docs|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")

    # 本软件的软件需求基线：按模块分开的标准格式文档，只读读取
    $baseline=@();$seen=@{};$docList=@()
    foreach($d in $docs.Values){
        if(!(Test-Path -LiteralPath $d.path -PathType Leaf)){throw "找不到模块「$($d.modules -join '、')」的软件需求基线：$($d.path)`n请检查 config\project.json 的 baseline_dir 与 baseline_file；新模块暂无基线时，可把 templates\软件需求基线_模板.xlsx 复制到该位置并改名。"}
        $bd=ReadBaseline $d
        foreach($it in $bd.items){
            if($seen.ContainsKey($it.id)){throw "软件需求ID 重复：$($it.id)（$($it.file) 第 $($it.row) 行；另见 $($seen[$it.id])）"}
            $seen[$it.id]="$($it.file) 第 $($it.row) 行";$baseline+=$it
        }
        $docList+=[ordered]@{file=$d.file;modules=@($d.modules);sha256=(FileHash $d.path);chapters=@(foreach($k in $bd.chapters.Keys){[ordered]@{chapter=$k;title=$bd.chapters[$k]}})}
    }
    foreach($b in $baseline){
        if($b.obsolete){continue}
        if(!@($b.upstream).Count){Warn "软件需求 $($b.id)（$($b.file) 第 $($b.row) 行）未填写上游需求"}
        foreach($u in @($b.upstream)){if(!$sysMap.ContainsKey($u)){Warn "软件需求 $($b.id) 的上游需求 $u 不在系统需求基线（本软件范围）中"}}
    }
    $baseSig=(@($docList|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")

    # 本 CR 的输入（可选）：SYS.2 的 CR 表决定增量范围；其他文件作为参考资料（如接口信号清单、架构说明）
    $inDir=Join-Path $root "input\$($cfg.case)"
    $sources=@();$files=@();$crTables=@();$changed=[ordered]@{};$n=0;$inputs=@(CustomerFiles $inDir)
    # SYS.2 的 CR 表：记录其中本软件范围内的系统需求变化（退回的跳过）；CR 中的需求须已合入需求库（以点调用，在本函数作用域内累加）
    $useCr={param($crX,$relX,$pathX,$kindX)
        $files+=[ordered]@{key='';name=$relX;sha256=(FileHash $pathX);kind=$kindX}
        $cnt=0
        foreach($x in $crX){
            if($x.concl -ceq '退回'){continue}
            if(!$x.concl){Warn "$relX 第 $($x.row) 行（$($x.id)）尚未填写评审结论，仍按变化处理"}
            $op=if(@('新增','变更','废止') -ccontains $x.op){$x.op}else{''}
            if(!$op){Warn "$relX 第 $($x.row) 行的操作「$($x.op)」无法识别，已跳过";continue}
            if(!(InUpScope $x.id)){continue}
            if(!$sysMap.ContainsKey($x.id)){throw "系统需求基线中找不到 $($x.id)（$relX 第 $($x.row) 行）：该 SYS.2 CR 可能尚未合入需求库。请先用 SYS.2 合入后的新版系统需求基线替换需求库中的文件，再运行。"}
            $s=$sysMap[$x.id]
            if($op -ceq '废止' -and !$s.obsolete){throw "系统需求 $($x.id) 在 $relX 中为废止，但系统需求基线中尚未废止：该 SYS.2 CR 可能尚未合入需求库"}
            if($op -cne '废止' -and $s.obsolete){Warn "系统需求 $($x.id) 在 $relX 中为$op，但系统需求基线中已废止，按已废止处理"}
            elseif($op -cne '废止' -and $x.after -and $x.after -cne $s.text){Warn "系统需求 $($x.id) 的内容与 $relX 中的不一致（可能合入时有修改或之后又有变更），以系统需求基线为准"}
            $changed[$x.id]=[ordered]@{op=$op;before=$x.before;before_criterion=$x.before_criterion;source=$relX}
            $cnt++
        }
        $crTables+=[ordered]@{name=$relX;changes=$cnt}
    }
    foreach($f in $inputs){
        $crRows=ReadSys2Cr $f.file.FullName
        if($null -ne $crRows){. $useCr $crRows $f.rel $f.file.FullName 'SYS.2 CR 表';continue}
        $n++;$key='D{0:d2}' -f $n
        $part=@(ReadCustomerFile $f.file.FullName $key $f.rel)
        $files+=[ordered]@{key=$key;name=$f.rel;sha256=(FileHash $f.file.FullName)}
        if(!$part.Count){Warn "$($f.rel)：没有可读取的文字，已跳过"}
        $sources+=$part
    }
    # input\<CR>\ 中没有 SYS.2 CR 表时，按 upstream.cr_dir 在 SYS.2 的运行记录中查找本 CR 最后一轮的 CR 表（须已合入），免去手工复制
    $autoCr=$null
    if(!$crTables.Count -and $upCrDir){
        $cd=Join-Path $upCrDir $cfg.case
        $rounds=@(if(Test-Path -LiteralPath $cd -PathType Container){Get-ChildItem -LiteralPath $cd -Directory|Where-Object {$_.Name -cmatch '^r[0-9]{2,4}$'}|Sort-Object {[int]$_.Name.Substring(1)}})
        if($rounds.Count){
            $lastUp=$rounds[-1];$autoCr=Join-Path $lastUp.FullName "CR_$($cfg.case)_$($lastUp.Name).xlsx"
            if(!(Test-Path -LiteralPath (Join-Path $lastUp.FullName '合入') -PathType Container)){throw "SYS.2 的 $($cfg.case) 尚未合入（$cd\$($lastUp.Name) 下没有「合入」目录）。请先在 SYS.2 完成审核与合入，并用新版系统需求基线替换需求库中的文件后再运行；如确需全量核对，请清空 config\project.json 的 upstream.cr_dir。"}
            $crRows=if(Test-Path -LiteralPath $autoCr -PathType Leaf){ReadSys2Cr $autoCr}else{$null}
            if($null -eq $crRows){throw "找不到 SYS.2 的 CR 表，或其格式不符：$autoCr"}
            . $useCr $crRows "SYS.2：runs\$($cfg.case)\$($lastUp.Name)\$([IO.Path]::GetFileName($autoCr))" $autoCr 'SYS.2 CR 表（自动查找）'
        }
    }
    # 分析范围：有 SYS.2 CR 表时只分析其中变化的系统需求（增量）；否则核对范围内全部系统需求（全量）
    $mode=if($crTables.Count){'增量'}else{'全量'}
    if($mode -ceq '增量' -and !$changed.Count){throw "$((@($crTables|ForEach-Object name)) -join '、') 中没有属于本软件范围（upstream.prefixes）的系统需求变化。若本 CR 不涉及本软件，无需运行 SWE.1；若要全量核对，请移走 SYS.2 CR 表（自动查找的请清空 upstream.cr_dir）后运行。"}
    $traced=@{};foreach($b in $baseline){if(!$b.obsolete){foreach($u in @($b.upstream)){$traced[$u]=$true}}}
    $system=@(foreach($s in $up.items){
        $o=[ordered]@{};foreach($k in $s.Keys){$o[$k]=$s[$k]}
        $focus=if($mode -ceq '增量'){$changed.Contains($s.id)}else{!$s.obsolete -or $traced.ContainsKey($s.id)}
        if($focus){$o.focus=$true}
        if($changed.Contains($s.id)){$o.change=$changed[$s.id]}
        $o
    })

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
        $oldSig=(@($old.baselines|Where-Object {$_}|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")
        $oldUp=(@($old.upstream|Where-Object {$_}|ForEach-Object {"$($_.file)|$($_.sha256)"}) -join "`n")
        $revised=((FileList $files) -cne (FileList $old.files)) -or ($baseSig -cne $oldSig) -or ($upSig -cne $oldUp)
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

    $common=[IO.File]::ReadAllText((Join-Path $root 'prompts\common\swe1.md'),$enc)
    $format=[IO.File]::ReadAllText((Join-Path $root 'prompts\common\reply-format.json'),$enc)
    $parts=@("## 通用提示词（prompts/common/swe1.md）`n`n$($common.Trim())")
    $promptFiles=@([ordered]@{file='prompts/common/swe1.md';sha256=(HashText $common)},[ordered]@{file='prompts/common/reply-format.json';sha256=(HashText $format)})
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
    $snap=[ordered]@{tool=$ToolVersion;project=$proj;run=$runName;previous=$prevName;mode=$mode;cr_tables=$crTables;upstream=$up.docs;system=$system;baselines=$docList;baseline=$baseline;files=$files;sources=$sources;warnings=@($Sys2Warnings);prompt_files=$promptFiles;reserved=$reserved;previous_register=$prior;pr_answers=$answers;inputs_revised=$revised}
    $snapRaw=JsonText $snap;$token=HashText $snapRaw
    $meta=Join-Path $rd 'meta';[void][IO.Directory]::CreateDirectory($meta)
    PutText (Join-Path $meta 'snapshot.json') $snapRaw
    # 归档本轮输入，便于追溯（基线文档在需求库中，只记录指纹）；自动查找到的 SYS.2 CR 表归档到 input\_上游CR\SYS.2\（与通用引擎一致）
    foreach($f in $inputs){$dst=Join-Path (Join-Path $rd 'input') $f.rel;[void][IO.Directory]::CreateDirectory((Split-Path $dst));[IO.File]::WriteAllBytes($dst,(ReadAllBytesShared $f.file.FullName))}
    if($autoCr){$dst=Join-Path $rd "input\_上游CR\SYS.2\$([IO.Path]::GetFileName($autoCr))";[void][IO.Directory]::CreateDirectory((Split-Path $dst));[IO.File]::WriteAllBytes($dst,(ReadAllBytesShared $autoCr))}
    $p=[ordered]@{run=$runName;previous=$prevName;rd=$rd;snap=(ConvertFrom-Json -InputObject $snapRaw);raw=$snapRaw;token=$token;parts=$parts;format=$format}
    $p.task=TaskText $p $p.snap $token ''
    PutText (Join-Path $rd 'task.md') $p.task
    $p
}
function TaskText($p,$snapObj,$token,$scopeNote){
    $scope=if($scopeNote){"## 子任务范围`n`n$scopeNote`n"}else{''}
    @(
        "# SWE.1 软件需求分析任务｜$($cfg.case) $($p.run)",'',
        "> 人工方式：把本文件全文发送给项目批准的 AI（建议新会话），把返回的 JSON 原样保存为同目录下的 reply.json，再运行 .\swe1.ps1 run -Case $($cfg.case)（自动导入）。",'',
        ($p.parts -join "`n`n"),'',$scope,
        '## 回复格式（字段示例）','',$p.format.Trim(),'',
        '## 本轮 token','',$token,'',
        '## 输入数据','','（JSON；数组中每个元素占一行）','','```json',((JsonLines (AiView $snapObj) 0) -join "`n"),'```'
    ) -join "`n"
}

# ---------- 校验 AI 回复并生成 CR／PR 行；$scope 不为空时按子任务范围校验 ----------
function BuildOutputs($snap,$reply,$scope){
    foreach($k in 'changes','questions','other','resolved'){if($reply.$k -isnot [array]){throw "回复须包含数组字段：$k（无内容时写 []）"}}
    Need $reply @('handoff') '回复'
    $sysMap=@{};$focus=[ordered]@{};$cover=@{};$cited=@{}
    foreach($s in @(Arr $snap.system)){$sysMap[$s.id]=$s;if($s.focus){$focus[$s.id]=$true}}
    $refMap=@{};foreach($s in @(Arr $snap.sources)){$refMap[$s.ref]=$s}
    # 依据：系统需求ID 或参考资料段落；$noCover 为真时不计入 focus 系统需求的覆盖（如关闭 PR）
    $refText={param($item,$what,$noCover)
        if($item.refs -isnot [array] -or !$item.refs.Count){throw "$what 缺少依据 refs（填所依据的系统需求ID，或 references 中的 ref）"}
        $names=foreach($r in $item.refs){
            if($r -isnot [string]){throw "$what 的 refs 须为文本"}
            if($sysMap.ContainsKey($r)){if(!$noCover){$cover[$r]=$true};$cited[$r]=$true;$r}
            elseif($refMap.ContainsKey($r)){$cited[$r]=$true;$x=$refMap[$r];"$r $($x.file) $($x.locator)"}
            else{throw "$what 引用了不存在的依据：$r（refs 只能是 system_requirements 中的系统需求ID，或 references 中的 ref）"}
        }
        $names -join '；'
    }
    $checkUp={param($ids,$what)
        foreach($u in $ids){
            if(!$sysMap.ContainsKey($u)){throw "$what 的上游需求 $u 不在系统需求基线（本软件范围）中"}
            if($sysMap[$u].obsolete){throw "$what 的上游需求 $u 已废止，不能再追溯"}
        }
    }
    $base=@{};$baseCr=@{};$baseCh=@{};$baseTi=@{};$baseFile=@{};$baseAt=@{};$baseObs=@{};$baseUp=@{};$taken=@{};$alloc=[ordered]@{};$max=@{};$chSet=@{};$docRank=@{}
    foreach($b in @(Arr $snap.baseline)){
        $base[$b.id]=$b.text;$baseCr[$b.id]=[string]$b.criterion;$baseCh[$b.id]=[string]$b.chapter;$baseTi[$b.id]=[string]$b.title;$baseFile[$b.id]=[string]$b.file;$taken[$b.id]=$true
        $baseUp[$b.id]=@(Arr $b.upstream)
        $av=[ordered]@{};if($b.attributes){foreach($x in $b.attributes.PSObject.Properties){$av[$x.Name]=[string]$x.Value}};$baseAt[$b.id]=$av
        if($b.obsolete){$baseObs[$b.id]=$true}
    }
    $k=0;foreach($d in @($snap.baselines)){if($d){$docRank[$d.file]=$k++;$chSet[$d.file]=@{};foreach($c in @($d.chapters)){if($c){$chSet[$d.file][$c.chapter]=$true}}}}
    if($snap.previous_register){foreach($a in @($snap.previous_register.allocations)){if($a){$alloc[$a.key]=$a;$taken[$a.id]=$true}}}
    $resv=@{};foreach($x in @(Arr $snap.reserved)){$resv[$x.id]=$x.case;$taken[$x.id]=$true}
    foreach($m in $modules.Values){
        $max[$m.name]=[long]$m.start-1
        foreach($id in $taken.Keys){if($id -cmatch ('^'+[regex]::Escape($m.prefix)+'([0-9]+)$')){$max[$m.name]=[math]::Max([long]$max[$m.name],[long]$Matches[1])}}
    }
    $used=@{};$targeted=@{};$cr=New-Object 'System.Collections.Generic.List[object]';$pr=New-Object 'System.Collections.Generic.List[object]'
    $stat=[ordered]@{adds=0;chgs=0;dels=0;lint=0;conf=[ordered]@{'高'=0;'中'=0;'低'=0};byModule=[ordered]@{};idNotes=@()}
    $newCh=[ordered]@{};$cidOf=@{}
    # 本 CR 之后各软件需求追溯的系统需求（用于废止一致性与追溯缺口）
    $swUp=@{};foreach($b in @(Arr $snap.baseline)){if(!$b.obsolete -and (!$scope -or $scope -ccontains $b.module)){$swUp[$b.id]=@(Arr $b.upstream)}}
    # 追溯：每条系统需求、每段参考资料 → 处理结果
    $trace=@{}
    $mark={param($refs,$kind,$target,$why)foreach($x in $refs){if(!$trace.ContainsKey($x)){$trace[$x]=New-Object 'System.Collections.Generic.List[object]'};$trace[$x].Add(@($kind,[string]$target,[string]$why))}}
    foreach($c in $reply.changes){
        Need $c @('key','op','module','why','impact') 'changes 条目'
        if($c.op -cne 'delete'){Need $c @('text','criterion') "条目 $($c.key)"}
        $rt=& $refText $c "条目 $($c.key)" $false
        if($used.ContainsKey($c.key)){throw "条目键重复：$($c.key)"};$used[$c.key]=$true
        if(!$modules.Contains($c.module)){throw "条目 $($c.key) 的模块不在配置中：$($c.module)"}
        if($scope -and $scope -cnotcontains $c.module){throw "条目 $($c.key) 的模块 $($c.module) 超出本子任务范围（$($scope -join '、')）；其他模块的内容请写入 other，kind 为 out_of_scope"}
        if($confLevels -cnotcontains $c.confidence){throw "条目 $($c.key) 的 confidence 须为 高、中 或 低"}
        foreach($f in 'chapter','chapter_title','title','attention','text','criterion'){if($null -ne $c.$f -and $c.$f -isnot [string]){throw "条目 $($c.key) 的 $f 须为文本"}}
        # 需求属性：只能使用配置中的属性和取值
        $av=[ordered]@{}
        if($null -ne $c.attributes){
            if($c.attributes -isnot [Management.Automation.PSCustomObject]){throw "条目 $($c.key) 的 attributes 须为对象，如 {`"需求类型`":`"功能`"}；没有时写 {}"}
            foreach($x in $c.attributes.PSObject.Properties){
                if(!$attrs.Contains($x.Name)){throw "条目 $($c.key) 的需求属性「$($x.Name)」不在配置中$(if($attrs.Count){"（可用：$(@($attrs.Keys) -join '、')）"}else{'（本项目未配置需求属性，attributes 写 {}）'})"}
                $val=([string]$x.Value).Trim()
                if($attrs[$x.Name].values -cnotcontains $val){throw "条目 $($c.key) 的需求属性「$($x.Name)」取值「$val」不在 $($attrs[$x.Name].values -join '／') 中"}
                $av[$x.Name]=$val
            }
        }
        # 上游需求：本条软件需求追溯的系统需求ID（完整列表）
        $upIn=$null
        if($null -ne $c.upstream){
            if($c.upstream -isnot [array]){throw "条目 $($c.key) 的 upstream 须为数组，如 [`"SYS_REQ_WIPE_004`"]"}
            $upIn=@(@(foreach($u in $c.upstream){if($u -isnot [string] -or !$u.Trim()){throw "条目 $($c.key) 的 upstream 须为系统需求ID 文本"};$u.Trim()})|Select-Object -Unique)
        }
        $m=$modules[$c.module];$before='';$beforeCr='';$oldUp=@();$notes=@()
        $ch=([string]$c.chapter).Trim();$ti=([string]$c.title).Trim();$text=[string]$c.text;$crit=[string]$c.criterion;$attOut=$av;$up=@()
        switch -CaseSensitive ($c.op){
            'change'{
                $id=$c.target
                if(!$id -or !$base.ContainsKey($id)){throw "变更条目 $($c.key) 必须引用软件需求基线中已有的需求 ID：$id"}
                if($id -cnotmatch ('^'+[regex]::Escape($m.prefix)+'[0-9]+$')){throw "变更条目 $($c.key) 的 ID $id 与所选模块 $($c.module) 的前缀不符"}
                if($baseObs[$id]){throw "变更条目 $($c.key) 的目标 $id 已废止，不能变更；需要时请按新增处理"}
                if($ch -and $ch -cne $baseCh[$id]){throw "变更条目 $($c.key) 不调整章节（$id 原属章节 $($baseCh[$id])），chapter 请留空；如需调整章节，请在 attention 中说明"}
                $before=$base[$id];$beforeCr=$baseCr[$id];$old=$baseTi[$id];$oldUp=@($baseUp[$id])
                $up=@(if($null -ne $upIn){$upIn}else{$oldUp})
                if(!$up.Count){throw "变更条目 $($c.key)：软件需求须至少追溯一条系统需求，请在 upstream 中给出"}
                & $checkUp $up "变更条目 $($c.key)$(if($null -eq $upIn){'（沿用基线中的上游需求；需调整时请在 upstream 中给出完整列表）'})"
                $attOut=[ordered]@{};foreach($n in $baseAt[$id].Keys){$attOut[$n]=$baseAt[$id][$n]};foreach($n in $av.Keys){$attOut[$n]=$av[$n]}
                # 正文、验收准则、标题、需求属性、上游需求任一变化即为变更；正文不变时自动注明调整了什么
                $same=[ordered]@{'正文'=($before.Trim() -ceq $text.Trim());'验收准则'=($beforeCr.Trim() -ceq $crit.Trim());'标题'=(!$ti -or $ti -ceq $old);'需求属性'=((AttrText $attOut) -ceq (AttrText $baseAt[$id]));'上游需求'=((IdKey $up) -ceq (IdKey $oldUp))}
                if(!@($same.Values|Where-Object {!$_}).Count){throw "条目 $($c.key) 的正文、验收准则、标题、需求属性和上游需求均与基线 $id 相同，应列为 unchanged，不进入 CR"}
                if($same['正文']){$notes+="正文未变，仅调整$((@($same.Keys|Where-Object {!$same[$_]})) -join '和')"}
                if(!$same['需求属性']){$notes+="需求属性由「$(AttrText $baseAt[$id])」改为「$(AttrText $attOut)」"}
                if(!$same['上游需求']){$notes+="上游需求由「$(IdList $oldUp)」改为「$(IdList $up)」"}
                $ch=$baseCh[$id];$doc=$baseFile[$id]
                $ti=if(!$ti -or $ti -ceq $old){$old}elseif($old){"$old → $ti"}else{$ti}
                $op='变更';$stat.chgs++;$swUp[$id]=$up
            }
            'delete'{
                $id=$c.target
                if(!$id -or !$base.ContainsKey($id)){throw "废止条目 $($c.key) 必须引用软件需求基线中已有的需求 ID：$id"}
                if($id -cnotmatch ('^'+[regex]::Escape($m.prefix)+'[0-9]+$')){throw "废止条目 $($c.key) 的 ID $id 与所选模块 $($c.module) 的前缀不符"}
                if($baseObs[$id]){throw "废止条目 $($c.key) 的目标 $id 已经废止"}
                $before=$base[$id];$beforeCr=$baseCr[$id];$ch=$baseCh[$id];$doc=$baseFile[$id];$ti=$baseTi[$id];$oldUp=@($baseUp[$id]);$up=$oldUp
                $text="$ObsoleteMark$before";$crit=$beforeCr;$attOut=$baseAt[$id]
                $op='废止';$stat.dels++;$swUp.Remove($id)
            }
            'add'{
                if($c.target){throw "新增条目 $($c.key) 的 target 应留空，ID 由脚本分配"}
                $doc=$docOf[$c.module];$set=$chSet[$doc]
                if($set -and $set.Count){
                    if(!$ch){throw "新增条目 $($c.key) 须在 chapter 中填写所属章节（模块 $($c.module) 的软件需求基线 $doc 中的章节号）"}
                    if(!$set.ContainsKey($ch)){
                        # 新建章节：须同时给出章节名称，上级章节须已存在
                        $ct=([string]$c.chapter_title).Trim()
                        if(!$ct){throw "新增条目 $($c.key) 的章节号 $ch 不在软件需求基线 $doc 中：请选用该文档已有章节；确需新建章节时，同时在 chapter_title 中填写新章节名称"}
                        if($ch -notmatch '^[0-9]+(\.[0-9]+)*$'){throw "新增条目 $($c.key) 的新章节号「$ch」格式不对，应为用点分隔的数字，如 1.3"}
                        if($ch.Contains('.')){$par=$ch.Substring(0,$ch.LastIndexOf('.'));if(!$set.ContainsKey($par)){throw "新增条目 $($c.key) 的新章节 $ch 的上级章节 $par 不在软件需求基线 $doc 中"}}
                        if(!$newCh.Contains($doc)){$newCh[$doc]=[ordered]@{}}
                        if($newCh[$doc].Contains($ch) -and $newCh[$doc][$ch] -cne $ct){throw "新章节 $ch 在不同条目中的名称不一致：「$($newCh[$doc][$ch])」与「$ct」"}
                        $newCh[$doc][$ch]=$ct;$notes+="新建章节 $ch「$ct」"
                    }
                }elseif($ch){throw "软件需求基线 $doc 未提供章节号，新增条目 $($c.key) 的 chapter 应留空"}
                if(!$ti){throw "新增条目 $($c.key) 须填写 title（需求标题）"}
                if($null -eq $upIn -or !$upIn.Count){throw "新增条目 $($c.key) 须在 upstream 中给出所追溯的系统需求ID"}
                $up=$upIn;& $checkUp $up "新增条目 $($c.key)"
                $miss=@($attrs.Keys|Where-Object {$attrs[$_].required -and !$av.Contains($_)})
                if($miss.Count){throw "新增条目 $($c.key) 须在 attributes 中给出需求属性：$($miss -join '、')"}
                $id=$null;$idNote=''
                if($alloc.Contains($c.key)){
                    # 沿用上一轮分配的 ID；若已被基线占用（如其他 CR 已合入）或模块改变，则重新分配并注明
                    $a=$alloc[$c.key];$why=''
                    if($a.module -cne $c.module){$why="模块由 $($a.module) 改为 $($c.module)"}
                    elseif($base.ContainsKey($a.id)){$why='已被基线中的其他需求占用'}
                    if($why){$idNote="软件需求ID 由 $($a.id) 改为 {0}（原 ID $why）"}else{$id=$a.id}
                    if(!$why -and $resv.ContainsKey($id)){$idNote="候选 ID $id 同时被 $($resv[$id]) 分配，合入前请协调"}
                }
                if(!$id){
                    $max[$c.module]++
                    $id=$m.prefix+([long]$max[$c.module]).ToString("D$($m.digits)")
                    $alloc[$c.key]=[ordered]@{key=$c.key;id=$id;module=$c.module}
                    if($idNote){$idNote=$idNote -f $id}
                }
                if($idNote){$stat.idNotes+="$($c.key)：$idNote";$notes=@($idNote)+$notes}
                $op='新增';$stat.adds++;$swUp[$id]=$up
            }
            default{throw "条目 $($c.key) 的 op 只能是 add、change 或 delete：$($c.op)"}
        }
        if($op -cne '废止'){
            # 只检查本条新写或改动的内容；基线中原有、本条未改动的内容不在此拦截
            $newTi=([string]$c.title).Trim();$chk=@()
            if($op -ceq '新增' -or $text.Trim() -cne $before.Trim()){$chk+=,@('需求正文',$text)}
            if($op -ceq '新增' -or $crit.Trim() -cne $beforeCr.Trim()){$chk+=,@('验收准则',$crit)}
            if($newTi -and ($op -ceq '新增' -or $newTi -cne $baseTi[$id])){$chk+=,@('需求标题',$newTi)}
            foreach($f in $chk){if($f[1] -cmatch $PlaceholderPattern){throw "条目 $($c.key) 的$($f[0])含占位词「$($Matches[0])」；信息不足时请提 PR，不要写占位词"}}
            if($text.StartsWith($ObsoleteMark)){throw "条目 $($c.key) 的需求正文不能以 $ObsoleteMark 开头；废止请用 op=delete"}
            if($op -ceq '新增' -or $text.Trim() -cne $before.Trim()){$lint=@(LintText $text);if($lint.Count){$stat.lint++;$notes+="【自动检查】$($lint -join '；')"}}
        }
        if($targeted.ContainsKey($id)){throw "同一软件需求在 CR 中出现两次：$id"};$targeted[$id]=$true
        $stat.conf[$c.confidence]++;$stat.byModule[$c.module]=1+[int]$stat.byModule[$c.module]
        & $mark $c.refs $op "$id（$($c.key)）" $c.why
        $att=(@($notes)+@(([string]$c.attention).Trim())|Where-Object {$_}) -join '；'
        $row=@{'CR编号'=$cfg.case;'轮次'=$snap.run;'条目键'=$c.key;'操作'=$op;'AI置信度'=$c.confidence;'模块'=$c.module;'基线文档'=$doc;'章节号'=$ch;'软件需求ID'=$id;'需求标题'=$ti
            '变更前内容'=$before;'新增或变更后内容'=$text;'变更前验收准则'=$beforeCr;'验收准则'=$crit;'变更前上游需求'=$(if($op -cne '新增'){IdList $oldUp}else{''});'上游系统需求'=(IdList $up)
            '需求属性'=(AttrText $attOut);'变更理由'=$c.why;'影响分析'=$c.impact;'审核关注点'=$att;'依据来源'=$rt}
        $cr.Add(@(foreach($h in $crH){[string]$row[$h]}))
    }
    $iDoc=CI '基线文档';$iCh=CI '章节号';$iId=CI '软件需求ID'
    $sorted=@(foreach($r in $cr){[pscustomobject]@{d=('{0:D3}' -f [int]$docRank[$r[$iDoc]]);k=(ChapterKey $r[$iCh]);id=$r[$iId];r=$r}})|Sort-Object d,k,id
    $crRows=New-Object 'System.Collections.Generic.List[object]';foreach($x in $sorted){$crRows.Add($x.r)}

    $open=@{};$closed=@{};$oldQ=@{};$openRefs=@{}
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
        $sysRefs=@($o.refs|Where-Object {$sysMap.ContainsKey($_)})
        switch -CaseSensitive ($o.kind){
            'unchanged'{
                $t=[string]$o.target
                if(!$t -or !$base.ContainsKey($t)){throw "unchanged 条目须在 target 中填已满足这些系统需求的软件需求ID：$t"}
                if($baseObs[$t]){throw "unchanged 条目的 target $t 已废止"}
                if($targeted.ContainsKey($t)){throw "$t 同时出现在 CR 与 unchanged 中"}
                if(!$sysRefs.Count){throw "unchanged 条目（$t）的 refs 须包含它所满足的系统需求ID"}
                foreach($s in $sysRefs){if(@($baseUp[$t]) -cnotcontains $s){throw "软件需求 $t 未追溯 $($s)：若 $t 已满足 $s，请用 change 在 upstream 中补充 $s；否则请改用其他处理"}}
                & $mark $o.refs '已覆盖' $t $o.why
            }
            'not_applicable'{
                if($o.target){throw 'not_applicable 条目的 target 应留空'}
                if(!$sysRefs.Count -or $sysRefs.Count -ne @($o.refs).Count){throw 'not_applicable 条目的 refs 只能填不适用于本软件的系统需求ID'}
                foreach($s in $sysRefs){$na[$s]=$true}
                & $mark $o.refs '不适用' '' $o.why
            }
            'context'{
                if($o.target -or $sysRefs.Count){throw 'context 条目只用于参考资料中的背景内容：refs 只填 references 中的 ref，target 留空'}
                & $mark $o.refs '背景' '' $o.why
            }
            'out_of_scope'{if(!$scope){throw 'out_of_scope 只用于分组子任务；整体分析时请按 unchanged／not_applicable 处理或提 PR'}}
            default{throw "other 条目的 kind 只能是 unchanged、not_applicable 或 context：$($o.kind)"}
        }
    }
    foreach($s in $na.Keys){foreach($k in $swUp.Keys){if(@($swUp[$k]) -ccontains $s){throw "系统需求 $s 被判为不适用于本软件，但软件需求 $k 追溯了它：请统一结论"}}}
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
    if($missing.Count){throw "以下系统需求未被处理（每条 focus 为 true 的系统需求都须出现在 changes、questions 或 other 的 refs 中）：$($missing -join '，')"}
    # 废止一致性：系统需求废止后，追溯它的软件需求须废止或调整上游需求
    foreach($s in $focus.Keys){
        if(!$sysMap[$s].obsolete){continue}
        foreach($k in @($swUp.Keys)){if(@($swUp[$k]) -ccontains $s){throw "系统需求 $s 已废止，追溯它的软件需求 $k 须废止（op=delete）或调整上游需求（op=change，upstream 中去掉 $s）"}}
    }
    # 追溯缺口：本 CR 之后仍没有软件需求追溯、且本轮未判为不适用或待澄清的系统需求
    $tracedAfter=@{};foreach($k in $swUp.Keys){foreach($u in @($swUp[$k])){$tracedAfter[$u]=$true}}
    $gap=@(Arr $snap.system|Where-Object {!$_.obsolete -and !$tracedAfter.ContainsKey($_.id) -and !$na.Contains($_.id) -and !$openRefs.ContainsKey($_.id)}|ForEach-Object id)
    $tr=New-Object 'System.Collections.Generic.List[object]'
    $row4={param($id,$type,$file,$loc,$text,$chg)$l=@($trace[$id]|Where-Object {$_});@($id,$type,$file,$loc,$text,$chg,((@($l|ForEach-Object {$_[0]})|Select-Object -Unique) -join '、'),((@($l|ForEach-Object {$_[1]}|Where-Object {$_})|Select-Object -Unique) -join "`n"),((@($l|ForEach-Object {$_[2]})|Select-Object -Unique) -join "`n"))}
    foreach($s in @(Arr $snap.system)){if($s.focus -or $cited.ContainsKey($s.id)){$tr.Add((& $row4 $s.id '系统需求' $s.file "章节 $($s.chapter)" $s.text $(if($s.change){$s.change.op}else{'—'})))}}
    foreach($x in @(Arr $snap.sources)){if($cited.ContainsKey($x.ref)){$tr.Add((& $row4 $x.ref '参考资料' $x.file $x.locator $x.text ''))}}
    [ordered]@{cr=$crRows;pr=$pr;alloc=$alloc;stat=$stat;trace=$tr;newCh=$newCh;gap=$gap;na=@($na.Keys)}
}

# ---------- 写出 CR 表（含概览页）、PR 表与登记 ----------
function WriteOutputs($rd,$snap,$reply,$res,$how){
    $run=$snap.run;$crName=OutName 'CR' $run;$prName=OutName 'PR' $run;$meta=Join-Path $rd 'meta'
    foreach($nm in $crName,$prName){if(Test-Path -LiteralPath (Join-Path $rd $nm)){throw "已存在 $nm，但本轮未完成导出。请删除该文件后重试。"}}
    $st=$res.stat;$c=$st.conf;$lowMid=$c['中']+$c['低']
    $sys=@(Arr $snap.system);$focusN=@($sys|Where-Object {$_.focus}).Count
    $scopeText=if($snap.mode -ceq '增量'){
        $ops=@($sys|Where-Object {$_.change}|ForEach-Object {$_.change.op})
        "增量：依据 $((@($snap.cr_tables|ForEach-Object name)) -join '、') 中本软件范围内变化的系统需求 $focusN 条（新增 $(@($ops|Where-Object {$_ -ceq '新增'}).Count)、变更 $(@($ops|Where-Object {$_ -ceq '变更'}).Count)、废止 $(@($ops|Where-Object {$_ -ceq '废止'}).Count)）"
    }else{"全量核对：未提供 SYS.2 CR 表，核对本软件范围内的系统需求 $focusN 条"}
    $refFiles=@(Arr $snap.files|Where-Object {$_.key})
    $docText=(@($snap.baselines|ForEach-Object {$f=$_.file;"$f（$($_.modules -join '、')，$(@($snap.baseline|Where-Object {$_.file -ceq $f}).Count) 条）"}) -join '；')
    $warn=@($snap.warnings|Where-Object {$_})
    $overview=@(
        @('CR 编号',"$($cfg.case)　第 $run 轮$(if($snap.previous){"（接续 $($snap.previous)）"})"),
        @('生成方式',$how),
        @('分析范围',$scopeText),
        @('系统需求基线',"$((@($snap.upstream|ForEach-Object {"$($_.file)（范围内 $($_.count) 条）"})) -join '；')$(if($upPrefixes.Count){"；范围：ID 前缀 $($upPrefixes -join '、')"})"),
        @('参考资料',$(if($refFiles.Count){"$($refFiles.Count) 份（$((@($refFiles|ForEach-Object name)) -join '、')），共 $(@($snap.sources).Count) 段，按需引用"}else{'无'})),
        @('软件需求基线',$docText),
        @('CR 条目',"共 $($res.cr.Count) 条：新增 $($st.adds)，变更 $($st.chgs)，废止 $($st.dels)$(if($st.byModule.Count){'；'+((@($st.byModule.Keys|ForEach-Object {"$_ $($st.byModule[$_])"})) -join '，')})"),
        @('AI 置信度',"高 $($c['高'])，中 $($c['中'])，低 $($c['低'])"),
        @('不适用',$(if($res.na.Count){"$($res.na.Count) 条系统需求判为不适用于本软件：$($res.na -join '、')（理由见「追溯」页）"}else{'无'})),
        @('追溯缺口',$(if($res.gap.Count){"$($res.gap.Count) 条范围内的系统需求尚无软件需求追溯（不含本轮判为不适用、待澄清的）：$($res.gap -join '、')。请确认是否不适用于本软件，或需在后续 CR 中补充"}else{'无'})),
        @('新建章节',$(if($res.newCh.Count){(@(foreach($d in $res.newCh.Keys){foreach($k in $res.newCh[$d].Keys){"$d：$k $($res.newCh[$d][$k])"}})) -join "`n"}else{'无'})),
        @('自动检查',$(if($st.lint){"$($st.lint) 条的需求正文有措辞提示（审核关注点中以【自动检查】开头），请顺带核对"}else{'无'})),
        @('ID 调整',$(if($st.idNotes.Count){$st.idNotes -join "`n"}else{'无'})),
        @('建议审核方式',$(if($lowMid){"先看「AI置信度」为中、低的 $lowMid 条（已标色）及「审核关注点」，核对「上游系统需求」是否完整；再抽查置信度为高的条目；在「评审结论」列下拉选择 采纳／修改后采纳／退回"}else{'条目置信度均为高，可按「审核关注点」抽查，并核对「上游系统需求」后批量采纳；在「评审结论」列下拉选择结论'})),
        @('未决 PR',$(if($res.pr.Count){"$($res.pr.Count) 个，见 $prName。在「项目方答复」列作答（或更新输入、系统需求基线）后运行 .\swe1.ps1 run -Case $($cfg.case) 继续"}else{"无。审核完成后运行 .\swe1.ps1 merge -Case $($cfg.case) 生成合入后的新版软件需求基线"})),
        @('输入追溯',"本轮需分析的系统需求和被引用的参考资料逐条列出处理结果（新增、变更、废止、已覆盖、不适用、PR），见「追溯」页"),
        @('读取提示',$(if($warn.Count){$warn -join "`n"}else{'无'})),
        @('AI 交接说明',[string]$reply.handoff)
    )
    $stage=Join-Path $rd ('.export-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($stage)
    try{
        WriteWorkbook (Join-Path $stage $crName) @(
            @{name='概览';headers=@('项目','内容');widths=@(16,110);rows=$overview;keyBold=$true},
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
        "下一步：在 PR 表「项目方答复」「答复人」列作答，或更新 input\$($cfg.case)\ 中的资料，然后运行 .\swe1.ps1 run -Case $($cfg.case)。"
    }else{"下一步：在 CR 表「评审结论」「评审人」列完成审核后，运行 .\swe1.ps1 merge -Case $($cfg.case) 生成合入后的新版软件需求基线。"}
}

# ---------- 自动调用 AI：对话、本地校验、自动修正 ----------
function ParseReply($text){
    try{$r=ConvertFrom-Json -InputObject (ExtractJson $text)}catch{throw "回复不是有效的 JSON：$($_.Exception.Message)"}
    if($r -isnot [pscustomobject]){throw '回复须为一个 JSON 对象'}
    $r
}
function Converse($p,$text,$snap,$scope,$label,$token){
    $logDir=Join-Path $p.rd 'ai';[void][IO.Directory]::CreateDirectory($logDir)
    $sys='你是汽车电子软件工程师的助手。严格按用户消息中的规则完成软件需求分析，只输出一个 JSON 对象，不加任何说明文字。'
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
            if($i -ge $ai.max_repair){throw "AI 回复经 $i 次自动修正仍未通过校验：$err`n记录见 runs\$($cfg.case)\$($p.run)\ai\。可调整提示词后重试，或改用人工方式：把 task.md 发给 AI，返回内容保存为 reply.json 后运行 .\swe1.ps1 run -Case $($cfg.case)。"}
            "  校验未通过，已请 AI 自动修正（第 $($i+1) 次）：$err"|Write-Host
            $messages.Add([ordered]@{role='assistant';content=$resp.content})
            $messages.Add([ordered]@{role='user';content="上一次输出未通过本地校验：$err`n请修正后重新输出完整的 JSON 对象（包含全部条目，不要只输出修改部分），不要附加说明文字。"})
        }
    }
}
# 按软件需求基线文档分组生成子任务快照：只带本组的软件需求基线，系统需求全部带上；上一轮 PR 按模块分配，模块待定的交给第一组
function SubSnapshot($p,$group,$first){
    $s=ConvertFrom-Json -InputObject $p.raw
    $mods=@($group.modules)
    $s.baselines=@($s.baselines|Where-Object {$_.file -ceq $group.file})
    $s.baseline=@($s.baseline|Where-Object {$_ -and $_.file -ceq $group.file})
    if($s.previous_register){
        $s.previous_register.questions=@($s.previous_register.questions|Where-Object {$_ -and (($mods -ccontains $_.module) -or ($first -and !$modules.Contains($_.module)))})
        $s.previous_register.changes=@($s.previous_register.changes|Where-Object {$_ -and $mods -ccontains $_.module})
        $keys=@($s.previous_register.questions|ForEach-Object key)
        $s.pr_answers=@($s.pr_answers|Where-Object {$_ -and $keys -ccontains $_.key})
    }
    $raw=JsonText $s
    @{snap=$s;raw=$raw;token=(HashText $raw)}
}
function ScopeNote($group,$first,$snap){
    $t="本子任务只负责软件需求模块：$($group.modules -join '、')（软件需求基线文档 $($group.file)）。输入数据中的 baseline 只包含这些模块的软件需求。`n"+
       "请处理全部 focus 系统需求：需要本范围模块的软件需求实现的，按规则输出（一条系统需求可能同时需要多个模块实现，只输出本范围的部分）；完全由其他模块实现的，写入 other，kind 为 out_of_scope，refs 填该系统需求ID，target 留空。changes 中的 module 只能是本范围的模块。"
    if($first){$t+="`n确定整个软件都不涉及的系统需求，由本子任务写 not_applicable；上一轮模块为「待定」的 PR 也由本子任务续答或关闭。"}else{
        $t+="`n不要使用 not_applicable：本范围不涉及的系统需求一律写 out_of_scope。"
        # 「待定」PR 只交给第 1 组续答或关闭；其答复可能把系统需求归入本组的模块，因此一并告知本组
        $pend=@(if($snap.previous_register){@($snap.previous_register.questions)|Where-Object {$_ -and !$modules.Contains([string]$_.module)}})
        if($pend.Count){
            $t+="`n上一轮有模块为「待定」的 PR（由第 1 组续答或关闭，本子任务不要列入 questions 或 resolved）。若答复要求把其中的系统需求归入本范围的模块，请在本子任务中按规则输出对应的软件需求："
            foreach($q in $pend){
                $a=@($snap.pr_answers|Where-Object {$_ -and $_.key -ceq $q.key -and $_.answer})|Select-Object -First 1
                $t+="`n- $($q.key)：$($q.question)（涉及 $(IdList @($q.refs))）$(if($a){"答复：$($a.answer)（$($a.author)）"}else{'尚无答复'})"
            }
        }
    }
    $t
}
# 合并各组结果；所有组都未认领的 focus 系统需求自动生成「待定」PR
function MergeReplies($p,$results){
    $m=[ordered]@{token=$p.token;changes=@();questions=@();other=@();resolved=@();handoff=''}
    $ck=@{};$qk=@{};$hand=@();$covered=@{};$i=0
    foreach($x in $results){
        foreach($c in @($x.reply.changes)){if($c){$k=$c.key;$j=2;while($ck.ContainsKey($k)){$k="$($c.key)-$j";$j++};$ck[$k]=$true;$c.key=$k;$m.changes+=$c;foreach($r in $c.refs){$covered[$r]=$true}}}
        foreach($q in @($x.reply.questions)){if($q){$k=$q.key;$j=2;while($qk.ContainsKey($k)){$k="$($q.key)-$j";$j++};$qk[$k]=$true;$q.key=$k;$m.questions+=$q;foreach($r in $q.refs){$covered[$r]=$true}}}
        foreach($o in @($x.reply.other)){if($o -and $o.kind -cne 'out_of_scope' -and !($o.kind -ceq 'not_applicable' -and $i -gt 0)){$m.other+=$o;foreach($r in $o.refs){$covered[$r]=$true}}}
        foreach($r in @($x.reply.resolved)){if($r){$m.resolved+=$r}}
        if($x.reply.handoff){$hand+="［$($x.group.modules -join '、')］$($x.reply.handoff)"}
        $i++
    }
    $left=@($p.snap.system|Where-Object {$_.focus -and !$covered.ContainsKey($_.id)}|ForEach-Object id)
    if($left.Count){
        $uk='Q-UNASSIGNED-SYS'
        $q0=@($m.questions|Where-Object {$_.key -ceq $uk})|Select-Object -First 1
        if($q0){
            # 第 1 组续答了上一轮的「待定」PR：本轮仍未认领的系统需求并入该 PR
            $q0|Add-Member -NotePropertyName refs -NotePropertyValue @(@($q0.refs|Where-Object {$_})+$left) -Force
            $q0.question="$($q0.question)（本轮另有未被任何模块认领的系统需求：$($left -join '、')）"
        }else{
            # 上一轮的「待定」PR 已关闭时用新编号，避免与已关闭的 PR 重号
            $rk=@{};foreach($r in $m.resolved){$rk[[string]$r.key]=$true}
            $k=$uk;$j=2;while($qk.ContainsKey($k) -or $rk.ContainsKey($k)){$k="$uk-$j";$j++}
            $m.questions+=[pscustomobject]@{key=$k;module='待定';question="以下系统需求未被任何软件需求模块认领：$($left -join '、')。是否不适用于本软件，或需要新增软件需求模块？";options='A. 不适用于本软件；B. 新增软件需求模块（请在配置中添加后重跑）；C. 归入某个已有模块（请注明）';impact='这些系统需求本轮未分解';refs=$left}
        }
    }
    $m.handoff=($hand -join "`n");if(!$m.handoff){$m.handoff='分组处理完成。'}
    [pscustomobject]$m
}
# 导入 AI 回复（export；run 遇到已保存 reply.json 的未完成轮次时也自动调用）
function ExportRound($rd){
    $meta=Join-Path $rd 'meta';$name=Split-Path $rd -Leaf
    if(!(Test-Path -LiteralPath (Join-Path $meta 'snapshot.json'))){throw "找不到轮次 $name"}
    if(IsExported $rd){throw "$name 已完成。如需重新分析，请答复 PR 或更新输入后运行 .\swe1.ps1 run 生成下一轮。"}
    $raw=[IO.File]::ReadAllText((Join-Path $meta 'snapshot.json'),$enc);$snap=ConvertFrom-Json -InputObject $raw
    if([string]$snap.tool -cne $ToolVersion){throw "$name 的任务包由旧版工具（$($snap.tool)）生成，回复格式已变化。请运行 .\swe1.ps1 run -Case $($cfg.case) 按新版重新执行本轮（旧轮次会自动留档到 _未完成）。"}
    if((ProjectSig $snap.project) -cne (ProjectSig $cfg)){throw 'config\project.json 在打包后被修改。请恢复原配置，或重新运行 run 生成新一轮。'}
    $replyPath=Join-Path $rd 'reply.json'
    if(!(Test-Path -LiteralPath $replyPath)){throw "请把 AI 返回的 JSON 保存为 runs\$($cfg.case)\$name\reply.json"}
    try{$text=[IO.File]::ReadAllText($replyPath,$enc)}catch{throw 'reply.json 须为 UTF-8 编码（记事本「另存为」时选择 UTF-8）'}
    $reply=ParseReply $text
    if($reply.token -cne (HashText $raw)){throw 'reply.json 的 token 与本轮不一致：可能把其他轮次的任务发给了 AI，或回复被改动。请重新发送本轮 task.md。'}
    $res=BuildOutputs $snap $reply $null
    WriteOutputs $rd $snap $reply $res 'AI 回复由人工粘贴导入'
}

# ---------- 合入：按审核后的 CR 表生成新版软件需求基线（标准格式），不修改需求库中的原文件 ----------
function MdCell($t){[string]$t -replace '\r?\n','<br>'}
# CR 表「需求属性」列：「属性名：取值；属性名：取值」
function ParseAttrs($s,$at){
    $o=[ordered]@{}
    foreach($part in @(([string]$s) -split '[；;\r\n]+'|ForEach-Object {$_.Trim()}|Where-Object {$_})){
        if($part -notmatch '^(.+?)\s*[：:]\s*(.+)$'){throw "$($at)：「需求属性」应写成「属性名：取值；属性名：取值」，无法识别「$part」"}
        $n=$Matches[1].Trim();$x=$Matches[2].Trim()
        if(!$attrs.Contains($n)){throw "$($at)：需求属性「$n」不在配置中"}
        if($attrs[$n].values -cnotcontains $x){throw "$($at)：需求属性「$n」的取值「$x」不在 $($attrs[$n].values -join '／') 中"}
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
    if([string]$snap.tool -cne $ToolVersion){throw "$name 由旧版工具（$($snap.tool)）生成，CR 表格式已变化，不能直接合入。请运行 .\swe1.ps1 run -Case $($cfg.case) 生成新一轮（PR 答复与已分配的 ID 会延续），审核后再合入。"}
    if((ProjectSig $snap.project) -cne (ProjectSig $cfg)){throw 'config\project.json 在本轮之后被修改。请运行 run 生成新一轮，审核后再合入。'}
    $later=@(RunDirs|Where-Object {[int]$_.Name.Substring(1) -gt [int]$name.Substring(1)})
    if($later.Count){throw "$name 之后已有轮次 $($later[-1].Name)，请合入最后一轮。"}
    $reg=LoadJson (Join-Path $rd 'meta\register.json')
    $open=@($reg.questions|Where-Object {$_})
    if($open.Count){throw "本轮仍有 $($open.Count) 个未决 PR（$((@($open|ForEach-Object key)) -join '、')）。请答复或更新输入后运行 run 进入下一轮；某个问题决定不在本 CR 处理时，可在 PR 表中答复「本 CR 不处理」，下一轮会将其关闭。"}
    foreach($b in @($snap.upstream)){
        $path=$upDocs[$b.file]
        if(!$path -or !(Test-Path -LiteralPath $path -PathType Leaf)){throw "找不到系统需求基线：$($b.file)"}
        if((FileHash $path) -cne $b.sha256){throw "系统需求基线 $($b.file) 在本轮分析之后已被修改（可能合入了其他 SYS.2 CR）。请运行 .\swe1.ps1 run -Case $($cfg.case) 基于新基线生成新一轮，审核后再合入。"}
    }
    foreach($b in @($snap.baselines)){
        $d=@($docs.Values|Where-Object {$_.file -ceq $b.file})[0]
        if(!$d -or !(Test-Path -LiteralPath $d.path -PathType Leaf)){throw "找不到软件需求基线：$($b.file)"}
        if((FileHash $d.path) -cne $b.sha256){throw "软件需求基线 $($b.file) 在本轮分析之后已被修改（可能已合入其他 CR）。请运行 .\swe1.ps1 run -Case $($cfg.case) 基于新基线生成新一轮，审核后再合入。"}
    }
    $reply=ParseReply ([IO.File]::ReadAllText((Join-Path $rd 'reply.json'),$enc))
    $res=BuildOutputs $snap $reply $null
    $expect=@{};foreach($r in $res.cr){$e=[ordered]@{};for($i=0;$i -lt $crH.Count;$i++){$e[$crH[$i]]=[string]$r[$i]};$expect[$e['条目键']]=$e}
    $sysMap=@{};foreach($s in @(Arr $snap.system)){$sysMap[$s.id]=$s}
    $srcMap=@{};foreach($s in @(Arr $snap.sources)){$srcMap[$s.ref]=$s}
    $refsOf=@{};foreach($c in @($reply.changes)){$refsOf[$c.key]=@($c.refs)}
    $chOf=@{};foreach($b in @($snap.baselines)){$chOf[$b.file]=@(@($b.chapters)|Where-Object {$_}|ForEach-Object chapter)}

    # 读取审核后的 CR 表：工具生成的列不可修改，可编辑章节号（仅新增）、需求标题、正文、验收准则、上游系统需求、需求属性与评审列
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
        $attrNow=if($concl -ceq '退回'){[ordered]@{}}else{ParseAttrs $v['需求属性'] $at}
        $upNow=@(SplitIds $v['上游系统需求'])
        # 评审人改动了 AI 草案时须明确选「修改后采纳」，改动前后写入合入说明
        $diff=@(foreach($n in $crReviewEdit){
            $a=$e[$n].Trim()
            $b=if($n -ceq '需求属性' -and $concl -cne '退回'){AttrText $attrNow}elseif($n -ceq '上游系统需求'){IdList $upNow}else{$v[$n].Trim()}
            if($a -cne $b){[pscustomobject]@{col=$n;from=$a;to=$b}}
        })
        if($e['操作'] -ceq '废止' -and ($diff.Count -or $concl -ceq '修改后采纳')){throw "$($at)：废止条目只能选「采纳」或「退回」，不能修改内容"}
        if($diff.Count -and $concl -ceq '采纳'){throw "$($at)：已修改「$((@($diff|ForEach-Object col)) -join '」「')」，评审结论请选「修改后采纳」并在「评审意见」中说明；如不想修改，请恢复为工具生成的内容"}
        $it=[pscustomobject]@{key=$k;op=$e['操作'];doc=$e['基线文档'];id=$e['软件需求ID'];chapter=$v['章节号'].Trim();title=$v['需求标题'].Trim();text=$v['新增或变更后内容'].Trim();criterion=$v['验收准则'].Trim();upstream=$upNow;attrs=$attrNow;concl=$concl;who=$who;diff=$diff;note=$v['评审意见'].Trim()}
        if($concl -cne '退回'){
            if(!$it.text){throw "$($at)：「新增或变更后内容」不能为空"}
            if($it.op -cne '废止'){
                if($it.text.StartsWith($ObsoleteMark)){throw "$($at)：需求内容不能以 $ObsoleteMark 开头"}
                $chk=@();if($it.op -ceq '新增' -or $it.text -cne $e['变更前内容'].Trim()){$chk+=$it.text};if($it.op -ceq '新增' -or $it.criterion -cne $e['变更前验收准则'].Trim()){$chk+=$it.criterion}
                foreach($x in $chk){if($x -cmatch $PlaceholderPattern){throw "$($at)：需求内容或验收准则含占位词「$($Matches[0])」，请补全后再合入"}}
                if(!$upNow.Count){throw "$($at)：「上游系统需求」不能为空，软件需求须至少追溯一条系统需求"}
                foreach($u in $upNow){
                    if(!$sysMap.ContainsKey($u)){throw "$($at)：上游系统需求 $u 不在系统需求基线（本软件范围）中"}
                    if($sysMap[$u].obsolete){throw "$($at)：上游系统需求 $u 已废止"}
                }
            }
            if($it.op -ceq '变更'){
                if($it.chapter -cne $e['章节号']){throw "$($at)：变更条目不调整章节，章节号应为 $($e['章节号'])"}
                # 需求标题列为「原标题 → 新标题」（标题未变时为原标题）：只去掉原标题前缀，标题本身含「 → 」时不受影响
                $old=[string](@(Arr $snap.baseline|Where-Object {$_.id -ceq $it.id})[0]).title
                $pre="$old → ";if($old -and $it.title.StartsWith($pre,[StringComparison]::Ordinal)){$it.title=$it.title.Substring($pre.Length).Trim()}
            }elseif($it.op -ceq '新增'){
                $set=@($chOf[$it.doc]);$nc=$res.newCh[$it.doc]
                if($set.Count -and $set -cnotcontains $it.chapter -and !($nc -and $nc.Contains($it.chapter))){throw "$($at)：章节号「$($it.chapter)」不在软件需求基线 $($it.doc) 中，也不是本轮 AI 提议的新章节（需要其他新章节时，请先在需求库的基线中建好章节标题行，再运行 run 生成新一轮）"}
                if(!$set.Count -and $it.chapter){throw "$($at)：软件需求基线 $($it.doc) 没有章节，章节号应留空"}
                if(!$it.title){throw "$($at)：新增条目须填写需求标题"}
                $miss=@($attrs.Keys|Where-Object {$attrs[$_].required -and !$attrNow.Contains($_)})
                if($miss.Count){throw "$($at)：新增条目须在「需求属性」中给出：$($miss -join '、')"}
            }
        }
        $basis=@(foreach($r in $refsOf[$k]){if($sysMap.ContainsKey($r)){$r}elseif($srcMap.ContainsKey($r)){"$($srcMap[$r].file) $($srcMap[$r].locator)"}})|Select-Object -Unique
        $it|Add-Member -NotePropertyName trace -NotePropertyValue ("$($cfg.case)：依据 "+($basis -join '；'))
        $items+=$it
    }
    $miss=@($expect.Keys|Where-Object {!$got.ContainsKey($_)})
    if($miss.Count){throw "CR 表缺少条目：$($miss -join '、')。请保留工具生成的全部行，退回的条目在「评审结论」中选择「退回」。"}

    $acc=@($items|Where-Object {$_.concl -cne '退回'});$back=@($items|Where-Object {$_.concl -ceq '退回'})
    # 追溯缺口按审核后的结果重新计算：退回的条目不生效，修改后采纳的以审核后的上游需求为准
    $upAfter=@{};foreach($b in @(Arr $snap.baseline)){if(!$b.obsolete){$upAfter[$b.id]=@(Arr $b.upstream)}}
    foreach($it in $acc){if($it.op -ceq '废止'){$upAfter.Remove($it.id)}else{$upAfter[$it.id]=@($it.upstream)}}
    $tracedNow=@{};foreach($l in $upAfter.Values){foreach($u in @($l)){$tracedNow[$u]=$true}}
    $gapNow=@(Arr $snap.system|Where-Object {!$_.obsolete -and !$tracedNow.ContainsKey($_.id) -and @($res.na) -cnotcontains $_.id}|ForEach-Object id)
    [void][IO.Directory]::CreateDirectory($out)
    $notes=@();$docRows=@();$chDone=@()
    try{
        foreach($grp in @($acc|Group-Object doc)){
            $d=@($docs.Values|Where-Object {$_.file -ceq $grp.Name})[0]
            $bd=ReadBaseline $d;$rows=$bd.rows
            $setAttrs={param($cells,$av)foreach($n in $bd.attrCols.Keys){$col=$bd.attrCols[$n];if($av.Contains($n)){$cells[$col]=$av[$n]}elseif($cells.Contains($col)){$cells.Remove($col)}}}
            foreach($it in @($grp.Group|Where-Object {$_.op -ceq '变更' -or $_.op -ceq '废止'})){
                $x=@($rows|Where-Object {$_.kind -eq 'req' -and $_.id -ceq $it.id})[0]
                if(!$x){throw "软件需求基线 $($d.file) 中找不到 $($it.id)"}
                if($it.op -ceq '变更'){
                    if($it.title){$x.cells['B']=$it.title}
                    $x.cells['D']=$it.text;$x.cells['E']=$it.criterion;$x.cells['F']=IdList $it.upstream
                    & $setAttrs $x.cells $it.attrs
                }else{
                    # 废止：需求内容加【已废止】前缀，ID 与上游需求保留、不再复用
                    if(!$it.text.StartsWith($ObsoleteMark)){throw "合入失败：废止条目 $($it.id) 的内容应以 $ObsoleteMark 开头"}
                    $x.cells['D']=$it.text
                }
                $x.cells['G']=(@(([string]$x.cells['G']).Trim(),$it.trace)|Where-Object {$_}) -join "`n"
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
                if(@($rows|Where-Object {$_.id -ceq $it.id}).Count){throw "软件需求基线 $($d.file) 中已存在 $($it.id)"}
                $req=-1;$head=-1
                for($i=0;$i -lt $rows.Count;$i++){$x=$rows[$i];if($x.kind -eq 'req' -and $x.chapter -ceq $it.chapter){$req=$i}elseif($x.kind -eq 'heading' -and $x.chapter -ceq $it.chapter){$head=$i}}
                $pos=if($req -ge 0){$req+1}elseif($head -ge 0){$head+1}else{$rows.Count}
                $cells=[ordered]@{A=$it.chapter;B=$it.title;C=$it.id;D=$it.text;E=$it.criterion;F=(IdList $it.upstream);G=$it.trace}
                & $setAttrs $cells $it.attrs
                $rows.Insert($pos,[pscustomobject]@{kind='req';chapter=$it.chapter;id=$it.id;cells=$cells})
            }
            $dst=Join-Path $out $d.file
            $rn=RewriteSheet $d.path $dst $BaseSheet @($rows|ForEach-Object cells)
            foreach($n in @($rn)){$notes+=[string]$n}
            # 自检：新版基线仍符合标准格式，且包含全部采纳条目
            $chk=ReadBaseline @{path=$dst;file=$d.file;modules=$d.modules}
            foreach($it in $grp.Group){$y=@($chk.items|Where-Object {$_.id -ceq $it.id})[0];if(!$y -or $y.text -cne $it.text){throw "合入结果自检失败：$($d.file) 中 $($it.id) 未正确写入"}}
            $docRows+=,@($d.file,@($grp.Group|Where-Object {$_.op -ceq '新增'}).Count,@($grp.Group|Where-Object {$_.op -ceq '变更'}).Count,@($grp.Group|Where-Object {$_.op -ceq '废止'}).Count,@($chk.items).Count)
        }
        $md=@("# 合入说明｜$($cfg.case) $name（SWE.1 软件需求）",'',
            "- 生成时间：$((Get-Date).ToString('yyyy-MM-dd HH:mm'))",
            "- 依据：$(OutName 'CR' $name)（采纳 $(@($items|Where-Object {$_.concl -ceq '采纳'}).Count) 条，修改后采纳 $(@($items|Where-Object {$_.concl -ceq '修改后采纳'}).Count) 条，退回 $($back.Count) 条）",
            "- 系统需求基线：$((@($snap.upstream|ForEach-Object file)) -join '、')（已核对与本轮分析时一致）",
            "- 原软件需求基线：$((@($snap.baselines|ForEach-Object file)) -join '、')（已核对与本轮分析时一致）",'',
            '## 新版软件需求基线','','| 文件 | 新增 | 变更 | 废止 | 合入后需求条数（含已废止） |','|---|---|---|---|---|')
        foreach($x in $docRows){$md+="| $($x[0]) | $($x[1]) | $($x[2]) | $($x[3]) | $($x[4]) |"}
        if(!$docRows.Count){$md+='| （无可合入条目） | | | | |'}
        if($chDone.Count){$md+=@('','## 新建章节','');foreach($x in $chDone){$md+="- $($x[0])：$($x[1]) $($x[2])"}}
        $md+=@('','## 条目','','| 软件需求ID | 操作 | 上游系统需求 | 基线文档 | 章节号 | 评审结论 | 评审人 |','|---|---|---|---|---|---|---|')
        foreach($it in @($items|Sort-Object doc,id)){$md+="| $($it.id) | $($it.op) | $(IdList $it.upstream) | $($it.doc) | $($it.chapter) | $($it.concl) | $($it.who) |"}
        $mod=@($items|Where-Object {$_.concl -ceq '修改后采纳'})
        if($mod.Count){
            $md+=@('','## 评审修改','','以下为评审人对 AI 草案的改动（合入时以改动后的内容为准）：','')
            foreach($it in @($mod|Sort-Object doc,id)){
                $md+="- **$($it.id)**（$($it.key)，$($it.who)）：$($it.note)"
                if(!$it.diff.Count){$md+='  - 未改动表中内容（仅在评审意见中说明）'}
                foreach($d in $it.diff){$md+="  - $($d.col)：「$(MdCell $d.from)」→「$(MdCell $d.to)」"}
            }
        }
        if($res.na.Count){$md+=@('','## 不适用于本软件的系统需求','',"$($res.na -join '、')（理由见 CR 表「追溯」页）")}
        if($gapNow.Count){$md+=@('','## 追溯缺口','',"以下范围内的系统需求在合入后尚无软件需求追溯：$($gapNow -join '、')。请确认是否不适用于本软件，或在后续 CR 中补充。")}
        if($notes.Count){$md+=@('','## 提示','');foreach($n in ($notes|Select-Object -Unique)){$md+="- $n"}}
        $md+=@('','## 下一步','',
            "1. 核对新版软件需求基线：新增条目已按章节号插入对应章节末尾（新建的章节已按章节号插入标题行），变更条目在原行更新，废止条目的需求内容已加 $ObsoleteMark 前缀（ID 保留），「上游需求」列为追溯的系统需求ID，「来源追溯」列已追加本 CR 的依据；项目自定义列和其他工作表原样保留。",
            '2. 用新版文件替换需求库中的原文件。',
            '3. 按项目规定登记新的软件需求基线版本。之后的 CR 将基于新基线分析；软件架构（SWE.2）和软件合格性测试（SWE.6）可依据本合入说明中的条目做增量更新。')
        PutText (Join-Path $out '合入说明.md') (($md -join "`n")+"`n")
    }catch{[IO.Directory]::Delete($out,$true);throw}
    "已生成 $($cfg.case) $name 的合入结果：采纳 $($acc.Count) 条（退回 $($back.Count) 条），新版软件需求基线 $($docRows.Count) 份。"
    foreach($x in $docRows){"  runs\$($cfg.case)\$name\合入\$($x[0])：新增 $($x[1])、变更 $($x[2])$(if($x[3]){"、废止 $($x[3])"})，合入后共 $($x[4]) 条需求"}
    foreach($n in ($notes|Select-Object -Unique)){"  提示：$n"}
    "下一步：核对 合入说明.md 与新版软件需求基线，然后用新版文件替换需求库中的原文件。"
}

# ---------- 命令 ----------
if($Action -eq 'status'){
    $list=@(RunDirs)
    if(!$list.Count){"$($cfg.case)：尚无轮次。运行 .\swe1.ps1 run -Case $($cfg.case) 开始第一轮。";return}
    foreach($d in $list){
        if(IsExported $d.FullName){
            $r=LoadJson (Join-Path $d.FullName 'meta\register.json')
            $s="已完成（$($r.mode)）：CR $(@($r.changes).Count) 条，未决 PR $(@($r.questions).Count) 个"
            if(Test-Path -LiteralPath (Join-Path $d.FullName '合入')){$s+='；已生成合入后的新版基线'}
        }elseif(Test-Path -LiteralPath (Join-Path $d.FullName 'reply.json')){$s="已保存 reply.json，待导入（运行 .\swe1.ps1 run -Case $($cfg.case)）"}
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
        "[$($v['操作'])｜置信度 $($v['AI置信度'])] $($v['软件需求ID']) $($v['需求标题'])（$($v['基线文档']) 章节 $($v['章节号'])）"
        if($v['变更前内容']){"    变更前：$($v['变更前内容'])"}
        "    内容：$($v['新增或变更后内容'])"
        if($v['变更前验收准则'] -and $v['变更前验收准则'] -cne $v['验收准则']){"    原验收：$($v['变更前验收准则'])"}
        "    验收：$($v['验收准则'])"
        "    上游：$($v['上游系统需求'])$(if($v['变更前上游需求'] -and $v['变更前上游需求'] -cne $v['上游系统需求']){"（原 $($v['变更前上游需求'])）"})"
        if($v['需求属性']){"    属性：$($v['需求属性'])"}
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
    return
}
if($Action -eq 'merge'){
    $list=@(RunDirs)
    if(!$Run){if(!$list.Count){throw "$($cfg.case) 尚无轮次"};$Run=$list[-1].Name}
    MergeRound (Join-Path $caseDir $Run)
    return
}
function InputSummary($p){
    $s=$p.snap;$focusN=@(Arr $s.system|Where-Object {$_.focus}).Count
    "$(if($s.mode -ceq '增量'){"增量（SYS.2 CR 表 $(@($s.cr_tables).Count) 份）"}else{'全量核对'})：需分析的系统需求 $focusN 条（范围内共 $(@($s.system).Count) 条）；参考资料 $(@(Arr $s.files|Where-Object {$_.key}).Count) 份共 $(@($s.sources).Count) 段；软件需求基线 $(@($s.baselines).Count) 份共 $(@($s.baseline).Count) 条$(if($p.previous){"；接续 $($p.previous)"})"
}
if($Action -eq 'pack'){
    $p=PackRound
    "已生成 $($cfg.case) $($p.run) 的任务包：$(InputSummary $p)。"
    foreach($w in @($p.snap.warnings)){if($w){"  提示：$w"}}
    "人工方式：把 runs\$($cfg.case)\$($p.run)\task.md 全文发给 AI，返回内容保存为同目录 reply.json，然后再次运行 .\swe1.ps1 run -Case $($cfg.case)（自动导入）。"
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
        "  把 runs\$($cfg.case)\$($p.run)\task.md 全文发给 AI，返回内容保存为同目录 reply.json，然后再次运行 .\swe1.ps1 run -Case $($cfg.case)（自动导入）。"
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
            if($ai.split -eq 'never' -or $groups.Count -lt 2){throw 'AI 输出被截断：输入过长。请改用输出上限更大的模型，或用 upstream.prefixes 缩小本软件的系统需求范围。'}
            'AI 输出被截断，改为按软件需求基线文档分组处理…';$split=$true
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
            if($r.truncated){throw "第 $i 组的 AI 输出仍被截断：请用 upstream.prefixes 缩小范围，或把系统需求变化拆成多个 CR 分别处理。"}
            $results+=@{reply=$r.reply;group=$g};$models+=$r.model;$repairs+=$r.repairs
        }
        $reply=MergeReplies $p $results
    }
    try{$res=BuildOutputs $p.snap $reply $null}catch{
        PutText (Join-Path $p.rd 'ai\merged.json') (JsonText $reply)
        throw "合并后的结果未通过校验：$($_.Exception.Message)`n合并结果见 runs\$($cfg.case)\$($p.run)\ai\merged.json：可人工修正后另存为同轮目录下的 reply.json 再运行 .\swe1.ps1 export -Case $($cfg.case)；或直接再次运行 run 重新执行。"
    }
    PutText (Join-Path $p.rd 'reply.json') (JsonText $reply)
    $model=(@($models|Where-Object {$_}|Select-Object -Unique) -join '、');if(!$model){$model=$ai.model}
    $how="AI 接口自动生成（模型 $model$(if($split){"，按 $($groups.Count) 组软件需求基线文档分组"})$(if($repairs){"，自动修正 $repairs 次"})）"
    WriteOutputs $p.rd $p.snap $reply $res $how
    return
}

# export：人工方式导入 AI 回复
$list=@(RunDirs)
if(!$Run){if(!$list.Count){throw "尚无可导出的轮次，请先运行 .\swe1.ps1 run -Case $($cfg.case)"};$Run=$list[-1].Name}
ExportRound (Join-Path $caseDir $Run)
