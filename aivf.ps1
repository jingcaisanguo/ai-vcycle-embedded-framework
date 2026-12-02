[CmdletBinding()]
param(
    [Parameter(Mandatory,Position=0)][ValidateSet('init','status','exceptions','trace','advance','run','pack','export','show','merge','publish','report','import-results')][string]$Action,
    [string]$Workspace,
    [ValidateSet('SYS2','SYS3','SWE1','SWE2','SWE3','SWE4','SWE5','SWE6','SYS4','SYS5')][string]$Step,
    [ValidatePattern('^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$')][string]$Case,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Run,
    [string]$Id,[string]$Results,[string]$Version,[string]$Tester,[string]$Date,[switch]$Apply
)
$ErrorActionPreference='Stop'
if($PSVersionTable.PSEdition -eq 'Core'){
    $args51=@('-NoProfile','-ExecutionPolicy','Bypass','-File',$PSCommandPath)
    foreach($p in $PSBoundParameters.GetEnumerator()){
        if($p.Value -is [switch]){if($p.Value){$args51+="-$($p.Key)"}}else{$args51+=@("-$($p.Key)",[string]$p.Value)}
    }
    & (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') @args51
    if($LASTEXITCODE){throw "执行失败（退出码 $LASTEXITCODE）"}
    return
}
$kit=$PSScriptRoot;$common=Join-Path $kit 'common'
if($Step){$Step=$Step.ToUpperInvariant()}
. (Join-Path $common 'OfficeXml.ps1')
. (Join-Path $common 'StepCore.ps1')
. (Join-Path $common 'Sources.ps1')
$ObsoleteMark='【已废止】'
$specs=@(Get-ChildItem -LiteralPath (Join-Path $common 'steps') -Filter '*.json' -File|ForEach-Object {LoadJson $_.FullName}|Sort-Object dir)
$work=if($Workspace){FullPath $Workspace (Get-Location).Path}else{$kit}
$spec=if($Step){@($specs|Where-Object code -eq $Step)[0]}
if($Apply -and $Action -ne 'publish'){throw '-Apply 仅用于 publish'}

if($Action -eq 'init'){
    if(!$Workspace -or (Test-Path -LiteralPath $work)){throw 'init 需要尚不存在的外置工作区目录；不覆盖现有文件'}
    if($work.StartsWith($kit.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)){throw '请把项目工作区放在工具仓库之外'}
    $stage=Join-Path (Split-Path $work) ('.aivf-init-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($stage)
    try{
        $settings=(LoadJson (Join-Path $kit '03_SWE1_REQ\config\project.json')).ai
        $settings.api_key_env='AIVF_AI_KEY'
        PutText (Join-Path $stage 'project.json') (JsonText ([ordered]@{project='';variant='';baseline_version='';software='';ai_environment='';ai=$settings;task_context='auto';review_reuse=$false}))
        foreach($s in $specs){
            if($Step -and $s.code -ne $Step){continue}
            $toolDir=Join-Path $kit $s.dir;$data=Join-Path $stage $s.dir
            foreach($sub in 'config\cases','input','baseline','prompts\project'){[void][IO.Directory]::CreateDirectory((Join-Path $data $sub))}
            $cfg=LoadJson (Join-Path $toolDir 'config\project.json')
            foreach($n in 'project','variant','baseline_version','software','ai_environment','ai'){$cfg.PSObject.Properties.Remove($n)}
            $cfg.baseline_dir='baseline'
            if($s.upstream){
                [void][IO.Directory]::CreateDirectory((Join-Path $data 'references'))
                $cfg.upstream.dir="..\$((StepSpec $s.upstream.format).dir)\baseline"
            }
            PutText (Join-Path $data 'config\project.json') (JsonText $cfg)
            foreach($name in @($cfg.modules|ForEach-Object baseline_file|Select-Object -Unique)){
                [IO.File]::Copy((Join-Path $toolDir "templates\$($s.baseline_template)"),(Join-Path $data "baseline\$name"))
            }
        }
        [IO.Directory]::Move($stage,$work)
    }finally{if([IO.Directory]::Exists($stage)){[IO.Directory]::Delete($stage,$true)}}
    "已创建工作区 $work。填写共享 project.json，在步骤目录接入项目基线；未调用 AI，未发布任何基线。"
    return
}
if(!(Test-Path -LiteralPath $work -PathType Container)){throw "找不到工作区：$work"}
if($Action -in 'status','exceptions','trace','advance'){
    if($Action -ne 'trace' -and !$Case){throw "$Action 需要 -Case CR-编号"}
    if($Run){throw "$Action 不接受 -Run（status 显示最新轮，trace 读取项目基线）"}
    . (Join-Path $common 'ProjectView.ps1')
    if($Action -eq 'advance'){
        if(!$Workspace){throw 'advance 需要显式指定 -Workspace'}
        InvokeCaseAdvance $work $specs $Step $Case $kit
    }elseif($Action -eq 'status'){GetCaseStatus $work $specs $Step $Case}
    elseif($Action -eq 'exceptions'){GetCaseExceptions $work $specs $Step $Case}
    else{GetProjectTrace $work $specs $Step $Id $Workspace $Case}
    return
}
if(!$spec -or !$Case){throw "$Action 需要 -Step 和 -Case"}
if($Action -eq 'publish'){
    if(!$Workspace -or $Run){throw 'publish 需要显式指定 -Workspace，只发布最新已合入轮次'}
    . (Join-Path $common 'Release.ps1')
    PublishBaseline $work $spec $Case -Apply:$Apply
    return
}
if($Action -in 'report','import-results' -and $spec.kind -ne 'test'){throw "$($spec.step) 不是测试步骤"}
if($Action -eq 'import-results'){
    . (Join-Path $common 'TestResults.ps1')
    ImportTestResults (Join-Path $work $spec.dir) $spec $Case $Run $Results $Version $Tester $Date
    return
}
$options=@{Action=$Action;Case=$Case}
if($Workspace){$options.Workspace=$work};if($Run){$options.Run=$Run}
& (Join-Path (Join-Path $kit $spec.dir) $spec.script) @options
