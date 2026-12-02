[CmdletBinding()]
param(
    [Parameter(Mandatory,Position=0)][ValidateSet('run','pack','export','merge','show','status')][string]$Action,
    [ValidatePattern('^CR-[A-Za-z0-9][A-Za-z0-9_-]{0,55}$')][string]$Case,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Run,
    [ValidatePattern('^r[0-9]{2,4}$')][string]$Previous,
    [string]$Workspace
)
# SYS.3 系统架构设计：依据 SYS.2 合入后的系统需求基线和 SYS.2 的 CR 表，起草系统架构条目（系统元素、接口、动态行为及需求分配）的 CR／PR 表，审核后合入新版系统架构基线。
# 处理逻辑在仓库根目录的 common\VStep.ps1（各步骤共用），本步骤的字段与规则见 common\steps\SYS3.json 和 prompts\common\sys3.md。
$ErrorActionPreference='Stop'
$engine=Join-Path (Split-Path $PSScriptRoot -Parent) 'common\VStep.ps1'
if(!(Test-Path -LiteralPath $engine)){throw "找不到共用工具 $engine。复制本步骤目录时，请连同仓库根目录下的 common 目录一起复制（与步骤目录同级）。"}
& $engine -Step SYS3 -StepRoot $PSScriptRoot @PSBoundParameters