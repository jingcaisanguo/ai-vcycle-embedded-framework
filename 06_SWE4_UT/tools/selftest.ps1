[CmdletBinding()]
param()
# 自检：在临时目录中重放本步骤的示例并检查各项校验、合入与模拟 AI 接口（不修改当前工程，不访问外网）。逻辑见仓库根目录 common\tests\StepSelftest.ps1。
$ErrorActionPreference='Stop'
$t=Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'common\tests\StepSelftest.ps1'
if(!(Test-Path -LiteralPath $t)){throw "找不到共用自检脚本 $t。复制本步骤目录时，请连同仓库根目录下的 common 目录一起复制（与步骤目录同级）。"}
& $t -StepRoot (Split-Path $PSScriptRoot -Parent)