# common：各步骤共用的工具

| 文件 | 用途 |
|---|---|
| `OfficeXml.ps1` | 读写 Excel／Word（不需要安装 Office）、JSON、哈希等基础函数 |
| `Inputs.ps1` | 读取各种格式的资料（Word、Excel、CSV、文本、PDF 等）并切分为带编号的段落 |
| `AiClient.ps1` | 调用 OpenAI 兼容的大模型接口（重试、代理、鉴权） |
| `StepCore.ps1`、`Sources.ps1` | 共用配置、CR／PR 表与续轮对照；标准基线读取、双版本差异、任务视图和来源校验 |
| `Release.ps1`、`ProjectView.ps1`、`TestResults.ps1` | 已审核成果的发布清单与安全交接、状态／推进／追溯、JUnit 执行结果导入 |
| `Engineering.ps1` | 读取按 CR 冻结的接口、单元实现与判定点；结合实际构建、端点和附件计算工程证据结论 |
| `VStep.ps1` | 通用步骤引擎：SYS.3、SWE.2–SWE.6、SYS.4、SYS.5 的全部处理逻辑 |
| `steps/<代码>.json` | 步骤定义：每个步骤的条目字段、上游、关联等；SYS2、SWE1 只定义其基线与 CR 表的格式，供下游读取 |
| `prompts/vstep.md` | 通用引擎步骤共用的 AI 规则（含 `{{step}}` 等占位符，由引擎替换） |
| `tests/StepSelftest.ps1` | 通用引擎步骤的自检（各步骤 `tools/selftest.ps1` 调用） |
| `tests/RebuildExample.ps1` | 按当前工具重新生成某步骤示例的运行记录 |
| `tests/WorkflowSelftest.ps1` | 在独立工作区从外部系统需求和架构分配跑到发布时间点、下游用例、JUnit 和测试报告 |
| `tests/SWEAuditSelftest.ps1` | 审核反例、仅接口／标定变更、排除审核、构建和逐点证据的隔离验收 |

SYS.2、SWE.1 保留原 AI 回复和专用 Excel 格式，与通用引擎共用配置、评审、发布等实现；SWE.1 也共用上游基线读取与任务索引。新项目可直接使用根入口和[外置数据工作区](../docs/02-项目工作区.md)，不必复制工具。

## 通用引擎的工作方式

各步骤目录下的启动脚本（如 `08_SWE6_VT/swe6.ps1`）只做一件事：`& ..\common\VStep.ps1 -Step SWE6 -StepRoot <步骤目录> <动作参数>`。引擎读取 `steps/SWE6.json` 和步骤目录下的 `config/project.json`，完成：

1. **打包**：读取上游基线（及关联基线）、本步骤基线、上游 CR 表（`input/<CR>/` 中按列名识别，或按 `cr_dir` 自动查找），确定需处理的上游条目（增量、关联变化或全量），拼接通用规则、步骤规则、字段说明、项目提示词和输入数据，生成 `task.md`。
2. **校验与导出**：按步骤定义校验 AI 回复（覆盖、依据、追溯、字段适用与取值、引用、未变化条目、占位词、废止与不适用一致性、PR 延续），分配 ID，生成 CR 表（概览、CR、追溯）和 PR 表。
3. **合入**：读取审核后的 CR 表，校验后生成新版基线和合入说明；测试类步骤另生成测试结果记录表。
4. **报告**（测试类）：按填写后的测试结果记录表统计执行情况和上游覆盖。

## 步骤定义（steps/<代码>.json）

| 键 | 说明 |
|---|---|
| `code`、`step`、`title` | 步骤代码（如 SWE6）、ASPICE 步骤号、名称 |
| `dir`、`script`、`skill`、`version` | 步骤目录、启动脚本名、Copilot 技能名、工具版本（写入快照；回复格式或 CR 表格式变化时递增，旧轮次不能直接导入或合入） |
| `kind` | `design` 或 `test`；`test` 时合入生成测试结果记录表并支持 `report` |
| `item`、`sheet`、`baseline_template` | 条目名称（如「合格性测试用例」）、基线工作表名、基线模板文件名 |
| `id_col`、`cr_id_col`、`up_col` | ID 列名、CR 表中的 ID 列名（下游按它识别本步骤的 CR 表）、追溯列名 |
| `type_field` | 类型字段名（有多种条目时，如「类型」）；字段的 `types` 依此判断适用范围 |
| `fields` | 字段列表：`name` 列名；`values` 默认取值；`configurable` 项目可在 `field_values` 中调整取值；`types` 适用的类型；`required` 必填；`main` 主要内容列（废止时加前缀）；`lint` 检查模糊用语；`ref` 引用其他条目（`types` 被引用条目的类型，`multi` 可多个）；`width` 列宽；`hint` 给 AI 和文档的说明 |
| `upstream` | `format` 上游步骤代码；`name` 上游条目名称；`types` 只追溯、只处理这些类型的上游条目；`required` 每个条目是否必须追溯上游 |
| `context` | 关联基线（可选）：`format`、`name` |
| `example` | 回复格式示例中的内容 |

基线固定列由定义生成：章节号、标题、`id_col`、各字段、`up_col`、来源追溯；CR 表、测试结果记录表的列也由定义生成。

## 增加或修改一个步骤

1. 在 `steps/` 中新增或修改定义；步骤需要被下游读取时，下游定义的 `upstream.format`／`context.format` 指向它。
2. 新步骤：在仓库根目录建步骤目录，放入启动脚本（参照现有步骤，只改 `-Step` 代码和动作列表）、`config/project.json`、`prompts/common/<代码>.md`（步骤规则）、`prompts/project/`、`input/README.md`、`docs/README.md`、`tools/selftest.ps1`（与其他步骤相同），以及 `.github/skills/<技能名>/SKILL.md`。
3. 生成模板：`powershell -File common\VStep.ps1 -Step <代码> -StepRoot <步骤目录> -Action templates`。
4. 准备示例 `examples/灯光雨刮示例/`（config、upstream、baseline、input、prompts/project），运行 `tests\RebuildExample.ps1 -StepDir <步骤目录> -Seed <种子目录>` 生成运行记录；之后修改工具时不带 `-Seed` 重新生成即可（沿用示例中已有的回复、答复、评审与测试结果）。
5. 运行该步骤的 `tools\selftest.ps1`；GitHub Actions 会对所有含 `tools/selftest.ps1` 的步骤运行自检。

## 注意

- 只使用 Windows PowerShell 5.1 自带的功能；脚本文件为 UTF-8 带 BOM。
- PowerShell 变量名不区分大小写：`$F` 与 `$f`、`$Vals` 与 `$vals` 是同一个变量，新增代码时避免同名。
- 规则类内容（AI 规则）只在 `prompts/` 中维护；技能文件只说明怎么操作工具。
