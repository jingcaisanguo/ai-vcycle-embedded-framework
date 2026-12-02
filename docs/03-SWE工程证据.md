# SWE 工程交接：从影响范围到可核对的证据

[项目工作区](02-项目工作区.md) · [各步骤入口](../README.md#步骤目录)

不增加第二套审批流程。原有基线、CR 表、执行表的列不变；工程配置与证据由项目工具生成，AI 不能从示例补造。没有工程清单时仍可使用原流程，报告只声明**本 CR 用例执行和 ID 关联**，不能证明代码结构覆盖、集成组成或全部需求判据已满足。

## 1. 人先看什么

```powershell
.\aivf.ps1 exceptions -Workspace $w -Case CR-012
.\aivf.ps1 exceptions -Workspace $w -Step SWE1 -Case CR-012
```

这是只读清单，列出澄清问题、需要上游裁决的反馈、重点审核行、已引用修订原文关闭的问题、已发布条目的过期追溯，以及待补的测试证据。到 `location` 指向的轮次或工作簿处理，不在清单中重复签署。

- **资料关闭问题**：无实名答复时，任务中的 `revised_clauses` 列出本问题可能相关的改动。AI 须在 `resolved.refs` 引用条款，并在 `quote` 摘录能作答的改动原文；没有直接依据则保留问题。工具核对定位、文本和差异，不代替负责人判断语义。独立新附件可注明原 PR 编号或关联需求 ID；无法可靠定位时由负责人实名答复。归档后不要替改原答复。
- **审核例外**：出现排除或可能失去覆盖的高风险需求时，CR 工作簿增加「例外审核」页。对实际需要确认的行填写「范围外／替代验证／待验证」、依据或跟踪单、确认人。高风险包括业务属性标明 ASIL A–D 的条目及工程清单的 `risk_ids`；仍有有效追溯的高风险行不重复签。只有“普通已覆盖”、没有变更和风险例外时不要求制造签名。替代验证要指向项目可查的分析／评审记录，不算动态测试通过；“待验证”不能出通过报告。
- **交接版本**：`trace.current` 比较当前配置读取的上游文件；`trace.state` 对照下游**正式发布时**的已审条目及上游快照。当前文件一致但上游已变，仍提示待复核。旧例、外部手工发布或没有条目级发布凭据时显示缺少依据，不追认旧签名。

升级时保留旧轮、已有正式基线和教学归档；旧任务须重新打包，旧的未发布候选不通过新版自动发布。历史报告可读，不能仅通过换一个版本标签就升级为新版验证结论。

## 2. 每个 CR 的工程输入

在数据步骤目录的 `config\cases\<CR编号>.engineering.json` 提供 UTF-8 JSON（每步一份，只放自己需要的字段）。`build` 是本次工程输入和执行结果共同使用的不可混用标识，建议用 CI 构建号或提交加构建号；`risk_ids` 可列本步需要特殊审核的上游 ID。工程清单随本轮配置冻结，改动后重新打包和审核。

| 步骤 | 可选工程输入 | 对工作流的作用 |
|---|---|---|
| SWE.1 | `risk_ids`、已有 SYS.3 软件分配、可选的软件架构骨架参考资料 | 首次把项目已有的候选骨架放入 `references`，作为起草参考而非正式分配。问题可用 `feedback_to` 指向 SYS2／SYS3 或向 SWE2 咨询可行性；SWE.2 可反馈 SWE1，SWE.3 可反馈 SWE1／SWE2。所有反馈仍在原 PR 中处理，不改写上游基线、不自动形成循环。 |
| SWE.2 | `interfaces` | 冻结契约来源、版本、写者／读者、触发、有效性、超时，可用 `ENG-IF:<id>` 引用；冲突时提交澄清，不凭优先级覆盖上游。 |
| SWE.3 | `interfaces`、`implementations` | 接口变更从新旧提供方、使用方触发组件／单元核对，并不把接口变为单元的直接上游。仅有手工 CR 且没有变更前端点时需补旧版。单元 ID 可关联一个或多个函数、Runnable、回调、生成符号或标定文件。 |
| SWE.4 | `implementations`、`changed_files`、`points`、`coverage_gate` | CI 提供本构建的映射和有影响的代码／标定文件；即使没有设计 CR，也按命中的单元选用例。未映射的变更文件报错，不能算无影响。结构覆盖目标由项目规定，不设通用数值。 |
| SWE.5 | `interfaces` | 测试组成与批准的契约对照。直接边界可以是接口或动态行为；写者／读者用正式架构组件 ID。每条执行用例的每个被测边界都要有对应观测，外围设备可以用桩，被测端点不能被桩替代。 |
| SWE.6 | `points` | 对每条需动态验证的软件需求，分别列出关键验收点。可以是一条用例的多个点；实际观测与判定结论分点记录。排除和替代验证走例外审核，而不是编一个通过用例。 |

**SWE.4 输入示例**（名称、路径、目标值仅作格式示意）：

```json
{
  "build": "BCM-17",
  "implementations": [
    {"unit":"DD_LAMP_002","file":"cal/lamp.cfg","symbol":"LampExt_OpenDiag","kind":"标定"}
  ],
  "changed_files":["cal/lamp.cfg"],
  "coverage_gate":{"metric":"branch","target":85},
  "points":[{"id":"OPEN-19","upstream":"DD_LAMP_002","criterion":"开路连续调用19次仍不置位","testcase":"UT_LAMP_002"}]
}
```

`changed_files` 与映射中的 `file` 按同一份项目相对路径清单精确匹配；不读取源码内容，不运行代码生成或测试。`testcase` 可以是已有用例 ID，或本次新增用例的稳定草案键；合入时解析为最终采纳的用例 ID。没有执行用例承接的判定点不能直接合入。SWE.6 使用同一 `points` 结构，但 `upstream` 是软件需求 ID。

**SWE.5 输入示例**：

```json
{"build":"BCM-17","interfaces":[{"id":"SWA_WIPE_008","writer":"SWA_WIPE_002","readers":["SWA_WIPE_001"],"trigger":"10 ms","validity":"按项目接口清单中的有效状态判定","timeout":"按接口清单条款 I-17 的超时规定","source":"BCM-IF/I-17","version":"V2"}]}
```

在 SWE.3／SWE.5 使用时，契约与已批准的软件架构校验，不能靠修改工程输入改变接口方向。项目没有规定有效性或失效行为时，应先澄清，不把示例文字当约定。

## 3. CI 返回什么

保留原始 JUnit XML，`testcase.name` 使用最终用例 ID。由流水线传入实际 `-Version`、`-Date` 和 `-Tester`。工程附件交到**数据工作区本轮** `runs\<CR>\rNN\工程证据\`，清单名 `manifest.json`；`artifact` 须指向目录内非空的原始文件，不能拿清单自身作证。工具记录文件内容指纹；替换附件或执行表后，须重新生成报告。它校验关联与一致性，不替代对日志、标定或覆盖率工具的专业判读。

```json
{
  "build":"BCM-17",
  "coverage":{"metric":"branch","actual":87.5,"artifact":"coverage-summary.json"},
  "points":[{"id":"OPEN-19","testcase":"UT_LAMP_002","observation":"第19次调用后故障标志仍为0","outcome":"通过","artifact":"unit-log.txt"}]
}
```

SWE.4 分别报告设计判定点、指定构建执行和结构覆盖。SWE.6 使用 `points`（`outcome` 可为通过／失败／阻塞／未执行）：缺点、缺指定构建或只有需求 ID 不足以通过；判定点失败优先于 JUnit 行“通过”。SWE.5 使用下列明细，分别声明在哪施加、在哪观测、哪些是真组件：

```json
{"build":"BCM-17","integrations":[{"testcase":"IT_WIPE_004","boundary":"SWA_WIPE_008","real":["SWA_WIPE_002","SWA_WIPE_001"],"stubs":["IO模拟器"],"stimulus":"洗涤控制输入端","observe":"雨刮控制接收端与电机请求","artifact":"integration-log.txt"}]}
```

上例只演示一个边界，不代表已覆盖整份执行表。保持旧项目兼容：没有工程清单的旧流程仍能报告“本 CR 的用例执行通过”；要把它用作构建、集成或逐验收点的工程证明，应先接入对应清单及真实产物。

例如由测试平台在工具仓库根目录执行以下命令；环境变量由平台设置，不从示例推断。先交付原始日志和工程证据清单，再汇总报告：

```powershell
$run = @{ Workspace=$env:AIVF_WORKSPACE; Step='SWE4'; Case=$env:AIVF_CR }
.\aivf.ps1 import-results @run -Results $env:JUNIT_XML -Version $env:PRODUCT_BUILD -Date $env:TEST_DATE -Tester $env:TEST_RUNNER
.\aivf.ps1 report @run
.\aivf.ps1 exceptions -Workspace $env:AIVF_WORKSPACE -Case $env:AIVF_CR
```

## 4. 用两条历史 CR 试点

| 试点 | 对照项目原记录 | 通过条件 |
|---|---|---|
| 只改接口周期／端点 | 提供两版完整软件架构或已审 CR。记录旧、新提供方／使用方、实际受影响单元及未涉及模块 | 应核对的端点均出现，不强制产生设计改动；无关模块不进入主要分析范围 |
| 只改代码／标定 | 从同一真实构建导出变更清单、单元映射、执行日志和覆盖摘要；与原回归选择对照 | 应回归的用例未漏选，构建不同、关键观测缺失、错误跳过数或被测端点是桩时不出现假通过 |

每条记录人工基准、AI 命中／漏项／额外项、是否假通过，以及审核者**实际花费的分钟数**。工程仓库只提供[可重复的合成验收](../common/tests/SWEAuditSelftest.ps1)；它不是客户项目、真实台架或模型质量试验。只有在项目授权的数据环境里才能补齐这些实测指标。
