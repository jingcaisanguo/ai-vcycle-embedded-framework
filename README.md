# AI 接入 V 模型开发流程通用工程（AIVF）

面向汽车电子嵌入式软件（如 ZCU 域控的 BSW／中间层／应用）的通用工程：把 V 模型的每一步做成一个可以单独接入 AI 的目录，项目复制后填好配置即可使用。

设计原则：**输入宽进，过程和结果固化**。客户资料等外部输入尽量都能读；中间过程和输出格式全部固定，由脚本检查。AI 负责理解、起草和提问，脚本负责确定性的处理（读取、比对、追溯检查、ID 分配、生成表格、合入、统计），**人只做两件事：回答 AI 提出的问题（PR）和最终审核**（以及基线发布、测试执行等必须由人负责的动作）。

## 步骤目录

| 目录 | V 模型步骤 | 上游 → 输出 |
|---|---|---|
| [01_SYS2_REQ](01_SYS2_REQ/docs/README.md) | SYS.2 系统需求分析 | 客户资料 → 系统需求基线 |
| [02_SYS3_ARCH](02_SYS3_ARCH/docs/README.md) | SYS.3 系统架构设计 | 系统需求 → 系统元素、接口、动态行为与需求分配 |
| [03_SWE1_REQ](03_SWE1_REQ/docs/README.md) | SWE.1 软件需求分析 | 系统需求（可结合 SYS.3 的软件分配）→ 软件需求基线 |
| [04_SWE2_ARCH](04_SWE2_ARCH/docs/README.md) | SWE.2 软件架构设计 | 软件需求 → 软件组件、接口、动态行为与需求分配 |
| [05_SWE3_DD](05_SWE3_DD/docs/README.md) | SWE.3 软件详细设计 | 软件架构（＋软件需求的关联变化）→ 软件单元设计，供编码 |
| [06_SWE4_UT](06_SWE4_UT/docs/README.md) | SWE.4 软件单元验证 | 详细设计 → 单元测试规范、测试报告 |
| [07_SWE5_IT](07_SWE5_IT/docs/README.md) | SWE.5 软件集成测试 | 软件架构（＋软件需求的关联变化）→ 集成测试规范、测试报告 |
| [08_SWE6_VT](08_SWE6_VT/docs/README.md) | SWE.6 软件合格性测试 | 软件需求 → 合格性测试规范、测试报告 |
| [09_SYS4_IT](09_SYS4_IT/docs/README.md) | SYS.4 系统集成测试 | 系统架构（＋系统需求的关联变化）→ 系统集成测试规范、测试报告 |
| [10_SYS5_VT](10_SYS5_VT/docs/README.md) | SYS.5 系统合格性测试 | 系统需求 → 系统合格性测试规范、测试报告 |

各步骤的关系、增量与关联变化、项目初期的建立顺序、人的职责见 [总体方法论](docs/00-总体方法论.md)；SYS.3 至 SYS.5 的通用操作见 [通用操作](docs/01-通用操作.md)。

## 快速开始

**新项目推荐外置工作区**：工具仓库可只读使用，十步共用项目配置，每个 CR 有自己的输入和范围。先运行 `.\aivf.ps1 init -Workspace D:\Projects\ZCU-BCM`，填好配置后用 `advance` 推进、`status` 查看哪里需要人处理。系统组只交两版需求 Excel、用 SYS.3 约束 SWE.1、评审延续、显式发布、全链反查和 JUnit 导入见 [项目工作区操作](docs/02-项目工作区.md)。VS Code 可用 `/aivf-flow`。

**原有步骤目录继续可用**，表头、回复格式和命令不变：

1. 克隆仓库，用 VS Code 打开**仓库根目录**。
2. 按各步骤的说明填写 `config/project.json`（项目信息、上游与本步骤基线的位置、模块与 ID 前缀），在步骤目录运行 `.\tools\selftest.ps1` 确认「自检通过」。
3. 在 Copilot Chat 的 Agent 模式中输入技能命令，例如 `/sys2-req CR-012 分析`；也可以在 PowerShell 中运行步骤脚本，如 `.\01_SYS2_REQ\sys2.ps1 run -Case CR-012`。
4. 按提示答复 PR、审核 CR 表，运行 `merge` 生成新版基线，替换项目库中的文件后，下游步骤用同一 CR 编号继续。

## 一个 CR 走完 V 模型

```text
客户资料 ─► SYS.2 ─┬─► SYS.3 ──────────────────────► SYS.4
                   ├─► SWE.1 ─┬─► SWE.2 ─┬─► SWE.3 ─► SWE.4
                   │          │          └─► SWE.5
                   │          └─► SWE.6
                   └─► SYS.5
```

- 每一步：`run`（AI 起草 CR／PR 表）→ 答复 PR 后续跑 → 审核 → `merge` → 替换项目库中的基线；测试类步骤另有测试结果记录表和 `report` 测试报告。
- 下游配置中的 `upstream.cr_dir` 指向上游步骤的 `runs` 目录，下游运行同一 CR 编号时自动找到上游已合入的 CR 表，只处理变化的部分（增量）；软件需求变了而架构没变时，SWE.3、SWE.5 等通过「关联变化」一并核对。
- 项目初期没有基线时，以全量方式按 SYS.2 → SYS.3 → SWE.1 → SWE.2（软件架构骨架）→ SWE.3 的顺序建立，测试规范可并行起草。

## 仓库结构

```text
.github/
├─ skills/             VS Code Copilot 智能体技能（每个步骤一个，打开仓库根目录时自动加载）
└─ workflows/          自动运行全部步骤的自检
common/                共用工具：Office 读写、资料读取、AI 接口、通用步骤引擎（SYS.3 至 SYS.5）
docs/                  总体方法论、通用操作
01_SYS2_REQ/ … 10_SYS5_VT/
```

- 运行环境：Windows PowerShell 5.1（Windows 自带）。读写 Office 文件不需要安装 Office；只有读取 `.doc`／`.xls`／`.rtf` 等旧格式和 PDF 时才用到本机 Office。
- 步骤目录依赖与它同级的 `common/` 目录，复制步骤时须一并复制。
- 项目数据（各步骤的 `runs/`、`input/` 下的资料）默认不提交，见 `.gitignore`。
- 每个步骤带自检脚本（`tools/selftest.ps1`）和完整示例（`examples/灯光雨刮示例/`，同一个灯光雨刮变更 CR-DEMO-01 贯穿全部步骤）；提交前请运行自检，推送后 GitHub Actions 也会自动运行。
- 最终输出均为 Excel 等通用文件；之后转存到项目使用的何种工具，由项目自行决定。

## 贡献

- 分支命名：`AIVF-<数字>`，每个分支对应一项修改，合入 `main` 前请确保自检通过。
- 规则类内容（如 AI 规则）只在 `prompts/` 中维护；技能文件只描述怎么使用工具，不复制规则。维护说明见 [common/README.md](common/README.md)。

许可证见 [LICENSE](LICENSE)。