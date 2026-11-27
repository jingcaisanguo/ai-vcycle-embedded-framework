# 08 在 VS Code 中使用 Copilot 智能体

把工程放进 VS Code，用 GitHub Copilot 的智能体模式（Agent）来运行，是本工程最常用的方式：用对话说明要做什么，智能体调用 `sys2.ps1` 完成读取、分析、校验和生成表格，人只回答 PR、审核结果。

## 1. 技能（Skill）与提示词的关系

| | 通用提示词 | 技能（Skill） |
|---|---|---|
| 文件 | `prompts/common/sys2.md`、`reply-format.json` | `.github/skills/sys2-req/SKILL.md` |
| 内容 | **拆解规则**：怎么比对基线、怎么拆需求、何时提 PR、回复格式 | **操作方法**：智能体何时使用本工程、按什么顺序运行哪些命令、哪些事不能替人做 |
| 使用者 | 大模型（由脚本拼进每轮的 `task.md`） | VS Code 中的 Copilot 智能体 |

规则只写在通用提示词中，技能文件不重复规则，只说明怎么调用工具。修改拆解规则时只改提示词，两者不会互相矛盾。

## 2. 启用

- **技能位置**：`01_SYS2_REQ/.github/skills/sys2-req/SKILL.md`。VS Code 从**工作区根目录**下的 `.github/skills/` 加载项目技能。
  - 用 VS Code 直接打开 `01_SYS2_REQ` 文件夹时，自动生效；
  - 打开的是上级目录（如整个 `VModel-Kit` 或项目仓库）时，把 `.github/skills/sys2-req/` 整个目录复制到工作区根目录的 `.github/skills/` 下。技能会在工作区中查找含 `sys2.ps1` 的工程目录，有多个时会先问你。
- **确认已加载**：在 Copilot Chat 中切换到 Agent 模式，输入 `/`，列表中出现 `sys2-req` 即可。也可以运行命令「Chat: Open Customizations」，在 Skills 页查看。
- **配置**：`config/project.json` 中的 `ai.mode` 保持 `manual` 即可，此时由 Copilot 智能体担任 AI，使用的是你在 Copilot 中选择的模型。若另外配置了大模型接口（`api`），智能体会直接运行 `run`，由脚本调用接口。

## 3. 怎么用

在 Copilot Chat（Agent 模式）中直接说，或用 `/sys2-req` 调用：

| 你说 | 智能体做什么 |
|---|---|
| `/sys2-req CR-012 分析` 或「用客户资料分析 CR-012」 | 运行 `run` 生成任务 → 阅读 `task.md` 按规则分析 → 写入 `reply.json` → 再次运行 `run` 校验导入（不通过时按报错修正）→ 用 `show` 汇报结果 |
| 「CR-012 的结果怎么样」 | 运行 `show`，汇报 CR 条数、置信度、建议先审的条目、未决 PR |
| 「PR 已经答复了，继续 CR-012」 | 进入下一轮，带上 PR 表中的答复重新分析 |
| 「CR-012 审核完了，合入」 | 运行 `merge`，告诉你新版基线的位置；被拒绝时说明原因 |

智能体**不会**替项目方回答 PR、替评审人填写评审结论，也不会修改需求库中的基线文件。PR 答复和评审结论请在 Excel 中填写（需要留痕）。

## 4. 注意事项

- **资料合规**：客户资料会提交给 Copilot 当前使用的模型，请确认符合公司对 AI 使用的规定。
- **输入规模**：智能体需要完整读完 `task.md`。资料很多时，建议按功能拆成多个 CR，或配置大模型接口（`ai.mode=api`，可自动分组）。
- **脚本执行策略**：若终端提示禁止运行脚本，智能体会改用只对本次进程生效的 `powershell -ExecutionPolicy Bypass -File .\sys2.ps1 …`；公司另有规定时从其规定。
- **确认命令**：智能体运行终端命令前，VS Code 可能请你确认，按提示允许即可。
- **结果以文件为准**：智能体的汇报是摘要，审核请打开 `runs/<CR>/rNN/` 中的 CR 表、PR 表。
