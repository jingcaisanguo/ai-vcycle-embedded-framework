# AI 接入 V 模型开发流程通用工程（AIVF）

面向汽车电子嵌入式软件（如 ZCU 域控的 BSW／中间层／应用）的通用工程：把 V 模型的每一步做成一个可单独接入 AI 的目录，项目复制后填好配置即可使用。

设计原则：**输入宽进，过程和结果固化**。客户资料等外部输入尽量都能读；中间过程和输出格式全部固定，由脚本检查；AI 负责理解和起草，脚本负责确定性处理，人只做一次性配置和最终审核。

## 步骤目录

| 目录 | V 模型步骤 | 状态 |
|---|---|---|
| [01_SYS2_REQ](01_SYS2_REQ/docs/README.md) | SYS.2 系统需求分析：客户资料 → CR／PR 表 → 新版需求基线 | 可用 |
| 02_SYS3_ARCH | SYS.3 系统架构设计 | 规划中 |
| 03_SWE1_REQ | SWE.1 软件需求分析 | 规划中 |
| 04_SWE2_ARCH | SWE.2 软件架构设计 | 规划中 |
| 05_SWE3_DD | SWE.3 软件详细设计与单元构建 | 规划中 |
| 06_SWE4_UT | SWE.4 软件单元验证（UT） | 规划中 |
| 07_SWE5_IT | SWE.5 软件集成测试（IT） | 规划中 |
| 08_SWE6_VT | SWE.6 软件合格性测试（VT） | 规划中 |
| 09_SYS4_IT | SYS.4 系统集成测试（IT） | 规划中 |
| 10_SYS5_VT | SYS.5 系统合格性测试（VT） | 规划中 |

## 快速开始（01_SYS2_REQ）

1. 克隆仓库，用 VS Code 打开**仓库根目录**。
2. 按 [01 项目接入配置](01_SYS2_REQ/docs/01-项目接入配置.md) 填写 `01_SYS2_REQ/config/project.json`，把客户资料放入 `01_SYS2_REQ/input/<CR编号>/`。
3. 在 Copilot Chat 的 Agent 模式中输入 `/sys2-req CR-012 分析`；也可以在 PowerShell 中运行 `.\01_SYS2_REQ\sys2.ps1 run -Case CR-012`。

详见 [01_SYS2_REQ 说明](01_SYS2_REQ/docs/README.md)。

## 仓库结构

```text
.github/
├─ skills/sys2-req/      VS Code Copilot 智能体技能（打开仓库根目录时自动加载）
└─ workflows/            自动运行各步骤的自检
01_SYS2_REQ/ … 10_SYS5_VT/
```

- 运行环境：Windows PowerShell 5.1（Windows 自带）。读写 Office 文件不需要安装 Office；只有读取 `.doc`／`.xls`／`.rtf` 等旧格式和 PDF 时才用到本机 Office。
- 项目数据（各步骤的 `runs/`、`input/` 下的资料）默认不提交，见 `.gitignore`。
- 每个步骤带自检脚本（如 `01_SYS2_REQ/tools/selftest.ps1`），提交前请运行，推送后 GitHub Actions 也会自动运行。
- 最终输出均为 Excel 等通用文件；之后转存到项目使用的何种工具，由项目自行决定。

## 贡献

- 分支命名：`AIVF-<数字>`，每个分支对应一项修改，合入 `main` 前请确保自检通过。
- 规则类内容（如通用提示词）只在一处维护；技能文件只描述怎么使用工具，不复制规则。

许可证见 [LICENSE](LICENSE)。
