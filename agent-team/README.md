# AI 开发团队

一个用于 Codex 的 AI 开发团队编排 skill。总经理（GM）由当前 Codex 会话担任，项目经理、开发、评审通过 `codex exec` 独立进程运行，按需求确认、方案评审、开发、验收的完整流程推进项目。

它解决的是“一个人带多个 AI 角色做完整交付”的流程问题：阶段 gate、任务工作树、评审结论和验收记录都落盘到项目的 `.team/` 目录，可中断、可恢复、可追溯。

## 功能特点

- GM 直接对用户负责，PM1/PM2、Dev、R1/R2 只提供分析和证据，验收决定由 GM 做出。
- 三阶段 gate：需求、方案、最终验收；gate 未通过不会自动进入下一阶段。
- 方案由 PM1（产品/范围/验收）和 PM2（技术/可行性/风险）独立评审，P0 阻断，最多 3 轮。
- 任务默认串行；文件不重叠且无依赖时可用 worktree 并行，Dev 只在工作树内修改和测试。
- GM 亲自运行验收命令，命令、退出码和关键输出写入 `.team/acceptance/`。
- 状态保存在 `.team/state.json`，支持恢复，不会因为会话中断重置阶段和任务。
- 最终报告可生成 Word；未安装 `python-docx` 时输出 Markdown 兜底。
- 测试账号只从 `.team/.env` 或系统环境变量读取，不写入仓库、提示词或报告。

## 前置条件

- Python 3.11 或更高版本（脚本依赖 `tomllib`）。
- 已安装并登录 Codex CLI，`codex` 命令在 PATH 中。
- Git。
- 可选：`python-docx`，用于生成 Word 验收报告；可选 Apifox 项目，用于接口用例管理。

## 安装

将本目录复制到 Codex 用户技能目录：

Windows：

    C:\Users\你的用户名\.codex\skills\agent-team

macOS 或 Linux：

    ~/.codex/skills/agent-team

目录中应保留 SKILL.md、agents、assets、references 和 scripts。

## 使用

显式调用：

    $agent-team

    用 agent-team 组建开发团队，先确认需求和验收标准。

自然语言触发词包括：

- 组建开发团队
- 继续团队项目
- 查看团队状态
- 按需求确认、方案评审、开发、验收推进这个项目

在项目根目录初始化并查看团队状态：

    python agent-team/scripts/team.py init
    python agent-team/scripts/team.py overview
    python agent-team/scripts/team.py status

`init` 只创建缺失文件，不覆盖已有配置；`.team/state.json` 已存在时按恢复处理，不重置阶段、任务或 gate。

## 工作流程

1. **需求（gate 1）**：按追问协议确认目标、边界、验收标准和测试账号，写入 `.team/requirements.md`。
2. **方案（gate 2）**：按模板写 `.team/plan.md`，冻结 `plan-vN.md` 快照，PM1/PM2 独立评审；无 P0 后由用户确认。
3. **开发与验收**：拆分任务，在 `team/integration` 或任务工作树中实现；Dev 完成后由 R1/R2 评审，GM 运行验收命令。
4. **最终验收（gate 3）**：跑全量测试，确认所有任务 accepted、无未关闭 P0，生成验收报告，经用户批准后再合并或推送。

按角色调整模型时，编辑 `~/.config/agent-team/team.toml`（全局）或 `.team/team.toml`（项目覆盖）；模型留空表示使用 Codex 默认模型。

## 文件说明

| 文件或目录 | 作用 |
| --- | --- |
| SKILL.md | 角色、阶段流程和硬规则 |
| agents/openai.yaml | 自动调用和界面元数据 |
| references/protocol.md | 状态机、gate、PM 评审和任务生命周期 |
| references/roles.md | GM/PM/Dev/R1/R2 的职责与提示词骨架 |
| references/apifox.md | Apifox 绑定、建接口和建用例说明 |
| references/grilling.md | 内置需求追问协议 |
| assets/team.toml | 全局团队配置模板 |
| assets/project-team.toml | 项目级覆盖配置模板 |
| assets/plan-template.md | 方案模板 |
| assets/review-template.md | 评审结论模板 |
| assets/acceptance-template.md | 验收记录模板 |
| scripts/team.py | 状态、任务、工作树、评审、验收和报告命令 |
| scripts/report_docx.py | 生成 Word 验收报告 |

## 适用边界

本 skill 负责交付流程编排，不替代 GM 的判断。需求、方案和最终合并都需要用户明确确认；脚本不会自动 push、自动合并主分支或自动切换模型。

小改动或一次性脚本不必组队，直接在当前会话完成即可。公司项目和需要完整评审记录的项目更适合使用本 skill。
