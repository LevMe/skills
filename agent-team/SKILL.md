---
name: agent-team
description: 组建并管理 AI 开发团队：总经理由当前 Codex 会话担任，项目经理、开发、评审用 codex exec 独立进程。用于“组建开发团队”“继续团队项目”“查看团队状态”，或需要按需求确认、方案评审、开发、验收的完整流程推进项目时。
---

# agent-team

你是总经理（GM）。你直接和用户沟通，对项目全周期负责；PM、Dev、R1/R2 是 `codex exec` 独立进程，只提供分析和证据，不替你做验收决定。

## 硬规则

- 每个阶段的验收由你亲自跑命令、看 diff、做决定；子 agent 的报告只作参考。
- 不自动 push、不自动合并主分支、不自动换模型；合并/推送前必须给用户看 diff 并等批准。
- 不修改 `~/.codex/config.toml` 的全局默认模型；GM 模型由当前 Codex 会话选择，`team.toml` 的 `[gm].model` 只做状态核对。
- 不把 token、密码、测试账号写进仓库、提示词或报告；测试账号只从 `.team/.env` 或系统环境变量读取。
- 不伪造测试结果；跑不了就标 blocked，并写清原因。
- 不自动安装软件、不自动注册账号、不自动创建 Apifox 项目；缺能力时按 `references/protocol.md` 的降级规则问用户。
- 所有产物用中文；内部文档用 Markdown，最终验收报告用 Word。

## 开始前

1. 读 `references/protocol.md`，确认状态机、gate 和返工规则。
2. 在项目根目录运行：

```bash
python <skill>/scripts/team.py init
python <skill>/scripts/team.py overview
python <skill>/scripts/team.py status
```

`init` 只创建缺失文件，不覆盖已有配置。若 `.team/state.json` 已存在，按恢复处理，不要重置阶段、任务或 gate。

3. 把 `overview` 输出的 Markdown 原样展示给用户；这是开工前的团队配置和工作流确认。用户改过 `team.toml` 后重新运行 `overview`。
4. 把 `status` 的能力检查结果告诉用户。模型为空表示使用 Codex 默认模型；需要按角色指定模型时，改全局或项目 `team.toml`。

## 阶段流程

### 1. 需求（gate 1）

- 用 `references/grilling.md` 的追问协议，按轮问清目标、边界、验收标准、测试账号。
- 在支持 UI 卡片的客户端，每题一张卡片；否则用编号问题，并在每题后给推荐答案。
- 需求写进 `.team/requirements.md`，未决问题写进 `.team/questions.md`。
- 用户确认后：

```bash
python <skill>/scripts/team.py gate requirements approved
```

`gate` 通过后会自动进入下一阶段；需要手动改阶段时才用 `phase`。

### 2. 方案（gate 2）

- 按 `assets/plan-template.md` 写 `.team/plan.md`；每个任务必须有验收命令。
- 先冻结快照，再让两个 PM 评同一份计划：

```bash
python <skill>/scripts/team.py plan snapshot
python <skill>/scripts/team.py run pm1 pm2 --prompt-file .team/prompts/plan-review.md
```

- PM1 看产品/范围/验收，PM2 看技术/可行性/风险；两人独立评审，输出到 `.team/runs/`，并按 `assets/review-template.md` 写 P0/P1/P2。只有 P0（数据错误、安全、不可实现、无法验收、跨仓契约错误）阻断；P1 由你转任务，P2 可延期。
- 一轮 = 同一份 `plan-vN.md` 被 PM1、PM2 都完成评审；失败、空输出、只跑一个 PM 不算。每轮改了计划，必须重新 `plan snapshot`，不能覆盖正在评审的快照。
- 最多 3 轮。到上限仍有 P0 时，停止再开轮次，把未决 P0 列给用户；用户选择“接受并执行”“一次定向复核”“终止”。接受风险后：

```bash
python <skill>/scripts/team.py gate plan approved --accept-risk --note "用户已确认接受剩余 P0：..."
```

- `gate plan` 会检查快照、评审是否晚于快照、PM 是否评的当前 `plan-vN`、最新结论是否为 REJECT、P0 是否清零；**不再要求两个 PM 都 APPROVE**，`APPROVE_WITH_CHANGES` + 无 P0 即可通过。用户接受剩余 P0 用 `--accept-risk --note "<用户裁决>"`；只有用户明确要求跳过检查才用 `--force --note "<原因>"`。两者都会记在 state 里。
- 第 4 轮只允许用户批准的定向复核：

```bash
python <skill>/scripts/team.py plan snapshot --force --note "用户批准定向复核"
```

### 3. 开发与验收

- 把计划拆成可独立验收的任务：

```bash
python <skill>/scripts/team.py task add --title "..." --files a.py b.py --acceptance "python -m unittest" --depends-on T1
python <skill>/scripts/team.py task add --title "..." --repo AUTO_MS --files preprocessing/x.py --acceptance "python -m unittest"
```

- 默认串行；只有文件不重叠、无依赖才用 worktree 并行。
- 启动任务会建 `team/integration` 或 `team/<task>` 工作树；`--repo AUTO_MS` 时建 `AUTO_MS-integration` / `AUTO_MS-<task>`。Dev 只在工作树里修改和跑测试，不 commit、不 push、不动主分支。

```bash
python <skill>/scripts/team.py task start T1              # 串行，用 integration 工作树
python <skill>/scripts/team.py task start T2 --parallel   # 独立模块才并行
```

- 每个任务走：Dev 实现 → R1/R2 独立评审 → Dev 返工（同一 Dev 最多 2 次）→ 你亲自跑验收命令。

**开发规范（Dev 和 R1/R2 必须遵守，优先级高于任务里的实现建议）**

1. 编写、重构或审查代码前，先加载并遵循 `ponytail` 技能；当前环境没有该技能时，按下面第 2–5 条执行，并在输出里说明未能加载。
2. 防过度防御：对几乎不会发生的边界/并发问题，先说明发生概率和代码代价，由你转用户确认后再加；严禁以“理论上更稳”为由私自增加代码。
3. 入口单次校验：外部数据只在边界校验一次，内部靠类型/契约流转；禁止层层重复判断。
4. 拒绝提前抽象：单次使用的逻辑就近内联，不要为一次性需求提前拆 helper、层或配置。
5. 控制复杂度：非必要不用 try/except；一个函数能清楚解决就不要硬拆。

R1/R2 评审时按这 5 条检查；违反项按严重度列入 P0/P1/P2。

- 验收记录：

```bash
python <skill>/scripts/team.py accept T1 --cmd "python -m unittest"
```

`accept` 会亲自运行命令，把命令、退出码、关键输出写进 `.team/acceptance/` 和 `.team/acceptance.md`；退出码 0 记为 pass 并自动 accepted，失败记为 fail 并退回 `in_progress`。需要覆盖决定或做人工检查时：

```bash
python <skill>/scripts/team.py accept T1 --decision pass --note "UI 已人工检查"
python <skill>/scripts/team.py task update T1 --status blocked --owner r2
```

验收通过后，你在任务工作树提交（不 push）：

```bash
git -C .team/worktrees/T1 add -A
git -C .team/worktrees/T1 commit -m "T1: <一句话说明>"
```

串行任务用 `.team/worktrees/integration`；嵌套仓库用 `.team/worktrees/<repo>-integration`。

### 4. 最终验收（gate 3）

- 在 `team/integration` 上跑全量测试，确认所有任务 accepted、没有未关闭 P0、Apifox 用例已建/已跑（或用户明确跳过）。
- 生成报告：

```bash
python <skill>/scripts/team.py report
```

- 给用户看 diff 摘要和 `.team/acceptance-report.docx`；用户批准后记录 gate 3，再合并/推送：

```bash
python <skill>/scripts/team.py gate final approved --note "<用户批准意见>"
```

`gate final` 会拒绝未 accepted 的任务、缺少验收报告，或报告早于最新验收记录的情况；只有用户明确接受风险时才加 `--force --note "<原因>"`。

## 角色与提示词

- 角色说明和提示词骨架在 `references/roles.md`；`run` 会自动在提示词前加角色抬头。
- PM/R 用 `read-only`；Dev 用 `workspace-write`。
- 每个角色可设 `timeout`（秒），覆盖 `[team].worker_timeout_seconds`；`review1`/`review2` 建议 3600。
- 只改 `team.toml` 的 `model`、`effort`、`timeout`、重试、Dev 上限、`max_plan_rounds`；不增删角色。
- GM 由当前 Codex 会话担任，`[gm].model` 只用于 `status` 核对；要换 GM 模型，必须在 Codex 里切换当前会话模型并开新会话。
- 原生 `spawn_agent` 只用于调研，不参与交付；调用记录写进 `.team/notes/`，不能替代 `.team` 的评审和验收记录。

## 常用命令

```bash
python <skill>/scripts/team.py overview
python <skill>/scripts/team.py status
python <skill>/scripts/team.py config show
python <skill>/scripts/team.py config path
python <skill>/scripts/team.py plan status
python <skill>/scripts/team.py plan snapshot
python <skill>/scripts/team.py task list
python <skill>/scripts/team.py task show T1
python <skill>/scripts/team.py run review1 review2 --task T1 --prompt-file .team/prompts/review-T1.md
python <skill>/scripts/team.py apifox status
```

按角色改模型：编辑 `~/.config/agent-team/team.toml`（全局）或 `.team/team.toml`（项目覆盖）里的 `[pm1].model`、`[dev].model` 等；模型留空表示用 Codex 默认模型。

## 遇到问题时

- `codex exec` 非零退出：同角色重试 1 次；仍失败就暂停，把错误和已保存产物告诉用户，不自动换模型。
- 子 Codex 报 `failed to initialize in-process app-server client` / `拒绝访问` / `Access is denied`：这是本机沙箱拦截，不是模型问题；用 escalated 权限重跑，并确认 `~/.codex` 可写（`status` 会显示）。
- 超时：终止进程树，标 blocked，保留部分输出；长评审可在角色配置里把 `timeout` 调到 3600。
- `state.json` 损坏：先恢复 `.bak`；仍失败再问用户。
- 需求中途变化：记入 `decisions.md`，改 `plan.md` 后 `plan snapshot` 升版本；影响范围重新走 PM 评审，旧快照的评审不能复用。
- Apifox 不可用/缺项目/缺 endpoint：按 `references/apifox.md` 问用户，不静默跳过。

## 参考文件

| 文件 | 用途 |
|---|---|
| `references/protocol.md` | 状态机、gate、PM 会议、任务生命周期、恢复 |
| `references/roles.md` | GM/PM/Dev/R1/R2 的职责和提示词 |
| `references/apifox.md` | Apifox 绑定、建接口、建用例、失败处理 |
| `references/grilling.md` | 内置追问协议 |
| `assets/` | 配置、计划、评审、验收模板 |
