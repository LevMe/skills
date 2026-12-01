# agent-team 协议

## 1. 状态机

| 阶段 | GM 做什么 | 产物 | 用户 gate |
|---|---|---|---|
| `init` | 建 `.team/`、探测能力、绑 Apifox | `state.json`、`team.toml` | 无 |
| `requirements` | 追问需求、边界、验收标准、测试账号 | `requirements.md`、`questions.md` | gate 1 需求确认 |
| `planning` | 写计划；冻结快照；PM1/PM2 独立评审；GM 裁决 P0/P1/P2 | `plan.md`、`plans/plan-vN.md`、`runs/`、`decisions.md` | gate 2 方案定稿 |
| `execution` | 拆任务、派 Dev、R1/R2 评审、GM 逐任务验收 | `tasks.md`、`acceptance.md` | 无；用户随时可查 |
| `final` | 全量验收、Apifox 复核、生成报告 | `acceptance-report.docx` | gate 3 最终验收 |
| `done/blocked/paused` | 归档或报告阻塞 | `state.json` | 视情况 |

阶段只由 GM 用 `team.py phase` 推进；gate 只由 GM 用 `team.py gate` 记录。不要用子 agent 的报告代替 gate。

## 2. 首次运行与能力检查

`team.py init` 只创建缺失文件，不覆盖已有文件：

- 全局配置：`~/.config/agent-team/team.toml`；`--no-global` 可跳过。
- 项目配置：`<repo>/.team/team.toml`，只写覆盖。
- 状态和目录：`state.json`、`reviews/`、`runs/`、`acceptance/`、`prompts/`、`notes/`、`worktrees/`。
- `.gitignore`：忽略原始评审、运行日志、验收证据、提示词、工作树、`.env`、`state.json`。
- `tasks.md`：由 `team.py` 生成，不手改。
- 开工前运行 `team.py overview`，把输出的 Markdown 原样展示给用户，确认角色、模型、工作流；用户改过 `team.toml` 后重跑。

能力分三档：

| 能力 | 缺失时 |
|---|---|
| Codex CLI、Python 3.11+、项目写权限 | 停止，修好再继续 |
| git | 问：安装 / 本次串行原地改（说明风险）/ 换目录 |
| pwsh | 自动退回 powershell/cmd/bash，并写入 `[team].shell` |
| python-docx | 问：安装 / 本次报告用 Markdown |
| Apifox MCP/账号 | 问：现在配置 / 本项目跳过 / 用替代方案 |
| 测试账号 | gate 1 一次问清；没有就把 API E2E 标 blocked |

不自动安装、不自动注册、不在聊天里要 token。任何降级都要记录“谁决定、为什么、影响哪些验收项”。

## 3. PM 书面会议

Codex 不支持 PM 直接对话，会议由 GM 主持：

1. GM 写 `plan.md` 草案和 `.team/prompts/plan-review.md`（目标、约束、待确认问题、评审重点）。
2. `team.py plan snapshot` 冻结本轮 `plan-vN.md`；两个 PM 必须评同一份快照。
3. `team.py run pm1 pm2 --prompt-file .team/prompts/plan-review.md` 并行启动两个只读评审。
4. 每个 PM 按 `assets/review-template.md` 输出：
   - 结论：`APPROVE` / `APPROVE_WITH_CHANGES` / `REJECT`
   - P0 阻断项：编号、位置、为什么阻断（数据错误/安全/不可实现/无法验收/跨仓契约错误）
   - P1 重要项（GM 转任务）
   - P2 建议项（可延期）
   - 待用户确认问题、风险、证据
5. GM 写 `decisions.md`：逐条裁决 P0/P1/P2，说明理由；冲突由 GM 裁决，裁决不了升级用户。
6. 一轮 = 同一份 `plan-vN.md` 被 PM1、PM2 都完成评审；失败、空输出、只跑一个 PM 不算。改计划必须重新 `plan snapshot`，不能覆盖正在评审的快照。
7. 最多 3 轮。第 3 轮后仍有 P0，停止再开轮次，把未决 P0 交用户裁决：接受并执行 / 一次定向复核 / 终止。不再要求 PM 全部 `APPROVE`。用户批准定向复核后，用 `plan snapshot --force --note "用户批准..."` 冻结第 4 份快照，不能直接改已经评审的 `plan-v3.md`。
8. 提前停：没有 P0、验收命令可执行、用户接受剩余风险，即可过 gate；P1 转任务，P2 延期。

`gate plan` 会强制检查：当前 `plan-vN` 快照存在、plan.md 未在快照后被改、pm1/pm2 评审晚于快照且评的是当前版本、最新结论不是 REJECT、P0 清零。`APPROVE_WITH_CHANGES` + 无 P0 即可通过；只有用户明确接受风险才用 `--accept-risk --note "..."`，或 `--force --note "..."` 跳过检查，并记录原因。

PM 的原始评审保留在 `reviews/` 或 `runs/`，GM 不改原文；`decisions.md` 是会议纪要。

## 4. 任务与验收循环

任务粒度：可独立验收的改动，1–3 个文件/模块；必须有标题、涉及文件、验收命令、依赖、review 级别。API 任务额外有 Apifox endpoint/用例目标。

生命周期：

```text
todo → in_progress → review → accepted
                    ↘ blocked
```

1. Dev 实现，先跑验收命令；不执行 `git add`/`git commit`。
2. R1 查正确性/安全/边界；R2 查验收/E2E/计划符合度；两人独立报告。
3. Dev 修 P0；同一 Dev 同一任务最多 2 次；仍失败 GM 换人或亲自修。P1 由 GM 决定是否转任务，P2 可延期。
4. GM 在任务工作树亲自跑验收命令，把命令、退出码、关键输出、diff 结论写进 `acceptance.md`；Reviewer 报告只作参考。
5. 通过后 GM 在任务工作树提交，再合回 `team/integration`。不 push、不合并主分支。

无 git 时：建议 `git init`；用户坚持继续则串行原地修改，并在 `decisions.md` 记录风险。

所有任务 accepted 后先生成报告，再走 `gate final`：gate 会检查没有未 accepted 任务、`acceptance-report.docx` 或 `.md` 存在且不早于最新验收记录；不满足会拒绝。只有用户明确接受风险才用 `--force`。

## 5. 分支与工作树

- 执行阶段先建 `team/integration` 工作树：`.team/worktrees/integration`；嵌套仓库用 `--repo`，建 `.team/worktrees/<repo>-integration`。
- 串行任务由 GM 在 integration 工作树提交；并行任务各自 `team/T1` 工作树，验收后合回。
- 只有文件不重叠、无依赖才并行；否则串行。
- 最终合并/推送前给用户看 diff 并等批准。

## 6. 错误与恢复

- `codex exec` 非零退出：同角色重试 1 次；仍失败暂停，保存 stdout/stderr 和已落盘产物；用户决定换模型或稍后跑。
- 子 Codex 报 `failed to initialize in-process app-server client` / `拒绝访问` / `Access is denied`：本机沙箱拦截，用 escalated 权限重跑，并确认 `~/.codex` 可写。
- 超时：终止进程树，标 blocked，保留部分输出；长评审在角色配置里把 `timeout` 调到 3600。
- 原生 `spawn_agent` 只做调研，不参与交付；调用记录写 `.team/notes/`，不能替代 `.team` 的评审和验收记录。
- `state.json` 原子写 + `.bak`；损坏时恢复备份或问用户。
- 恢复时先看 `git diff`、工作区和 `tasks.md`，再决定继续或重跑。
- 用户中途改需求：记入 `decisions.md`，改 `plan.md` 后 `plan snapshot` 升版本；影响范围重新走 PM 评审，旧快照评审不能复用，受影响任务重排。
- 改 `team.toml`：新员工立即用新配置；在跑的员工不中途换模型；GM 模型不一致只警告。
- 不修改 `~/.codex/config.toml` 的全局默认模型；GM 模型由当前 Codex 会话选择。
- 最大轮次/返工次数到顶：GM 决定换人、亲自修或问用户，不无限循环。
