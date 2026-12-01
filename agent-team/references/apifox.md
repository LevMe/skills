# Apifox 落库

Apifox 只收 API/验收用例；单测、静态检查、UI 手工项留在仓库和 `acceptance.md`。R2 负责，其他角色不碰。

## 1. 绑定（gate 1）

- 确认是否启用、团队、项目、环境名、测试账号。
- 首次用 `listProjects` / `listTeams` 列出现有项目让用户选；不要默认塞进“个人项目”。
- 用户选“新建”才 `createProject`；创建前说明会留在用户账号里。
- 绑定写入 `.team/team.toml [apifox]` 和 `state.json`，不硬编码团队/项目 ID。

## 2. MCP 用法

Codex 通过已配置的 `apifox-new` MCP 调用，不需要 `team.py` 读 token。

1. 先 `discoverMethods`，按任务找方法；不要猜 payload。
2. 读方法用 `readMethod`；写方法用 `writeMethod`。
3. 常见方法：
   - 读：`listProjects`、`listTeams`、`listTeamProjects`、`listEndpoints`、`listEndpointFolders`、`listTestCaseCategories`、`listTestCases`、`listTestData`。
   - 写：`createProject`、`createEndpoint`、`createTestCase`、`createTestData`、`createTestSuiteFolder`、`createTestScenarioFolder`。
4. `createTestCase` 必须给 HTTP endpoint id + 用例分类 id；先 `listEndpoints`、`listTestCaseCategories`。
5. MCP 没有暴露 `resources/read`；不要依赖 schema 资源。失败时读错误信息再修正。
6. 没有用例分类时，建一个 `AI Team` 分类；建不了就问用户。

## 3. 建接口与用例

- 缺 endpoint：默认先问用户；只有 `allow_create_endpoints = true` 且接口属于已批准计划时，才允许 R2 创建/更新计划内 endpoint。
- 计划外接口不改；不伪造 endpoint。
- 每个 API 任务的用例 ID 写进 `state.json` 的 `apifox_case_ids` 和 `acceptance.md`。
- 用例只引用变量名（如 `{{base_url}}`、`{{token}}`），不写明文账号。
- 测试账号放 `.team/.env`（已 gitignore）或系统环境变量；报告里只写变量名。

## 4. 失败与跳过

- MCP 不可用、项目缺失、权限不足：写入 `questions.md`，到 gate 报告；不静默跳过。
- 用户选择跳过：`[apifox].enabled = false`；R2 做本地 E2E；报告明确写“Apifox 被用户跳过”。
- 用户选择替代：本地测试脚本 + Markdown 用例表，或 Postman/OpenAPI 文件。
- 测试账号缺失：API E2E 标 blocked；不伪造通过。
- 不把 Apifox token、测试账号写进仓库、提示词、日志或报告。
