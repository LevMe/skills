#!/usr/bin/env python3
"""agent-team 命令行：初始化、状态、配置、任务、员工调用、验收与报告。"""

from __future__ import annotations

import argparse
import json
import locale
import os
import re
import shutil
import signal
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import tomllib
except ModuleNotFoundError:  # pragma: no cover
    tomllib = None

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

SKILL_DIR = Path(__file__).resolve().parent.parent
ASSETS = SKILL_DIR / "assets"
GLOBAL_CONFIG = Path.home() / ".config" / "agent-team" / "team.toml"

PHASES = ["init", "requirements", "planning", "execution", "final", "done", "paused", "blocked"]
GATES = ["requirements", "plan", "final"]
TASK_STATUSES = ["todo", "in_progress", "review", "accepted", "blocked"]
ROLES = ["pm1", "pm2", "review1", "review2", "dev"]

ROLE_NAMES = {
    "pm1": "项目经理 PM1",
    "pm2": "项目经理 PM2",
    "review1": "评审 R1",
    "review2": "评审 R2",
    "dev": "开发 Dev",
}

ROLE_FOCUS = {
    "pm1": "产品/范围/验收：目标、非目标、用户场景、验收标准、任务覆盖。",
    "pm2": "技术/可行性/风险：技术方案、文件地图、依赖、任务冲突、回滚。",
    "review1": "正确性/安全/边界：逻辑、错误处理、注入、越权、空值、异常。",
    "review2": "验收/E2E/计划符合度：场景、端到端、失败路径、Apifox 用例。",
    "dev": "实现当前任务，先跑验收命令；不扩大范围，不 push、不合并主分支。",
}

TASK_STATUS_LABELS = {
    "todo": "待办",
    "in_progress": "进行中",
    "review": "评审中",
    "accepted": "已验收",
    "blocked": "阻塞",
}

DEFAULT_CONFIG: dict[str, Any] = {
    "team": {
        "name": "",
        "language": "zh-CN",
        "max_plan_rounds": 3,
        "max_dev_rework": 2,
        "max_devs": 4,
        "worker_timeout_seconds": 1800,
        "retry": 1,
        "shell": "",
    },
    "codex": {"path": "", "extra_args": []},
    "gm": {"model": "", "effort": "medium"},
    "pm1": {"model": "", "effort": "", "sandbox": "read-only"},
    "pm2": {"model": "", "effort": "", "sandbox": "read-only"},
    "review1": {"model": "", "effort": "", "sandbox": "read-only"},
    "review2": {"model": "", "effort": "", "sandbox": "read-only"},
    "dev": {"model": "", "effort": "", "sandbox": "workspace-write", "count": 2},
    "apifox": {
        "enabled": True,
        "team_id": "",
        "project": "",
        "create_project_if_missing": True,
        "allow_create_endpoints": False,
        "env_file": ".team/.env",
        "environment": "",
    },
}


def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def stamp() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def project_path(args: argparse.Namespace) -> Path:
    return Path(args.project).expanduser().resolve()


def team_dir(project: Path) -> Path:
    return project / ".team"


def read_text(path: Path, default: str = "") -> str:
    try:
        return path.read_text(encoding="utf-8")
    except FileNotFoundError:
        return default


def write_text_atomic(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(text, encoding="utf-8", newline="\n")
    os.replace(tmp, path)


def write_json_atomic(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    if path.exists():
        shutil.copy2(path, path.with_name(path.name + ".bak"))
    os.replace(tmp, path)


def load_toml(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    if tomllib is None:
        raise SystemExit("需要 Python 3.11+（tomllib）；当前 Python 版本过低。")
    with path.open("rb") as f:
        return tomllib.load(f)


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = dict(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = value
    return result


def effective_config(project: Path) -> dict[str, Any]:
    cfg = deep_merge(DEFAULT_CONFIG, load_toml(GLOBAL_CONFIG))
    return deep_merge(cfg, load_toml(team_dir(project) / "team.toml"))


def load_state(project: Path) -> dict[str, Any]:
    path = team_dir(project) / "state.json"
    if not path.exists():
        raise SystemExit("未找到 .team/state.json；先运行 init。")
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        backup = path.with_name(path.name + ".bak")
        if backup.exists():
            print(f"state.json 损坏，已从 {backup} 恢复。", file=sys.stderr)
            return json.loads(backup.read_text(encoding="utf-8"))
        raise SystemExit("state.json 损坏且没有备份；请检查或重新 init。")


def save_state(project: Path, state: dict[str, Any]) -> None:
    state["updated_at"] = now_iso()
    write_json_atomic(team_dir(project) / "state.json", state)


def load_tasks(project: Path) -> dict[str, Any]:
    path = team_dir(project) / "tasks.json"
    if not path.exists():
        return {"tasks": []}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        raise SystemExit("tasks.json 损坏；请检查或从 git 恢复。")
    if not isinstance(data.get("tasks"), list):
        data["tasks"] = []
    return data


def save_tasks(project: Path, data: dict[str, Any]) -> None:
    write_json_atomic(team_dir(project) / "tasks.json", data)
    write_text_atomic(team_dir(project) / "tasks.md", render_tasks_md(data["tasks"]))


def find_task(data: dict[str, Any], task_id: str) -> dict[str, Any]:
    for task in data["tasks"]:
        if task.get("id") == task_id:
            return task
    raise SystemExit(f"找不到任务 {task_id}。")


def next_task_id(tasks: list[dict[str, Any]]) -> str:
    numbers = []
    for task in tasks:
        match = re.fullmatch(r"T(\d+)", str(task.get("id", "")))
        if match:
            numbers.append(int(match.group(1)))
    return f"T{max(numbers, default=0) + 1}"


def cell(value: Any) -> str:
    return str(value).replace("|", r"\|").replace("\n", "<br>")


def render_tasks_md(tasks: list[dict[str, Any]]) -> str:
    lines = [
        "# 任务",
        "",
        "> 由 `team.py` 生成，不要手改；改任务用 `team.py task`。",
        "",
        "| ID | 标题 | 状态 | 负责人 | 验收命令 |",
        "|---|---|---|---|---|",
    ]
    for task in tasks:
        lines.append(
            "| {id} | {title} | {status} | {owner} | {acceptance} |".format(
                id=cell(task.get("id", "")),
                title=cell(task.get("title", "")),
                status=cell(TASK_STATUS_LABELS.get(task.get("status", ""), task.get("status", ""))),
                owner=cell(task.get("owner", "")),
                acceptance=cell(task.get("acceptance", "")),
            )
        )
    lines.append("")
    for task in tasks:
        lines.extend(
            [
                f"## {task.get('id', '')} {task.get('title', '')}",
                "",
                f"- 状态：{TASK_STATUS_LABELS.get(task.get('status', ''), task.get('status', ''))}",
                f"- 负责人：{task.get('owner', '') or '-'}",
                f"- 涉及文件：{', '.join(task.get('files', [])) or '-'}",
                f"- 依赖：{', '.join(task.get('deps', [])) or '-'}",
                f"- 验收命令：`{task.get('acceptance', '') or '-'}`",
                f"- 仓库：{task.get('repo', '') or '项目根'}",
                f"- Review：{task.get('review', 'full')}",
                f"- Apifox：{task.get('apifox', '') or '-'}",
                f"- 分支/工作树：{task.get('branch', '') or '-'} / {task.get('worktree', '') or '-'}",
                f"- 返工次数：{task.get('attempts', 0)}",
                f"- 最后输出：{task.get('last_output', '') or '-'}",
                "",
            ]
        )
    return "\n".join(lines).rstrip() + "\n"


def codex_path(cfg: dict[str, Any]) -> Path:
    configured = str(cfg.get("codex", {}).get("path", "")).strip()
    if configured:
        path = Path(configured).expanduser()
        if path.exists():
            return path
        found = shutil.which(configured)
        if found:
            return Path(found)
        raise SystemExit(f"team.toml 配置的 codex.path 不存在：{path}")

    found = shutil.which("codex")
    if found:
        return Path(found)

    local = os.environ.get("LOCALAPPDATA")
    if local:
        base = Path(local) / "OpenAI" / "Codex" / "bin"
        candidates = []
        if base.exists():
            candidates.append(base / "codex.exe")
            candidates.extend(base.glob("*/codex.exe"))
        candidates = [p for p in candidates if p.exists()]
        if candidates:
            return max(candidates, key=lambda p: p.stat().st_mtime)

    raise SystemExit(
        "找不到 codex。请在 team.toml 的 [codex].path 写入可执行文件路径，"
        "或把 codex 加入 PATH。"
    )


def shell_argv(cfg: dict[str, Any], command: str) -> tuple[list[str], str]:
    name = str(cfg.get("team", {}).get("shell", "")).strip()
    if not name:
        if os.name == "nt":
            if shutil.which("pwsh"):
                name = "pwsh"
            elif shutil.which("powershell"):
                name = "powershell"
            else:
                name = "cmd"
        else:
            name = "bash" if shutil.which("bash") else "sh"

    base = Path(name).name.lower()
    if base in ("pwsh", "pwsh.exe"):
        return [name, "-NoProfile", "-Command", command], "utf-8"
    if base in ("powershell", "powershell.exe"):
        return [name, "-NoProfile", "-Command", command], locale.getpreferredencoding(False)
    if base in ("cmd", "cmd.exe"):
        return [name, "/c", command], locale.getpreferredencoding(False)
    if base in ("bash", "bash.exe", "sh", "sh.exe"):
        return [name, "-lc", command], "utf-8"
    return [name, "-c", command], "utf-8"


def run_shell(cfg: dict[str, Any], command: str, cwd: Path, timeout: int) -> dict[str, Any]:
    argv, encoding = shell_argv(cfg, command)
    started = time.monotonic()
    try:
        completed = subprocess.run(
            argv,
            cwd=str(cwd),
            capture_output=True,
            text=True,
            encoding=encoding,
            errors="replace",
            timeout=timeout,
        )
        return {
            "argv": argv,
            "cwd": str(cwd),
            "exit": completed.returncode,
            "stdout": completed.stdout or "",
            "stderr": completed.stderr or "",
            "timed_out": False,
            "seconds": round(time.monotonic() - started, 1),
        }
    except subprocess.TimeoutExpired as exc:
        return {
            "argv": argv,
            "cwd": str(cwd),
            "exit": None,
            "stdout": (exc.stdout or b"").decode(encoding, "replace") if isinstance(exc.stdout, bytes) else (exc.stdout or ""),
            "stderr": (exc.stderr or b"").decode(encoding, "replace") if isinstance(exc.stderr, bytes) else (exc.stderr or ""),
            "timed_out": True,
            "seconds": round(time.monotonic() - started, 1),
        }
    except FileNotFoundError:
        return {
            "argv": argv,
            "cwd": str(cwd),
            "exit": None,
            "stdout": "",
            "stderr": f"找不到 shell：{argv[0]}",
            "timed_out": False,
            "seconds": round(time.monotonic() - started, 1),
        }


def kill_tree(proc: subprocess.Popen[bytes]) -> None:
    if os.name == "nt":
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True)
    else:
        try:
            os.killpg(os.getpgid(proc.pid), signal.SIGKILL)
        except OSError:
            proc.kill()


def codex_error_hint(text: str) -> str:
    lowered = text.lower()
    blocked = (
        "in-process app-server client" in lowered
        or "memories_v2" in lowered
        or "拒绝访问" in text
        or "access is denied" in lowered
    )
    if blocked:
        return "；疑似 Codex 状态目录被沙箱拦截，请让用户批准 escalated 权限后重跑"
    return ""


def run_codex_job(job: dict[str, Any], cfg: dict[str, Any]) -> dict[str, Any]:
    codex = codex_path(cfg)
    workdir = Path(job["workdir"])
    if not workdir.exists():
        return {**job, "exit": None, "timed_out": False, "seconds": 0, "ok": False, "error": f"工作目录不存在：{workdir}"}

    retry = max(0, int(cfg.get("team", {}).get("retry", 0)))
    timeout = max(30, int(job.get("timeout") or cfg.get("team", {}).get("worker_timeout_seconds", 1800)))
    attempts = 1 + retry
    last_result: dict[str, Any] = {}

    for attempt in range(attempts):
        out_path = Path(job["out"])
        log_path = Path(job["log"])
        if attempt:
            out_path = out_path.with_name(out_path.stem + f".retry{attempt}" + out_path.suffix)
            log_path = log_path.with_name(log_path.stem + f".retry{attempt}" + log_path.suffix)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        log_path.parent.mkdir(parents=True, exist_ok=True)

        cmd = [
            str(codex),
            "exec",
            "-C",
            str(workdir),
            "-s",
            job["sandbox"],
            "-c",
            "approval_policy=never",
            "-o",
            str(out_path),
            "--skip-git-repo-check",
        ]
        if job.get("model"):
            cmd.extend(["-m", job["model"]])
        if job.get("effort"):
            cmd.extend(["-c", f"model_reasoning_effort={job['effort']}"])
        extra = cfg.get("codex", {}).get("extra_args", [])
        if isinstance(extra, list):
            cmd.extend(str(item) for item in extra)

        started = time.monotonic()
        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        # 子 agent 可能执行 git status/diff；禁用编辑器和分页器，避免卡在交互界面。
        env["GIT_EDITOR"] = "cmd /c exit 0"
        env["GIT_SEQUENCE_EDITOR"] = "cmd /c exit 0"
        env["GIT_PAGER"] = "cat"
        env["GIT_TERMINAL_PROMPT"] = "0"
        env["PAGER"] = "cat"
        kwargs: dict[str, Any] = {
            "cwd": str(workdir),
            "stdin": subprocess.PIPE,
            "stdout": subprocess.PIPE,
            "stderr": subprocess.STDOUT,
            "env": env,
        }
        if os.name == "nt":
            kwargs["creationflags"] = subprocess.CREATE_NEW_PROCESS_GROUP
        else:
            kwargs["start_new_session"] = True

        proc = subprocess.Popen(cmd, **kwargs)
        timed_out = False
        try:
            stdout, _ = proc.communicate(job["prompt"].encode("utf-8"), timeout=timeout)
        except subprocess.TimeoutExpired:
            timed_out = True
            kill_tree(proc)
            stdout, _ = proc.communicate()

        seconds = round(time.monotonic() - started, 1)
        text = (stdout or b"").decode("utf-8", "replace")
        log_path.write_text(
            f"$ {subprocess.list2cmdline(cmd)}\n"
            f"cwd: {workdir}\n"
            f"attempt: {attempt + 1}/{attempts}\n"
            f"--- stdout ---\n{text}\n",
            encoding="utf-8",
        )
        output_exists = out_path.exists()
        ok = proc.returncode == 0 and not timed_out and output_exists
        error = "" if ok else ("超时已终止" if timed_out else ("未生成输出文件" if proc.returncode == 0 else "codex exec 非零退出"))
        if not ok:
            error += codex_error_hint(text)
        last_result = {
            **job,
            "out": str(out_path),
            "log": str(log_path),
            "exit": proc.returncode,
            "timed_out": timed_out,
            "seconds": seconds,
            "ok": ok,
            "error": error,
            "attempt": attempt + 1,
        }
        if ok:
            return last_result

    return last_result


def run_jobs(jobs: list[dict[str, Any]], cfg: dict[str, Any]) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    lock = threading.Lock()

    def worker(job: dict[str, Any]) -> None:
        try:
            result = run_codex_job(job, cfg)
        except Exception as exc:  # noqa: BLE001 - 单个员工失败不能拖垮整批
            result = {
                **job,
                "exit": None,
                "timed_out": False,
                "seconds": 0,
                "ok": False,
                "error": str(exc),
            }
        with lock:
            results.append(result)

    threads = [threading.Thread(target=worker, args=(job,), daemon=True) for job in jobs]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    return sorted(results, key=lambda item: item.get("label", ""))


def cmd_init(args: argparse.Namespace, project: Path) -> int:
    team = team_dir(project)
    dry = args.dry_run
    actions: list[str] = []

    def ensure_dir(path: Path) -> None:
        if path.exists():
            actions.append(f"跳过目录（已存在）：{path}")
        elif dry:
            actions.append(f"将创建目录：{path}")
        else:
            path.mkdir(parents=True, exist_ok=True)
            actions.append(f"创建目录：{path}")

    def ensure_file(path: Path, content: str) -> None:
        if path.exists():
            actions.append(f"跳过文件（已存在）：{path}")
        elif dry:
            actions.append(f"将创建文件：{path}")
        else:
            write_text_atomic(path, content)
            actions.append(f"创建文件：{path}")

    def copy_asset(src: Path, dst: Path) -> None:
        if dst.exists():
            actions.append(f"跳过文件（已存在）：{dst}")
        elif dry:
            actions.append(f"将复制模板：{dst}")
        else:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(src, dst)
            actions.append(f"复制模板：{dst}")

    if not args.no_global:
        if GLOBAL_CONFIG.exists():
            actions.append(f"跳过全局配置（已存在）：{GLOBAL_CONFIG}")
        elif dry:
            actions.append(f"将创建全局配置：{GLOBAL_CONFIG}")
        else:
            copy_asset(ASSETS / "team.toml", GLOBAL_CONFIG)
            actions.append(f"创建全局配置：{GLOBAL_CONFIG}")

    ensure_dir(team)
    for name in ("reviews", "runs", "acceptance", "prompts", "notes", "plans", "worktrees"):
        ensure_dir(team / name)

    copy_asset(ASSETS / "project-team.toml", team / "team.toml")
    ensure_file(
        team / "plan.md",
        read_text(ASSETS / "plan-template.md").replace("<项目名>", project.name or "项目"),
    )
    ensure_file(
        team / "acceptance.md",
        "# 验收记录\n\n> 由 `team.py accept` 追加；不要手改结构。\n",
    )

    ensure_file(
        team / "requirements.md",
        f"# 需求：{project.name}\n\n> 状态：待确认\n\n## 目标\n\n- \n\n## 非目标\n\n- \n\n## 用户场景与验收标准\n\n| 场景 | 操作 | 期望结果 | 验收方式 |\n|---|---|---|---|\n| S1 |  |  |  |\n\n## 测试账号\n\n- 变量名：\n- 来源：`.team/.env`\n",
    )
    ensure_file(
        team / "decisions.md",
        "# 决策记录\n\n| 时间 | 决策 | 理由 | 影响 |\n|---|---|---|---|\n",
    )
    ensure_file(
        team / "questions.md",
        "# 待用户确认\n\n> 非阻塞问题记在这里，到三个 gate 一次问；阻塞问题立即问。\n\n- [ ] \n",
    )

    state_path = team / "state.json"
    if state_path.exists():
        actions.append(f"跳过状态（已存在，按恢复处理）：{state_path}")
    else:
        state = {
            "version": 1,
            "project": project.name,
            "phase": "init",
            "plan_version": 0,
            "plan_review": {"round": 0, "max_rounds": 3, "snapshot": ""},
            "gates": {gate: None for gate in GATES},
            "created_at": now_iso(),
            "updated_at": now_iso(),
            "last_runs": [],
        }
        if dry:
            actions.append(f"将创建状态：{state_path}")
        else:
            write_json_atomic(state_path, state)
            actions.append(f"创建状态：{state_path}")

    tasks_path = team / "tasks.json"
    if tasks_path.exists():
        actions.append(f"跳过任务（已存在）：{tasks_path}")
    else:
        if dry:
            actions.append(f"将创建任务表：{tasks_path}")
        else:
            save_tasks(project, {"tasks": []})
            actions.append(f"创建任务表：{tasks_path}")

    ignore_path = team / ".gitignore"
    ignore_lines = [
        "state.json",
        "state.json.bak",
        "state.json.tmp",
        "tasks.json",
        "runs/",
        "reviews/",
        "acceptance/",
        "prompts/",
        "notes/",
        "worktrees/",
        ".env",
    ]
    if not ignore_path.exists():
        if dry:
            actions.append(f"将创建忽略规则：{ignore_path}")
        else:
            write_text_atomic(ignore_path, "\n".join(ignore_lines) + "\n")
            actions.append(f"创建忽略规则：{ignore_path}")
    else:
        existing = set(read_text(ignore_path).splitlines())
        missing = [line for line in ignore_lines if line not in existing]
        if missing:
            if dry:
                actions.append(f"将向 {ignore_path} 追加 {len(missing)} 条忽略规则")
            else:
                with ignore_path.open("a", encoding="utf-8", newline="\n") as f:
                    if existing and not read_text(ignore_path).endswith("\n"):
                        f.write("\n")
                    f.write("\n".join(missing) + "\n")
                actions.append(f"追加忽略规则：{', '.join(missing)}")
        else:
            actions.append(f"跳过忽略规则（已完整）：{ignore_path}")

    if dry:
        actions.append("dry-run：未写入任何文件。")

    for action in actions:
        print(action)
    print("\n下一步：")
    print(f"  python {Path(__file__).resolve()} overview")
    print(f"  python {Path(__file__).resolve()} status")
    print("  把 overview 输出原样展示给用户，确认团队配置和工作流后从需求 gate 开始。")
    return 0


def cmd_status(args: argparse.Namespace, project: Path) -> int:
    cfg = effective_config(project)
    team = team_dir(project)
    state_path = team / "state.json"
    if state_path.exists():
        state = load_state(project)
    else:
        state = {"phase": "init（未初始化）", "gates": {}, "plan_version": 0, "last_runs": []}
    tasks = load_tasks(project)["tasks"] if (team / "tasks.json").exists() else []

    counts = {status: 0 for status in TASK_STATUSES}
    for task in tasks:
        counts[task.get("status", "todo")] = counts.get(task.get("status", "todo"), 0) + 1

    try:
        codex = str(codex_path(cfg))
    except SystemExit as exc:
        codex = f"未找到（{exc}）"

    models = {
        "gm": cfg["gm"].get("model") or "（空=当前 Codex 模型）",
        "pm1": cfg["pm1"].get("model") or "（空=默认）",
        "pm2": cfg["pm2"].get("model") or "（空=默认）",
        "review1": cfg["review1"].get("model") or "（空=默认）",
        "review2": cfg["review2"].get("model") or "（空=默认）",
        "dev": cfg["dev"].get("model") or "（空=默认）",
    }
    codex_model = codex_default_model()
    codex_writable = codex_home_writable()

    data = {
        "project": project.name,
        "root": str(project),
        "phase": state.get("phase", ""),
        "plan_version": state.get("plan_version", 0),
        "gates": state.get("gates", {}),
        "tasks": counts,
        "config": {
            "global": {"path": str(GLOBAL_CONFIG), "exists": GLOBAL_CONFIG.exists()},
            "project": {"path": str(team / "team.toml"), "exists": (team / "team.toml").exists()},
        },
        "models": models,
        "codex": codex,
        "codex_model": codex_model,
        "codex_home_writable": codex_writable,
        "last_runs": state.get("last_runs", [])[-5:],
    }
    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
        return 0

    print(f"项目：{project.name}（{project}）")
    print(f"阶段：{state.get('phase', '')}    计划版本：v{state.get('plan_version', 0)}")
    gate_text = []
    for gate in GATES:
        value = state.get("gates", {}).get(gate)
        gate_text.append(f"{gate}={value.get('decision', '-') if isinstance(value, dict) else '-'}")
    print("Gate：" + "  ".join(gate_text))
    review = state.get("plan_review") if isinstance(state.get("plan_review"), dict) else {}
    review_round = int(review.get("round", state.get("plan_version", 0)) or 0)
    review_snapshot = review.get("snapshot", "")
    print(
        f"计划评审：第 {review_round}/{cfg['team'].get('max_plan_rounds')} 轮  "
        f"快照：{review_snapshot or '（未冻结）'}"
    )
    print(
        "任务："
        + "  ".join(f"{TASK_STATUS_LABELS[status]} {counts.get(status, 0)}" for status in TASK_STATUSES)
    )
    print(f"全局配置：{GLOBAL_CONFIG}（{'存在' if GLOBAL_CONFIG.exists() else '缺失'}）")
    print(f"项目配置：{team / 'team.toml'}（{'存在' if (team / 'team.toml').exists() else '缺失'}）")
    print("模型：" + "  ".join(f"{role}={model}" for role, model in models.items()))
    print(f"Codex：{codex}")
    if codex_model:
        print(f"Codex 默认模型：{codex_model}")
        if cfg["gm"].get("model") and cfg["gm"]["model"] != codex_model:
            print("提示：gm.model 与 Codex 默认模型不一致；team.py 不会切换当前会话，新会话需在 Codex 里选择。")
    if codex_writable:
        print("Codex 状态目录：可写")
    else:
        print("Codex 状态目录：不可写或缺失（run 可能被沙箱拦截；需要 escalated 权限）")
    print(f"员工超时：{cfg['team'].get('worker_timeout_seconds')}s  重试：{cfg['team'].get('retry')}  最大 Dev：{cfg['team'].get('max_devs')}")
    if tasks and all(task.get("status") == "accepted" for task in tasks) and state.get("phase") != "done":
        print("下一步：生成报告 `team.py report`；用户查看后 `team.py gate final approved`。")
    if data["last_runs"]:
        print("最近运行：")
        for run in data["last_runs"]:
            status = "ok" if run.get("ok") else "失败"
            print(f"  - {run.get('label', '')} {status} {run.get('seconds', '')}s {run.get('out', '')}")
    return 0


def cmd_overview(args: argparse.Namespace, project: Path) -> int:
    cfg = effective_config(project)
    team = team_dir(project)
    state_path = team / "state.json"
    initialized = state_path.exists()
    if initialized:
        state = load_state(project)
    else:
        state = {"phase": "init", "gates": {}, "plan_version": 0}
    tasks = load_tasks(project)["tasks"] if (team / "tasks.json").exists() else []

    counts = {status: 0 for status in TASK_STATUSES}
    for task in tasks:
        status = task.get("status", "todo")
        counts[status] = counts.get(status, 0) + 1

    def shown(value: Any, fallback: str) -> str:
        return str(value) if value else fallback

    def gate_mark(name: str) -> str:
        entry = state.get("gates", {}).get(name)
        decision = entry.get("decision") if isinstance(entry, dict) else ""
        return {"approved": "✅", "rejected": "❌"}.get(decision, "—")

    dev_count = cfg["dev"].get("count", 1)
    try:
        dev_label = f"Dev ×{int(dev_count)}" if int(dev_count) > 1 else "Dev"
    except (TypeError, ValueError):
        dev_label = f"Dev ×{dev_count}"

    rows = [
        ("GM", "当前会话", shown(cfg["gm"].get("effort"), "默认"), "—", "需求、计划、派活、验收"),
        ("PM1", shown(cfg["pm1"].get("model"), "Codex 默认"), shown(cfg["pm1"].get("effort"), "默认"), shown(cfg["pm1"].get("sandbox"), "read-only"), "产品 / 范围 / 验收"),
        ("PM2", shown(cfg["pm2"].get("model"), "Codex 默认"), shown(cfg["pm2"].get("effort"), "默认"), shown(cfg["pm2"].get("sandbox"), "read-only"), "技术 / 可行性 / 风险"),
        ("R1", shown(cfg["review1"].get("model"), "Codex 默认"), shown(cfg["review1"].get("effort"), "默认"), shown(cfg["review1"].get("sandbox"), "read-only"), "正确性 / 安全 / 边界"),
        ("R2", shown(cfg["review2"].get("model"), "Codex 默认"), shown(cfg["review2"].get("effort"), "默认"), shown(cfg["review2"].get("sandbox"), "read-only"), "验收 / E2E / Apifox"),
        (dev_label, shown(cfg["dev"].get("model"), "Codex 默认"), shown(cfg["dev"].get("effort"), "默认"), shown(cfg["dev"].get("sandbox"), "workspace-write"), "实现 + 自测"),
    ]

    phase = state.get("phase", "init")
    if not initialized:
        next_text = "先运行 `team.py init` 初始化 `.team`。"
    elif phase in ("init", "requirements"):
        next_text = "从需求 gate 开始：先和用户确认目标、边界、验收标准。"
    elif phase == "planning":
        next_text = "写 plan.md，`plan snapshot` 冻结后派 PM1/PM2 评审；P0 清零或用户裁决后过方案 gate。"
    elif phase == "execution":
        next_text = "按任务表执行；每个任务由 GM 亲自跑验收命令。"
    elif phase == "final":
        next_text = "生成验收报告，用户查看后过最终 gate。"
    elif phase == "done":
        next_text = "已交付；如需变更，新增任务并重开对应 gate。"
    else:
        next_text = "先运行 `team.py status` 查看当前阻塞点。"

    apifox = cfg.get("apifox", {})
    if apifox.get("enabled"):
        apifox_text = apifox.get("project") or "未绑定（gate 1 选择）"
    else:
        apifox_text = "关闭"

    name = cfg["team"].get("name") or project.name
    print(f"# agent-team · {name}")
    print()
    print(f"**项目**：`{project}`  ")
    review_state = state.get("plan_review") if isinstance(state.get("plan_review"), dict) else {}
    review_round = int(review_state.get("round", state.get("plan_version", 0)) or 0)
    print(f"**阶段**：`{phase}`  ·  **计划版本**：v{state.get('plan_version', 0)}  ")
    print(f"**计划评审**：第 {review_round}/{cfg['team'].get('max_plan_rounds')} 轮  ·  快照：`{review_state.get('snapshot') or '未冻结'}`")
    print(f"**Gate**：需求 {gate_mark('requirements')}  ·  方案 {gate_mark('plan')}  ·  最终 {gate_mark('final')}")
    print()
    print("## 团队配置")
    print()
    print("| 角色 | 模型 | Effort | 沙箱 | 职责 |")
    print("|---|---|---|---|---|")
    for role, model, effort, sandbox, focus in rows:
        print(f"| {role} | {model} | {effort} | {sandbox} | {focus} |")
    print()
    print(f"> GM 实际模型由当前会话决定；`team.toml` 记录：`{cfg['gm'].get('model') or '（空）'}`。")
    print(
        f"> 超时 {cfg['team'].get('worker_timeout_seconds')}s · 重试 {cfg['team'].get('retry')} 次 · "
        f"Dev 上限 {cfg['team'].get('max_devs')} · 计划评审最多 {cfg['team'].get('max_plan_rounds')} 轮"
    )
    print()
    print("## 工作流")
    print()
    print("1. **需求 gate**：GM 和你确认目标、边界、验收标准；写 `requirements.md` 后过 gate。")
    print(
        "2. **方案 gate**：GM 写 `plan.md`，每轮 `plan snapshot` 冻结 `plan-vN.md`；"
        "PM1（产品/范围）和 PM2（技术/风险）评同一快照；只有 P0 阻断，"
        f"最多 {cfg['team'].get('max_plan_rounds')} 轮；到上限后未决 P0 由你裁决。"
    )
    print(
        "3. **执行**：GM 拆任务；Dev 在任务工作树（git）或原地（非 git）实现并自测；"
        "R1（正确性/安全）、R2（验收/E2E/Apifox）独立评审；GM 亲自跑验收命令。"
    )
    print("4. **收尾**：全部 accepted → `report` 生成 Word → 你查看 → `gate final approved`；不自动 push/merge。")
    print()
    print("## 当前")
    print()
    print("任务：" + "  ·  ".join(f"{TASK_STATUS_LABELS[status]} {counts.get(status, 0)}" for status in TASK_STATUSES))
    print(f"Apifox：{apifox_text}")
    print(f"全局配置：`{GLOBAL_CONFIG}`")
    print(f"项目配置：`{team / 'team.toml'}`")
    print()
    print(f"**下一步**：{next_text}")
    return 0


def cmd_config(args: argparse.Namespace, project: Path) -> int:
    cfg = effective_config(project)
    if args.action == "path":
        print(f"global: {GLOBAL_CONFIG}")
        print(f"project: {team_dir(project) / 'team.toml'}")
        return 0
    print(json.dumps(
        {
            "global": str(GLOBAL_CONFIG),
            "project": str(team_dir(project) / "team.toml"),
            "effective": cfg,
        },
        ensure_ascii=False,
        indent=2,
    ))
    return 0


def cmd_phase(args: argparse.Namespace, project: Path) -> int:
    if args.phase not in PHASES:
        raise SystemExit(f"未知阶段：{args.phase}；可用：{', '.join(PHASES)}")
    state = load_state(project)
    state["phase"] = args.phase
    save_state(project, state)
    print(f"阶段 → {args.phase}")
    return 0


def codex_default_model() -> str:
    try:
        return str(load_toml(Path.home() / ".codex" / "config.toml").get("model", "")).strip()
    except Exception:
        return ""


def codex_home_writable() -> bool:
    home = Path.home() / ".codex"
    if not home.exists():
        return False
    probe = home / ".agent-team-write-test"
    try:
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except OSError:
        return False


def review_verdict(text: str) -> str:
    match = re.search(r"结论\s*[：:]\s*(APPROVE_WITH_CHANGES|APPROVE|REJECT)\b", text)
    if not match:
        match = re.search(r"\b(APPROVE_WITH_CHANGES|APPROVE|REJECT)\b", text)
    return match.group(1) if match else ""


def review_section(text: str, names: tuple[str, ...]) -> str:
    heading = re.search(
        r"^##\s*(" + "|".join(re.escape(name) for name in names) + r")[^\n]*$",
        text,
        re.MULTILINE,
    )
    if not heading:
        return ""
    rest = text[heading.end():]
    next_heading = re.search(r"^##\s+", rest, re.MULTILINE)
    return rest[:next_heading.start()] if next_heading else rest


def review_p0_count(text: str) -> int:
    section = review_section(text, ("阻断项", "P0", "Must-fix", "必改", "必须修改"))
    if not section.strip():
        return 0
    if re.search(r"^\s*[-*]\s*(无|没有|none|n/?a|0\s*项)\s*$", section, re.IGNORECASE | re.MULTILINE):
        return 0
    rows: list[str] = []
    for line in section.splitlines():
        line = line.strip()
        if not line.startswith("|"):
            continue
        cells = [cell.strip() for cell in line.strip("|").split("|")]
        if not cells:
            continue
        first = cells[0]
        if not first or first == "编号" or set(first) <= {"-", ":", " "} or first in ("无", "没有"):
            continue
        rows.append(first)
    if rows:
        return len(rows)
    bullets = [line for line in section.splitlines() if re.match(r"^\s*[-*]\s+\S", line)]
    return len(bullets)


def latest_review_info(project: Path, role: str, task_id: str = "") -> dict[str, Any] | None:
    candidates: list[Path] = []
    for folder_name in ("reviews", "runs"):
        folder = team_dir(project) / folder_name
        if not folder.exists():
            continue
        for path in folder.glob("*.md"):
            name = path.name.lower()
            if not re.search(rf"(^|[-_]){re.escape(role)}([-_.]|$)", name):
                continue
            if task_id and not re.search(rf"(^|[-_]){re.escape(task_id.lower())}([-_.]|$)", name):
                continue
            candidates.append(path)
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    if not candidates:
        return None
    path = candidates[0]
    text = read_text(path)
    return {
        "path": path,
        "text": text,
        "verdict": review_verdict(text),
        "p0": review_p0_count(text),
        "mtime": path.stat().st_mtime,
    }


def latest_review(project: Path, role: str, task_id: str = "") -> tuple[Path | None, str]:
    info = latest_review_info(project, role, task_id)
    if not info:
        return None, ""
    return info["path"], info["verdict"]


def plan_review_context(project: Path, state: dict[str, Any] | None = None) -> dict[str, Any]:
    state = state or load_state(project)
    cfg = effective_config(project)
    team = team_dir(project)
    version = int(state.get("plan_version", 0) or 0)
    review = state.get("plan_review") if isinstance(state.get("plan_review"), dict) else {}
    snapshot_value = str(review.get("snapshot", "") if review else "")
    snapshot = team / snapshot_value if snapshot_value else team / "plans" / f"plan-v{version}.md"
    legacy = False
    if not snapshot.exists():
        snapshot = team / "plan.md"
        legacy = True
    try:
        relative = str(snapshot.relative_to(project)).replace("\\", "/")
    except ValueError:
        relative = str(snapshot)
    return {
        "version": version,
        "max_rounds": int(cfg["team"].get("max_plan_rounds", 3)),
        "snapshot": snapshot,
        "relative": relative,
        "legacy": legacy,
    }


def cmd_plan(args: argparse.Namespace, project: Path) -> int:
    team = team_dir(project)
    state = load_state(project)

    if args.plan_action == "status":
        context = plan_review_context(project, state)
        print(f"计划版本：v{context['version']}  轮次上限：{context['max_rounds']}")
        print(f"评审快照：{context['snapshot']}（{'legacy，未冻结' if context['legacy'] else '已冻结'}）")
        for role in ("pm1", "pm2"):
            info = latest_review_info(project, role)
            if not info:
                print(f"{role}：无评审")
                continue
            print(f"{role}：{info['verdict'] or '无结论'}  P0={info['p0']}  {info['path'].name}")
        return 0

    if args.plan_action != "snapshot":
        raise SystemExit(f"未知 plan 子命令：{args.plan_action}")

    plan_file = team / "plan.md"
    if not plan_file.exists():
        raise SystemExit("plan.md 不存在；先写计划。")
    if state.get("phase") != "planning":
        raise SystemExit("plan snapshot 只能在 planning 阶段使用；先过需求 gate。")
    if args.force and not args.note.strip():
        raise SystemExit("--force 必须配 --note 说明用户已同意定向复核。")

    cfg = effective_config(project)
    max_rounds = max(1, int(cfg["team"].get("max_plan_rounds", 3)))
    current = int(state.get("plan_version", 0) or 0)
    next_version = current + 1
    if next_version > max_rounds and not args.force:
        raise SystemExit(
            f"已达计划评审上限 {max_rounds} 轮；默认不再开新一轮。"
            "请把未决 P0 交用户裁决；用户明确要求定向复核时用 --force --note \"...\"。"
        )

    plans = team / "plans"
    plans.mkdir(parents=True, exist_ok=True)
    snapshot = plans / f"plan-v{next_version}.md"
    if snapshot.exists():
        raise SystemExit(f"快照已存在：{snapshot}；请检查 plan_version 后重试。")

    text = read_text(plan_file)
    if re.search(r"版本[：:]\s*v?\d+", text):
        text = re.sub(r"(版本[：:]\s*)v?\d+", rf"\g<1>v{next_version}", text, count=1)
        write_text_atomic(plan_file, text)
    else:
        print("警告：plan.md 没有“版本：vN”行；快照仍按 v%d 记录。" % next_version)
    write_text_atomic(snapshot, text)

    state["plan_version"] = next_version
    state["plan_review"] = {
        "round": next_version,
        "max_rounds": max_rounds,
        "snapshot": str(snapshot.relative_to(team)).replace("\\", "/"),
        "snapshot_at": now_iso(),
        "forced": bool(args.force),
        "note": args.note or "",
    }
    save_state(project, state)
    print(f"已冻结计划快照 v{next_version}：{snapshot}")
    print(f"本轮：第 {next_version}/{max_rounds} 轮；下一步运行 `team.py run pm1 pm2`。")
    return 0


def cmd_gate(args: argparse.Namespace, project: Path) -> int:
    if args.gate not in GATES:
        raise SystemExit(f"未知 gate：{args.gate}；可用：{', '.join(GATES)}")
    if args.decision not in ("approved", "rejected"):
        raise SystemExit("decision 只能是 approved 或 rejected。")
    if args.force and not args.note.strip():
        raise SystemExit("--force 必须配 --note 说明原因。")
    if args.accept_risk and args.gate != "plan":
        raise SystemExit("--accept-risk 只能用于 plan gate。")
    if args.accept_risk and not args.note.strip():
        raise SystemExit("--accept-risk 必须配 --note 记录用户裁决。")

    state = load_state(project)
    warnings: list[str] = []
    team = team_dir(project)
    plan_meta: dict[str, Any] = {}

    if args.decision == "approved":
        if args.gate == "requirements":
            text = read_text(team / "requirements.md").strip()
            if len(text) < 80:
                warnings.append("requirements.md 内容很少，确认是否已写清目标和验收标准。")
            state["phase"] = "planning"
        elif args.gate == "plan":
            plan_file = team / "plan.md"
            if not plan_file.exists():
                print("Gate plan 未通过：plan.md 不存在。")
                return 1
            context = plan_review_context(project, state)
            snapshot = context["snapshot"]
            round_no = int(context["version"])
            max_rounds = int(context["max_rounds"])
            if not snapshot.exists():
                print(f"Gate plan 未通过：计划快照不存在（{snapshot}）。")
                return 1
            problems: list[str] = []
            if context["legacy"]:
                warnings.append("没有冻结快照；按 plan.md 当前版本检查，轮次不可审计。建议先运行 `team.py plan snapshot`。")
            elif plan_file.stat().st_mtime > snapshot.stat().st_mtime + 1:
                problems.append("plan.md 在冻结快照后又被修改；请重新运行 `team.py plan snapshot`。")

            reviews: dict[str, dict[str, Any]] = {}
            p0_total = 0
            for role in ("pm1", "pm2"):
                info = latest_review_info(project, role)
                if not info:
                    problems.append(f"{role} 没有评审记录。")
                    continue
                reviews[role] = info
                if info["mtime"] < snapshot.stat().st_mtime - 1:
                    problems.append(f"{role} 的评审早于当前快照，需要重评。")
                version_in_review = re.search(r"plan-v(\d+)", info["text"])
                if version_in_review and int(version_in_review.group(1)) != round_no:
                    problems.append(
                        f"{role} 评审的是 plan-v{version_in_review.group(1)}，不是当前 v{round_no}。"
                    )
                elif not context["legacy"] and not version_in_review:
                    warnings.append(f"{role} 的评审没有写 plan-v{round_no}；确认评审对象没有错。")
                if not info["verdict"]:
                    problems.append(f"{role} 最新评审没有明确结论。")
                elif info["verdict"] == "REJECT":
                    problems.append(f"{role} 结论是 REJECT。")
                p0_total += int(info["p0"])
                if info["p0"]:
                    problems.append(f"{role} 仍有 {info['p0']} 个 P0 阻断项。")

            if reviews:
                print(
                    f"计划评审：第 {round_no}/{max_rounds} 轮  "
                    + "  ".join(
                        f"{role}={info['verdict'] or '无结论'}/P0 {info['p0']}"
                        for role, info in reviews.items()
                    )
                )

            can_accept_risk = bool(
                args.accept_risk
                and p0_total > 0
                and round_no >= max_rounds
                and not context["legacy"]
            )
            if args.accept_risk and not can_accept_risk:
                print("--accept-risk 只在达到最大轮次且仍有 P0 时使用；本次不满足。")

            if problems:
                warnings.extend(problems)
                if not args.force and not can_accept_risk:
                    print("Gate plan 未通过：")
                    for problem in problems:
                        print(f"  - {problem}")
                    if p0_total and round_no < max_rounds:
                        print(f"修订 plan.md 后运行 `team.py plan snapshot` 开始第 {round_no + 1} 轮（最多 {max_rounds} 轮）。")
                    elif p0_total and round_no >= max_rounds:
                        print("已达轮次上限。请把未决 P0 交用户裁决；用户接受风险后用 --accept-risk --note \"用户已确认...\"。")
                    else:
                        print("先让两个 PM 对当前快照完成评审；如确认跳过，用 --force --note \"...\"。")
                    return 1
                if can_accept_risk:
                    warnings.append(f"用户接受 {p0_total} 个未决 P0；已通过 plan gate。")
                else:
                    warnings.append("已用 --force 覆盖 PM 评审检查。")
            else:
                warnings.append("PM 没有 P0；P1/P2 可转为执行任务，不再为计划阻塞。")

            plan_meta = {
                "round": round_no,
                "max_rounds": max_rounds,
                "p0": p0_total,
                "risk_accepted": can_accept_risk,
            }
            state["phase"] = "execution"
        elif args.gate == "final":
            tasks = load_tasks(project)["tasks"]
            pending = [t["id"] for t in tasks if t.get("status") != "accepted"]
            problems = []
            if not tasks:
                problems.append("还没有任务；不能直接过最终 gate。")
            if pending:
                problems.append("以下任务尚未 accepted：" + ", ".join(pending))
            report_files = [team / "acceptance-report.docx", team / "acceptance-report.md"]
            existing_reports = [path for path in report_files if path.exists()]
            if not existing_reports:
                problems.append("acceptance-report.docx 或 .md 尚未生成。")
            else:
                latest_report = max(existing_reports, key=lambda path: path.stat().st_mtime)
                acceptance_file = team / "acceptance.md"
                if acceptance_file.exists() and latest_report.stat().st_mtime < acceptance_file.stat().st_mtime:
                    problems.append("验收报告早于最新验收记录；请重新运行 `team.py report`。")
            if problems:
                warnings.extend(problems)
                if not args.force:
                    print("Gate final 未通过：")
                    for problem in problems:
                        print(f"  - {problem}")
                    print("先完成所有任务并生成报告；如确认跳过，用 --force --note \"...\"。")
                    return 1
                warnings.append("已用 --force 覆盖最终 gate 检查。")
            state["phase"] = "done"

    gate_entry = {
        "decision": args.decision,
        "at": now_iso(),
        "note": args.note or "",
        "forced": bool(getattr(args, "force", False)),
    }
    if args.gate == "plan":
        gate_entry.update(plan_meta)
    state.setdefault("gates", {})[args.gate] = gate_entry
    save_state(project, state)
    print(f"Gate {args.gate} → {args.decision}")
    for warning in warnings:
        print(f"警告：{warning}")
    return 0


def cmd_task(args: argparse.Namespace, project: Path) -> int:
    data = load_tasks(project)

    if args.task_action == "add":
        task_id = args.id.strip() if args.id else next_task_id(data["tasks"])
        if any(task.get("id") == task_id for task in data["tasks"]):
            raise SystemExit(f"任务 ID 已存在：{task_id}")
        files = [item for value in (args.files or []) for item in value.split(",") if item]
        deps = [item for value in (args.depends_on or []) for item in value.split(",") if item]
        task = {
            "id": task_id,
            "title": args.title.strip(),
            "files": files,
            "deps": deps,
            "acceptance": args.acceptance or "",
            "review": args.review,
            "apifox": args.apifox or "",
            "repo": args.repo or "",
            "status": "todo",
            "owner": "",
            "attempts": 0,
            "branch": "",
            "worktree": "",
            "last_output": "",
            "apifox_case_ids": [],
            "created_at": now_iso(),
        }
        data["tasks"].append(task)
        save_tasks(project, data)
        print(f"已添加任务 {task_id}：{task['title']}")
        return 0

    if args.task_action == "list":
        if not data["tasks"]:
            print("暂无任务。")
        for task in data["tasks"]:
            print(
                f"{task.get('id', ''):<4} {TASK_STATUS_LABELS.get(task.get('status', ''), task.get('status', '')):<4} "
                f"{task.get('title', '')}  {task.get('acceptance', '')}"
            )
        return 0

    task = find_task(data, args.id)

    if args.task_action == "show":
        print(json.dumps(task, ensure_ascii=False, indent=2))
        return 0

    if args.task_action == "update":
        changed = False
        if args.status is not None:
            if args.status not in TASK_STATUSES:
                raise SystemExit(f"未知状态：{args.status}")
            task["status"] = args.status
            if args.status == "accepted":
                task["accepted_at"] = now_iso()
                if not re.search(rf"^##\s+{re.escape(args.id)}\b", read_text(team_dir(project) / "acceptance.md"), re.MULTILINE):
                    print("警告：acceptance.md 里没有该任务的验收记录；确认 GM 已亲自验收。")
            changed = True
        for field in ("owner", "branch", "worktree", "repo"):
            value = getattr(args, field)
            if value is not None:
                task[field] = value
                changed = True
        if args.output is not None:
            task["last_output"] = args.output
            changed = True
        if not changed:
            raise SystemExit("没有要更新的字段。")
        save_tasks(project, data)
        print(f"已更新 {args.id}。")
        return 0

    if args.task_action == "start":
        if task.get("status") == "accepted":
            raise SystemExit(f"{args.id} 已验收；要重开请显式改 status。")

        files = set(task.get("files", []))
        if args.parallel:
            for other in data["tasks"]:
                if other.get("id") == args.id or other.get("status") != "in_progress":
                    continue
                overlap = files & set(other.get("files", []))
                if overlap:
                    print(f"警告：与 {other['id']} 文件重叠：{', '.join(sorted(overlap))}")
                    break

        git = shutil.which("git")
        task_repo = project
        if task.get("repo"):
            task_repo = Path(str(task["repo"])).expanduser()
            if not task_repo.is_absolute():
                task_repo = project / task_repo
            task_repo = task_repo.resolve()
            if not task_repo.exists():
                raise SystemExit(f"任务仓库不存在：{task_repo}")

        repo_tag = ""
        if task_repo != project:
            repo_tag = re.sub(r"[^A-Za-z0-9_.-]+", "-", task_repo.name).strip("-") or "repo"
        integration_name = f"{repo_tag}-integration" if repo_tag else "integration"
        task_name = f"{repo_tag}-{args.id}" if repo_tag else args.id

        worktree_path = task_repo
        branch = ""
        if git:
            root_result = subprocess.run(
                [git, "-C", str(task_repo), "rev-parse", "--show-toplevel"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            if root_result.returncode == 0:
                repo_top = Path(root_result.stdout.strip())
                integration = team_dir(project) / "worktrees" / integration_name
                if not integration.exists():
                    has_branch = subprocess.run(
                        [git, "-C", str(repo_top), "rev-parse", "--verify", "team/integration"],
                        capture_output=True,
                        text=True,
                    ).returncode == 0
                    add_cmd = [git, "-C", str(repo_top), "worktree", "add"]
                    if has_branch:
                        add_cmd += [str(integration), "team/integration"]
                    else:
                        add_cmd += ["-b", "team/integration", str(integration), "HEAD"]
                    result = subprocess.run(add_cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
                    if result.returncode != 0:
                        raise SystemExit(f"创建 integration 工作树失败：\n{result.stdout}\n{result.stderr}")

                if args.parallel:
                    worktree_path = team_dir(project) / "worktrees" / task_name
                    branch = f"team/{args.id}"
                    if not worktree_path.exists():
                        has_branch = subprocess.run(
                            [git, "-C", str(repo_top), "rev-parse", "--verify", branch],
                            capture_output=True,
                            text=True,
                        ).returncode == 0
                        add_cmd = [git, "-C", str(repo_top), "worktree", "add"]
                        if has_branch:
                            add_cmd += [str(worktree_path), branch]
                        else:
                            add_cmd += ["-b", branch, str(worktree_path), "team/integration"]
                        result = subprocess.run(add_cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
                        if result.returncode != 0:
                            raise SystemExit(f"创建任务工作树失败：\n{result.stdout}\n{result.stderr}")
                else:
                    worktree_path = integration
                    branch = "team/integration"
            else:
                print("警告：任务仓库不是 git 仓库；任务将原地修改，无法隔离。")
        else:
            print("警告：找不到 git；任务将原地修改，无法隔离。")

        task["status"] = "in_progress"
        task["owner"] = "dev"
        task["branch"] = branch
        task["worktree"] = str(worktree_path) if worktree_path != project else ""
        save_tasks(project, data)
        print(f"已开始 {args.id}；工作目录：{worktree_path}")
        if branch:
            print(f"分支：{branch}（Dev 不 commit；GM 验收后提交，不 push）")
        return 0

    raise SystemExit(f"未知 task 子命令：{args.task_action}")


def default_prompt(
    role: str,
    task: dict[str, Any] | None,
    project: Path,
    plan_context: dict[str, Any] | None = None,
) -> str:
    if role in ("pm1", "pm2"):
        target = plan_context["relative"] if plan_context else ".team/plan.md"
        round_text = (
            f"第 {plan_context['version']}/{plan_context['max_rounds']} 轮"
            if plan_context
            else "计划评审"
        )
        return (
            f"请评审 `{target}`（{round_text}）。按 `assets/review-template.md` 输出：结论、"
            "P0 阻断项、P1 重要项、P2 建议项、待用户确认、风险、证据。"
            "只有 P0 阻断；P1/P2 记录后由 GM 转任务，不要求 APPROVE。不要修改计划文件。\n"
        )
    if role in ("review1", "review2"):
        if task:
            return (
                f"请评审任务 {task['id']}：{task['title']}。按 `assets/review-template.md` 输出。"
                "不要修改仓库文件。\n"
            )
        return "请按 `.team/prompts/` 里的评审说明输出；必须指定任务或使用 --prompt-file。\n"
    if task:
        return (
            f"请实现任务 {task['id']}：{task['title']}。\n"
            f"涉及文件：{', '.join(task.get('files', [])) or '按计划'}。\n"
            f"验收命令：`{task.get('acceptance', '') or '先与 GM 确认'}`。\n"
            "完成后报告改动文件、命令和结果；不要 push、不要合并主分支。\n"
        )
    return "请按 GM 的说明工作；必须指定任务或使用 --prompt-file。\n"


def build_prompt(
    role: str,
    task: dict[str, Any] | None,
    body: str,
    project: Path,
    state: dict[str, Any],
    plan_context: dict[str, Any] | None = None,
) -> str:
    lines = [
        f"# agent-team / {ROLE_NAMES[role]}",
        "",
        f"你是 {ROLE_NAMES[role]}，为项目“{project.name}”工作。",
        f"项目根目录：{project}",
        f"当前阶段：{state.get('phase', '')}",
        f"职责：{ROLE_FOCUS[role]}",
    ]
    if plan_context:
        lines.extend(
            [
                "",
                f"## 本轮计划评审：第 {plan_context['version']}/{plan_context['max_rounds']} 轮",
                f"评审对象：`{plan_context['relative']}`（冻结快照；不要审 `.team/plan.md` 工作副本）",
                "阻断规则：只有 P0 阻断；P1/P2 记录后由 GM 转任务，不要求 PM 全部 APPROVE。",
                "第 3 轮后仍未决的 P0 不再开第 4 轮，由 GM 交用户裁决。",
            ]
        )
    if task:
        lines.extend(
            [
                "",
                f"当前任务：{task['id']} {task['title']}",
                f"涉及文件：{', '.join(task.get('files', [])) or '-'}",
                f"依赖：{', '.join(task.get('deps', [])) or '-'}",
                f"验收命令：`{task.get('acceptance', '') or '-'}`",
                f"分支/工作树：{task.get('branch', '') or '-'} / {task.get('worktree', '') or '-'}",
            ]
        )
    lines.extend(["", "## 任务说明", "", body.strip(), "", "## 输出要求", ""])
    if role == "dev":
        lines.extend(
            [
                "",
                "## 开发规范（必须遵守，优先级高于任务里的实现建议）",
                "",
                "1. 写、改或审查代码前，先加载并遵循 `ponytail` 技能；当前环境没有该技能时，按下面第 2–5 条执行，并在输出里说明未能加载。",
                "2. 防过度防御：对几乎不会发生的边界/并发问题，先说明发生概率和代码代价，由 GM 转用户确认后再加；严禁以“理论上更稳”为由私自增加代码。",
                "3. 入口单次校验：外部数据只在边界校验一次，内部靠类型/契约流转；禁止层层重复判断。",
                "4. 拒绝提前抽象：单次使用的逻辑就近内联，不要为一次性需求提前拆 helper、层或配置。",
                "5. 控制复杂度：非必要不用 try/except；一个函数能清楚解决就不要硬拆。",
                "",
                "## 任务要求",
                "",
                "- 本任务已由 GM 按已批准计划派发，视为已获用户授权；直接执行，不要再次请求确认。",
                "- 只有发现需求缺口、危险操作或超出任务范围时才停下并说明。",
                "- 只修改当前任务范围；不要扩大需求。",
                "- 先跑验收命令；失败要说明原因，不要伪造通过。",
                "- 不 push、不合并主分支；不要执行 git add/commit，GM 验收后统一提交到当前 team 分支。",
                "- 可以用 git status/diff/log 查看状态；不要运行会打开编辑器或分页器的交互命令。",
                "- 输出中文 Markdown：改动文件、关键决策、命令与结果、未解决问题。",
            ]
        )
    else:
        lines.extend(
            [
                "- 只输出中文 Markdown；不要修改仓库文件或计划文件。",
                "- 结论必须明确：APPROVE / APPROVE_WITH_CHANGES / REJECT。",
                "- 每条 P0/P1/P2 要能定位到计划章节或文件/行；只有 P0 阻断。",
                "- 审查代码前先加载并遵循 `ponytail` 技能；没有该技能时按以下五项检查：过度防御、层层重复校验、提前抽象、无必要 try/except、无谓拆分。违反项按严重度列入 must-fix/should-fix。",
            ]
        )
    lines.extend(
        [
            "- 不要输出 token、密码或测试账号；只引用变量名。",
            "- 不要读取或修改 `.team/.env` 的内容。",
        ]
    )
    return "\n".join(lines).rstrip() + "\n"


def cmd_run(args: argparse.Namespace, project: Path) -> int:
    roles = args.roles
    for role in roles:
        if role not in ROLES:
            raise SystemExit(f"未知角色：{role}；可用：{', '.join(ROLES)}")

    cfg = effective_config(project)
    state = load_state(project)
    tasks_data = load_tasks(project)
    plan_context = None
    if any(role in ("pm1", "pm2") for role in roles):
        plan_context = plan_review_context(project, state)
        if plan_context["legacy"]:
            raise SystemExit("PM 评审需要冻结快照；先运行 `team.py plan snapshot`。")

    if args.prompt and args.prompt_file:
        raise SystemExit("--prompt 和 --prompt-file 只能用一个。")
    if args.prompt_file:
        prompt_path = Path(args.prompt_file)
        if not prompt_path.is_absolute():
            prompt_path = project / prompt_path
        if not prompt_path.exists():
            raise SystemExit(f"提示词文件不存在：{prompt_path}")
        body = read_text(prompt_path)
    else:
        body = args.prompt or ""

    task = find_task(tasks_data, args.task) if args.task else None

    count = 1
    if args.count is not None:
        if roles != ["dev"]:
            raise SystemExit("--count 只能用于 dev。")
        count = max(1, args.count)
        if count > int(cfg["team"].get("max_devs", 4)):
            raise SystemExit(f"count 超过 max_devs={cfg['team'].get('max_devs')}。")

    if args.out and (len(roles) > 1 or count > 1):
        raise SystemExit("--out 只能用于单个角色、单个任务。")

    jobs: list[dict[str, Any]] = []
    run_stamp = stamp()
    for role in roles:
        iterations = count if role == "dev" else 1
        for index in range(iterations):
            if not body:
                if role == "dev" and not task:
                    raise SystemExit("dev 需要 --task 或 --prompt/--prompt-file。")
                if role in ("review1", "review2") and not task and not args.prompt_file:
                    raise SystemExit(f"{role} 需要 --task 或 --prompt-file。")
                body_for_job = default_prompt(role, task, project, plan_context)
            else:
                body_for_job = body

            role_cfg = cfg.get(role, {})
            model = args.model or role_cfg.get("model") or ""
            effort = args.effort or role_cfg.get("effort") or ""
            sandbox = role_cfg.get("sandbox") or ("workspace-write" if role == "dev" else "read-only")
            timeout = max(30, int(role_cfg.get("timeout") or cfg["team"].get("worker_timeout_seconds", 1800)))

            workdir = Path(args.dir) if args.dir else project
            if role == "dev" and task and not args.dir and task.get("worktree"):
                workdir = Path(task["worktree"])

            label = f"{role}:{task['id']}" if task else role
            if iterations > 1:
                label += f"#{index + 1}"
            suffix = f"-{task['id']}" if task else ""
            if iterations > 1:
                suffix += f"-{index + 1}"
            out_path = Path(args.out) if args.out else team_dir(project) / "runs" / f"{run_stamp}-{role}{suffix}.md"
            if not out_path.is_absolute():
                out_path = project / out_path
            log_path = out_path.with_suffix(".log")
            prompt_path = team_dir(project) / "prompts" / f"{run_stamp}-{role}{suffix}.md"
            prompt_text = build_prompt(
                role,
                task,
                body_for_job,
                project,
                state,
                plan_context if role in ("pm1", "pm2") else None,
            )
            write_text_atomic(prompt_path, prompt_text)

            jobs.append(
                {
                    "role": role,
                    "task": task,
                    "label": label,
                    "model": model,
                    "effort": effort,
                    "sandbox": sandbox,
                    "timeout": timeout,
                    "workdir": str(workdir),
                    "out": str(out_path),
                    "log": str(log_path),
                    "prompt": prompt_text,
                }
            )

    print(f"启动 {len(jobs)} 个员工（{', '.join(job['label'] for job in jobs)}）...")
    results = run_jobs(jobs, cfg)

    for result in results:
        status = "ok" if result.get("ok") else "失败"
        print(
            f"{result['label']:<14} {status:<4} {result.get('seconds', 0):>6}s  "
            f"exit={result.get('exit')}  {result.get('out', '')}"
        )
        if not result.get("ok"):
            print(f"  错误：{result.get('error', '')}")
            print(f"  日志：{result.get('log', '')}")

    state.setdefault("last_runs", []).extend(
        {
            "label": result["label"],
            "role": result["role"],
            "task": result["task"]["id"] if result.get("task") else "",
            "ok": result.get("ok", False),
            "exit": result.get("exit"),
            "seconds": result.get("seconds", 0),
            "out": result.get("out", ""),
            "log": result.get("log", ""),
            "at": now_iso(),
        }
        for result in results
    )
    state["last_runs"] = state.get("last_runs", [])[-30:]
    save_state(project, state)

    if task and any(job["role"] == "dev" for job in jobs):
        task["last_output"] = next((r["out"] for r in results if r["role"] == "dev" and r.get("ok")), task.get("last_output", ""))
        if task.get("status") == "todo":
            task["status"] = "in_progress"
            task["owner"] = "dev"
        save_tasks(project, tasks_data)

    return 0 if all(result.get("ok") for result in results) else 1


def cmd_accept(args: argparse.Namespace, project: Path) -> int:
    cfg = effective_config(project)
    data = load_tasks(project)
    task = find_task(data, args.task)
    team = team_dir(project)

    cwd = Path(args.cwd) if args.cwd else project
    if not args.cwd and task.get("worktree"):
        cwd = Path(task["worktree"])

    timeout = args.timeout or int(cfg["team"].get("worker_timeout_seconds", 1800))
    result: dict[str, Any] | None = None
    if args.cmd:
        result = run_shell(cfg, args.cmd, cwd, timeout)

    if result is None and not args.decision:
        raise SystemExit("没有 --cmd 时必须给 --decision pass|fail|blocked，用于记录人工验收。")

    decision = args.decision
    if decision is None:
        decision = "pass" if result and result["exit"] == 0 and not result["timed_out"] else "fail"

    log_path = ""
    if result is not None:
        log_path = str(team / "acceptance" / f"{args.task}-{stamp()}.log")
        Path(log_path).write_text(
            f"$ {args.cmd}\n"
            f"cwd: {cwd}\n"
            f"exit: {result['exit']}\n"
            f"timed_out: {result['timed_out']}\n"
            f"seconds: {result['seconds']}\n"
            f"--- stdout ---\n{result['stdout']}\n"
            f"--- stderr ---\n{result['stderr']}\n",
            encoding="utf-8",
        )

    section = [
        "",
        f"## {task['id']} {task['title']}",
        "",
        f"- 时间：{now_iso()}",
        f"- 命令：`{args.cmd or '（人工检查）'}`",
        f"- 退出码：{result['exit'] if result else '-'}",
        f"- 决定：{decision}",
        f"- 备注：{args.note or '-'}",
        f"- 日志：{log_path or '-'}",
        "",
    ]
    with (team / "acceptance.md").open("a", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(section))

    task["status"] = {"pass": "accepted", "fail": "in_progress", "blocked": "blocked"}[decision]
    if decision == "pass":
        task["accepted_at"] = now_iso()
    elif decision == "fail":
        task["attempts"] = int(task.get("attempts", 0)) + 1
        if task["attempts"] > int(cfg["team"].get("max_dev_rework", 2)):
            print(f"警告：{task['id']} 返工次数已达 {task['attempts']}，超过上限 {cfg['team'].get('max_dev_rework')}；考虑换人或亲自修。")
    save_tasks(project, data)

    if task.get("review") == "full":
        for role in ("review1", "review2"):
            path, verdict = latest_review(project, role, task["id"])
            if path and verdict in ("APPROVE_WITH_CHANGES", "REJECT"):
                print(f"提醒：{role} 最新结论是 {verdict}（{path.name}）；确认 must-fix 已关闭并做定向复核。")

    all_tasks = load_tasks(project)["tasks"]
    if all_tasks and all(item.get("status") == "accepted" for item in all_tasks):
        state = load_state(project)
        if state.get("phase") != "done":
            state["phase"] = "final"
            save_state(project, state)
        print("所有任务已验收。下一步：`team.py report`；用户查看报告后 `team.py gate final approved`。")

    print(f"{task['id']} 验收决定：{decision}")
    if result:
        print(f"退出码：{result['exit']}  用时：{result['seconds']}s  日志：{log_path}")
        preview = (result["stdout"] + "\n" + result["stderr"]).strip()
        if preview:
            print("--- 输出预览（最后 2000 字）---")
            print(preview[-2000:])
    return 0 if decision == "pass" else 1


def cmd_report(args: argparse.Namespace, project: Path) -> int:
    team = team_dir(project)
    state = load_state(project)
    tasks = load_tasks(project)["tasks"]
    out_path = Path(args.out) if args.out else team / "acceptance-report.docx"
    if not out_path.is_absolute():
        out_path = project / out_path

    data = {
        "project": project.name,
        "root": str(project),
        "generated_at": now_iso(),
        "state": state,
        "tasks": tasks,
        "plan": read_text(team / "plan.md"),
        "requirements": read_text(team / "requirements.md"),
        "decisions": read_text(team / "decisions.md"),
        "questions": read_text(team / "questions.md"),
        "acceptance": read_text(team / "acceptance.md"),
    }

    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from report_docx import build_report

        build_report(data, out_path)
        print(f"已生成 Word 报告：{out_path}")
        return 0
    except ImportError:
        fallback = out_path.with_suffix(".md")
        fallback.write_text(render_markdown_report(data), encoding="utf-8")
        print("python-docx 未安装，已生成 Markdown 报告：" + str(fallback))
        print("安装 python-docx 后可运行 report 生成 Word。")
        return 0


def render_markdown_report(data: dict[str, Any]) -> str:
    lines = [
        f"# {data['project']} 验收报告",
        "",
        f"- 生成时间：{data['generated_at']}",
        f"- 项目目录：{data['root']}",
        f"- 阶段：{data['state'].get('phase', '')}",
        f"- 计划版本：v{data['state'].get('plan_version', 0)}",
        "",
        "## 任务",
        "",
        "| ID | 标题 | 状态 | 负责人 |",
        "|---|---|---|---|",
    ]
    for task in data["tasks"]:
        lines.append(
            f"| {task.get('id', '')} | {task.get('title', '')} | "
            f"{TASK_STATUS_LABELS.get(task.get('status', ''), task.get('status', ''))} | {task.get('owner', '')} |"
        )
    lines.extend(["", "## 验收记录", "", data["acceptance"].strip() or "（无）"])
    lines.extend(["", "## 计划", "", data["plan"].strip() or "（无）"])
    lines.extend(["", "## 待确认问题", "", data["questions"].strip() or "（无）"])
    return "\n".join(lines).rstrip() + "\n"


def cmd_apifox(args: argparse.Namespace, project: Path) -> int:
    cfg = effective_config(project)
    apifox = cfg.get("apifox", {})
    env_path = Path(str(apifox.get("env_file", ".team/.env")))
    if not env_path.is_absolute():
        env_path = project / env_path
    print(f"启用：{apifox.get('enabled')}")
    print(f"团队：{apifox.get('team_id') or '（未绑定）'}")
    print(f"项目：{apifox.get('project') or '（未绑定）'}")
    print(f"环境：{apifox.get('environment') or '（未指定）'}")
    print(f"测试账号文件：{env_path}（{'存在' if env_path.exists() else '缺失'}）")
    print(f"允许创建接口：{apifox.get('allow_create_endpoints')}")
    print("用例由 R2 通过 apifox-new MCP 维护；team.py 不读取 token。")
    if apifox.get("enabled") and not apifox.get("project"):
        print("提示：到 gate 1 用 listProjects 让用户选项目，再写回 .team/team.toml。")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="agent-team 命令行")
    parser.add_argument("--project", default=".", help="项目根目录（默认当前目录）")
    sub = parser.add_subparsers(dest="command", required=True)

    init = sub.add_parser("init", help="初始化 .team 和配置")
    init.add_argument("--no-global", action="store_true", help="不创建全局配置")
    init.add_argument("--dry-run", action="store_true", help="只显示将创建的内容")
    init.set_defaults(func=cmd_init)

    status = sub.add_parser("status", help="查看阶段、配置和任务")
    status.add_argument("--json", action="store_true")
    status.set_defaults(func=cmd_status)

    overview = sub.add_parser("overview", help="开工前展示团队配置和工作流")
    overview.set_defaults(func=cmd_overview)

    config = sub.add_parser("config", help="查看配置")
    config.add_argument("action", choices=["show", "path"])
    config.set_defaults(func=cmd_config)

    phase = sub.add_parser("phase", help="切换阶段")
    phase.add_argument("phase", choices=PHASES)
    phase.set_defaults(func=cmd_phase)

    plan = sub.add_parser("plan", help="计划快照与评审轮次")
    plan_sub = plan.add_subparsers(dest="plan_action", required=True)
    plan_snapshot = plan_sub.add_parser("snapshot", help="冻结 plan.md 为 plan-vN.md")
    plan_snapshot.add_argument("--force", action="store_true", help="超过轮次上限后，用户批准定向复核")
    plan_snapshot.add_argument("--note", default="")
    plan_snapshot.set_defaults(func=cmd_plan)
    plan_status = plan_sub.add_parser("status", help="查看当前轮次与 PM 评审")
    plan_status.set_defaults(func=cmd_plan)

    gate = sub.add_parser("gate", help="记录用户 gate")
    gate.add_argument("gate", choices=GATES)
    gate.add_argument("decision", choices=["approved", "rejected"])
    gate.add_argument("--note", default="")
    gate.add_argument("--force", action="store_true", help="跳过 PM 共识/最终验收检查，必须写 --note")
    gate.add_argument("--accept-risk", action="store_true", help="第 3 轮后仍有 P0，用户接受风险并继续；必须写 --note")
    gate.set_defaults(func=cmd_gate)

    task = sub.add_parser("task", help="任务管理")
    task_sub = task.add_subparsers(dest="task_action", required=True)
    task_add = task_sub.add_parser("add")
    task_add.add_argument("--id", default="")
    task_add.add_argument("--title", required=True)
    task_add.add_argument("--files", nargs="*", default=[])
    task_add.add_argument("--depends-on", nargs="*", default=[])
    task_add.add_argument("--acceptance", default="")
    task_add.add_argument("--review", choices=["full", "light"], default="full")
    task_add.add_argument("--apifox", default="")
    task_add.add_argument("--repo", default="", help="任务所在仓库（嵌套仓可写 AUTO_MS）")
    task_add.set_defaults(func=cmd_task, task_action="add")

    task_list = task_sub.add_parser("list")
    task_list.set_defaults(func=cmd_task, task_action="list")

    task_show = task_sub.add_parser("show")
    task_show.add_argument("id")
    task_show.set_defaults(func=cmd_task, task_action="show")

    task_update = task_sub.add_parser("update")
    task_update.add_argument("id")
    task_update.add_argument("--status", choices=TASK_STATUSES)
    task_update.add_argument("--owner")
    task_update.add_argument("--branch")
    task_update.add_argument("--worktree")
    task_update.add_argument("--repo")
    task_update.add_argument("--output")
    task_update.set_defaults(func=cmd_task, task_action="update")

    task_start = task_sub.add_parser("start")
    task_start.add_argument("id")
    task_start.add_argument("--parallel", action="store_true")
    task_start.set_defaults(func=cmd_task, task_action="start")

    run = sub.add_parser("run", help="启动 codex exec 员工")
    run.add_argument("roles", nargs="+", choices=ROLES)
    run.add_argument("--prompt", default="")
    run.add_argument("--prompt-file", default="")
    run.add_argument("--task", default="")
    run.add_argument("--dir", default="")
    run.add_argument("--out", default="")
    run.add_argument("--count", type=int)
    run.add_argument("--model", default="")
    run.add_argument("--effort", default="")
    run.set_defaults(func=cmd_run)

    accept = sub.add_parser("accept", help="GM 亲自跑验收命令")
    accept.add_argument("task")
    accept.add_argument("--cmd", default="")
    accept.add_argument("--cwd", default="")
    accept.add_argument("--timeout", type=int)
    accept.add_argument("--decision", choices=["pass", "fail", "blocked"])
    accept.add_argument("--note", default="")
    accept.set_defaults(func=cmd_accept)

    report = sub.add_parser("report", help="生成验收报告")
    report.add_argument("--out", default="")
    report.set_defaults(func=cmd_report)

    apifox = sub.add_parser("apifox", help="Apifox 配置状态")
    apifox.add_argument("action", choices=["status"])
    apifox.set_defaults(func=cmd_apifox)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    project = project_path(args)
    if not project.exists():
        raise SystemExit(f"项目目录不存在：{project}")
    return int(args.func(args, project))


if __name__ == "__main__":
    raise SystemExit(main())
