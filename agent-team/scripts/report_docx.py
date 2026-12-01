"""生成 agent-team 验收报告（Word）。"""

from __future__ import annotations

from pathlib import Path
from typing import Any

FONT = "微软雅黑"


def _set_run(run, size: float = 10.5, bold: bool = False) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt

    run.font.name = FONT
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold


def _add_heading(doc, text: str, level: int = 1) -> None:
    paragraph = doc.add_heading("", level=level)
    run = paragraph.add_run(text)
    _set_run(run, size={1: 16, 2: 13, 3: 11}.get(level, 11), bold=True)


def _add_paragraph(doc, text: str, bold: bool = False) -> None:
    paragraph = doc.add_paragraph()
    run = paragraph.add_run(text)
    _set_run(run, bold=bold)


def _add_table(doc, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for index, header in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = ""
        run = cell.paragraphs[0].add_run(header)
        _set_run(run, size=9.5, bold=True)
    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = ""
            run = cells[index].paragraphs[0].add_run(str(value))
            _set_run(run, size=9.5)


def _add_markdown(doc, text: str) -> None:
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph()
        elif stripped.startswith("### "):
            _add_heading(doc, stripped[4:], 3)
        elif stripped.startswith("## "):
            _add_heading(doc, stripped[3:], 2)
        elif stripped.startswith("# "):
            _add_heading(doc, stripped[2:], 1)
        elif stripped.startswith("- "):
            paragraph = doc.add_paragraph(style="List Bullet")
            run = paragraph.add_run(stripped[2:])
            _set_run(run)
        else:
            _add_paragraph(doc, stripped)


def build_report(data: dict[str, Any], out_path: Path) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    doc = Document()
    section = doc.sections[0]
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(10.5)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(f"{data['project']} 验收报告")
    _set_run(run, size=20, bold=True)

    _add_paragraph(doc, f"生成时间：{data['generated_at']}")
    _add_paragraph(doc, f"项目目录：{data['root']}")
    _add_paragraph(doc, f"阶段：{data['state'].get('phase', '')}    计划版本：v{data['state'].get('plan_version', 0)}")

    gates = data["state"].get("gates", {})
    gate_rows = []
    for name in ("requirements", "plan", "final"):
        value = gates.get(name) if isinstance(gates, dict) else None
        decision = value.get("decision", "-") if isinstance(value, dict) else "-"
        note = value.get("note", "") if isinstance(value, dict) else ""
        gate_rows.append([name, decision, note])
    _add_heading(doc, "用户 Gate", 2)
    _add_table(doc, ["Gate", "决定", "备注"], gate_rows)

    _add_heading(doc, "任务", 2)
    task_rows = []
    for task in data["tasks"]:
        task_rows.append(
            [
                task.get("id", ""),
                task.get("title", ""),
                task.get("status", ""),
                task.get("owner", ""),
                task.get("acceptance", ""),
            ]
        )
    _add_table(doc, ["ID", "标题", "状态", "负责人", "验收命令"], task_rows or [["-", "（无任务）", "-", "-", "-"]])

    _add_heading(doc, "验收记录", 2)
    acceptance = data.get("acceptance", "").strip()
    if acceptance:
        _add_markdown(doc, acceptance)
    else:
        _add_paragraph(doc, "（无验收记录）")

    _add_heading(doc, "计划", 2)
    plan = data.get("plan", "").strip()
    if plan:
        _add_markdown(doc, plan)
    else:
        _add_paragraph(doc, "（无计划）")

    _add_heading(doc, "待确认问题", 2)
    questions = data.get("questions", "").strip()
    if questions:
        _add_markdown(doc, questions)
    else:
        _add_paragraph(doc, "（无）")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
