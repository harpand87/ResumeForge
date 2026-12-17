"""Cross-platform local CV editor with live preview and document exporters."""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
import tkinter as tk
import zipfile
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
from typing import Literal
from xml.etree import ElementTree


APP_NAME = "ResumeForge"
PROJECT_EXTENSION = ".resume.json"
FIELDS = ("name", "contact", "summary", "experience", "education", "skills")
FIELD_LABELS = {
    "summary": "Summary",
    "experience": "Experience",
    "education": "Education",
    "skills": "Skills",
}
SECTION_ALIASES = {
    "summary": "summary",
    "profile": "summary",
    "professional summary": "summary",
    "objective": "summary",
    "experience": "experience",
    "work experience": "experience",
    "professional experience": "experience",
    "employment": "experience",
    "education": "education",
    "skills": "skills",
    "technical skills": "skills",
}
IMPORT_TYPES = (
    ("CV and document files", "*.tex *.docx *.pdf *.odt *.rtf *.txt"),
    ("LaTeX", "*.tex"),
    ("Word document", "*.docx"),
    ("PDF", "*.pdf"),
    ("OpenDocument Text", "*.odt"),
    ("Rich Text Format", "*.rtf"),
    ("Text", "*.txt"),
    ("All files", "*"),
)


def empty_document() -> dict[str, str]:
    return {field: "" for field in FIELDS}


def _read_tex_group(source: str, position: int) -> tuple[str, int] | None:
    while position < len(source) and source[position].isspace():
        position += 1
    if position >= len(source) or source[position] != "{":
        return None

    start = position + 1
    depth = 1
    position = start
    while position < len(source):
        character = source[position]
        if character == "\\" and position + 1 < len(source) and source[position + 1] in "{}":
            position += 2
            continue
        if character == "{":
            depth += 1
        elif character == "}":
            depth -= 1
            if depth == 0:
                return source[start:position], position + 1
        position += 1
    return None


def _replace_tex_hrefs(source: str) -> str:
    command = re.compile(r"\\href\b")
    output: list[str] = []
    cursor = 0
    for match in command.finditer(source):
        if match.start() < cursor:
            continue
        target = _read_tex_group(source, match.end())
        if target is None:
            continue
        display = _read_tex_group(source, target[1])
        if display is None:
            continue
        output.extend((source[cursor : match.start()], " ", display[0], " "))
        cursor = display[1]
    output.append(source[cursor:])
    return "".join(output)


def _remove_tabularx_headers(source: str) -> str:
    command = re.compile(r"\\begin\s*\{tabularx\}")
    output: list[str] = []
    cursor = 0
    for match in command.finditer(source):
        if match.start() < cursor:
            continue
        width = _read_tex_group(source, match.end())
        if width is None:
            continue
        columns = _read_tex_group(source, width[1])
        if columns is None:
            continue
        output.extend((source[cursor : match.start()], "\n"))
        cursor = columns[1]
    output.append(source[cursor:])
    return "".join(output)


def tex_to_text(source: str) -> str:
    """Extract readable text from common LaTeX CV templates."""
    document_start = source.find(r"\begin{document}")
    if document_start >= 0:
        source = source[document_start + len(r"\begin{document}") :]
    source = re.sub(r"(?m)^\s*%.*$", "", source)
    source = re.sub(r"\\pagestyle\{[^{}]*\}", "", source)
    source = _remove_tabularx_headers(source)
    source = re.sub(r"\\section\*?\{([^{}]*)\}", r"\n\1\n", source)
    source = re.sub(
        r"\\begin\{job(?:short|long)\}\{([^{}]*)\}\{([^{}]*)\}",
        r"\n\1 — \2\n",
        source,
    )
    source = _replace_tex_hrefs(source)
    source = re.sub(r"\\url\{([^{}]*)\}", r" \1 ", source)
    source = re.sub(r"\\raisebox\{[^{}]*\}", "", source)
    source = re.sub(r"\\item\b", "- ", source)
    source = re.sub(
        r"\\begin\{(itemize|enumerate)\}\[[^\]]*\]",
        r"\\begin{\1}",
        source,
    )
    source = re.sub(r"\\(?:begin|end)\{[^{}]*\}", "\n", source)
    source = re.sub(r"\\\\(?:\[[^\]]*\])?", "\n", source)
    source = re.sub(r"\\(?:textbf|textit|emph|underline)\{([^{}]*)\}", r" \1 ", source)
    source = re.sub(r"\\[a-zA-Z@]+(?:\[[^\]]*\])?", " ", source)
    source = re.sub(r"(?<!\\)\s*&\s*", " | ", source)
    source = re.sub(r"\\([%&_#$])", r"\1", source)
    source = source.replace("~", " ")
    source = source.replace("{", "").replace("}", "").replace("$", "")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in source.splitlines()]
    lines = [
        line
        for line in lines
        if line and not line.lower().startswith("last updated:")
    ]
    return "\n".join(lines)


def extract_odt(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        document = ElementTree.fromstring(archive.read("content.xml"))
    paragraphs = []
    for element in document.iter():
        if element.tag.endswith(("}p", "}h")):
            text = "".join(element.itertext()).strip()
            if text:
                paragraphs.append(text)
    return "\n".join(paragraphs)


def extract_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".tex":
        return tex_to_text(path.read_text(encoding="utf-8-sig"))
    if suffix == ".txt":
        return path.read_text(encoding="utf-8-sig", errors="replace")
    if suffix == ".docx":
        from docx import Document
        from docx.opc.exceptions import PackageNotFoundError

        try:
            document = Document(path)
        except PackageNotFoundError as error:
            raise ValueError(f"{path.name} is not a readable Word document.") from error
        paragraphs = [paragraph.text for paragraph in document.paragraphs if paragraph.text.strip()]
        for table in document.tables:
            for row in table.rows:
                paragraphs.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(paragraphs)
    if suffix == ".pdf":
        import pymupdf

        with pymupdf.open(path) as document:
            return "\n".join(page.get_text() for page in document)
    if suffix == ".odt":
        return extract_odt(path)
    if suffix == ".rtf":
        from striprtf.striprtf import rtf_to_text

        return rtf_to_text(path.read_text(encoding="utf-8", errors="replace"))
    raise ValueError(f"Unsupported input format: {suffix or '(no extension)'}")


def parse_imported_text(text: str) -> dict[str, str]:
    """Split recognizable CV headings into editable sections without discarding text."""
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    result = empty_document()
    active_section: str | None = None
    before_sections: list[str] = []
    section_lines: dict[str, list[str]] = {field: [] for field in FIELD_LABELS}
    found_section = False

    for line in lines:
        heading = re.sub(r"[:\s]+$", "", line).strip().lower()
        normalized_heading = re.sub(r"\s+", " ", heading)
        if normalized_heading in SECTION_ALIASES:
            active_section = SECTION_ALIASES[normalized_heading]
            found_section = True
            continue
        if active_section:
            section_lines[active_section].append(line)
        else:
            before_sections.append(line)

    if before_sections:
        result["name"] = before_sections[0]
        if found_section:
            contact = " | ".join(before_sections[1:])
            result["contact"] = re.sub(r"(?:\s*\|\s*){2,}", " | ", contact).strip(" |")
        else:
            result["contact"] = before_sections[1] if len(before_sections) > 1 else ""
        if not found_section and len(before_sections) > 2:
            section_lines["summary"].extend(before_sections[2:])

    for field, content in section_lines.items():
        result[field] = "\n".join(content).strip()

    if not before_sections and not found_section and lines:
        result["summary"] = "\n".join(lines)
    return result


def _latex_escape(text: str) -> str:
    replacements = {
        "\\": r"\textbackslash{}",
        "&": r"\&",
        "%": r"\%",
        "$": r"\$",
        "#": r"\#",
        "_": r"\_",
        "{": r"\{",
        "}": r"\}",
    }
    return "".join(replacements.get(character, character) for character in text)


def _experience_items(content: str) -> list[tuple[str, str, str]]:
    items = []
    for raw_line in content.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("- "):
            items.append(("bullet", line[2:].strip(), ""))
        elif line.endswith(":"):
            items.append(("group", line[:-1].strip(), ""))
        elif " — " in line or " | " in line:
            separator = " — " if " — " in line else " | "
            title, date = line.rsplit(separator, 1)
            items.append(("job", title.strip(), date.strip()))
        else:
            items.append(("text", line, ""))
    return items


def _split_labeled_line(line: str) -> tuple[str, str]:
    if " | " in line:
        label, value = line.split(" | ", 1)
        return label.strip().rstrip(":"), value.strip()
    if ":" in line:
        label, value = line.split(":", 1)
        if len(label.strip()) <= 40:
            return label.strip(), value.strip()
    return "", line.removeprefix("- ").strip()


def _skill_row(line: str) -> tuple[str, str, bool]:
    line = line.strip()
    label, value = _split_labeled_line(line)
    is_bullet = line.startswith("- ") or not label
    return label, value, is_bullet


def _education_row(line: str) -> tuple[str, str, str]:
    parts = [part.strip() for part in line.split("|")]
    if len(parts) >= 2:
        year, qualification = parts[:2]
        result = parts[2] if len(parts) > 2 else ""
        if re.fullmatch(r"\d{4}", year):
            return year, qualification, result
    year_match = re.match(r"^(\d{4})\s+[—-]\s+(.+)$", line)
    if year_match:
        return year_match.group(1), year_match.group(2).strip(), ""
    return "", line.removeprefix("- ").strip(), ""


def _preview_field_at_y(
    regions: list[tuple[float, float, str]],
    position: float,
) -> str | None:
    if not regions:
        return None
    for top, bottom, field in regions:
        if top <= position <= bottom:
            return field
    return min(
        regions,
        key=lambda region: min(abs(position - region[0]), abs(position - region[1])),
    )[2]


def _preview_page_width(viewport_width: int) -> int:
    return min(595, max(1, viewport_width - 36))


def _experience_tex(content: str) -> list[str]:
    output: list[str] = []
    bullets_open = False
    for kind, first, second in _experience_items(content):
        if kind != "bullet" and bullets_open:
            output.append(r"\end{itemize}")
            bullets_open = False
        if kind == "group":
            output.append(r"\textbf{" + _latex_escape(first) + r":}\par")
        elif kind == "job":
            output.extend(
                [
                    r"\begin{tabularx}{\linewidth}{@{}X r@{}}",
                    r"\textbf{" + _latex_escape(first) + "} & " + _latex_escape(second) + r" \\[3pt]",
                    r"\end{tabularx}",
                ]
            )
        elif kind == "bullet":
            if not bullets_open:
                output.append(
                    r"\begin{itemize}[nosep,after=\strut,leftmargin=1em,itemsep=3pt,label=--]"
                )
                bullets_open = True
            output.append(r"\item " + _latex_escape(first))
        else:
            output.append(_latex_escape(first) + r"\par")
    if bullets_open:
        output.append(r"\end{itemize}")
    return output


def _skills_tex(content: str) -> list[str]:
    rows = []
    for line in content.splitlines():
        line = line.strip()
        if not line:
            continue
        label, value, is_bullet = _skill_row(line)
        prefix = "-- " if is_bullet else ""
        rows.append(
            _latex_escape(label)
            + " & "
            + prefix
            + _latex_escape(value)
            + r" \\"
        )
    if not rows:
        return []
    return [
        r"\begin{tabularx}{\linewidth}{@{}>{\raggedright\arraybackslash\bfseries}p{0.22\textwidth} X@{}}",
        *rows,
        r"\end{tabularx}",
    ]


def _education_tex(content: str) -> list[str]:
    rows = []
    for line in content.splitlines():
        line = line.strip()
        if not line:
            continue
        year, qualification, result = _education_row(line)
        rows.append(
            r"\textbf{" + _latex_escape(year) + "} & "
            + _latex_escape(qualification)
            + " & "
            + _latex_escape(result)
            + r" \\"
        )
    if not rows:
        return []
    return [
        r"\begin{tabularx}{\linewidth}{@{}>{\bfseries}p{0.08\textwidth} X r@{}}",
        *rows,
        r"\end{tabularx}",
    ]


def generate_tex(document: dict[str, str]) -> str:
    lines = [
        r"\documentclass[a4paper,12pt]{article}",
        r"\usepackage{url}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage{lmodern}",
        r"\usepackage[dvipsnames]{xcolor}",
        r"\usepackage[margin=0.7in]{geometry}",
        r"\usepackage{array}",
        r"\usepackage{tabularx}",
        r"\usepackage{enumitem}",
        r"\usepackage{titlesec}",
        r"\usepackage[unicode,draft=false]{hyperref}",
        r"\definecolor{linkcolour}{rgb}{0,0.2,0.6}",
        r"\hypersetup{colorlinks,breaklinks,urlcolor=linkcolour,linkcolor=linkcolour}",
        r"\titleformat{\section}{\Large\bfseries\raggedright}{}{0em}{}[\titlerule]",
        r"\titlespacing{\section}{0pt}{8pt}{6pt}",
        r"\setlength{\parindent}{0pt}",
        r"\setlength{\parskip}{3pt}",
        r"\setlist[itemize]{leftmargin=1.2em,itemsep=2pt,topsep=2pt}",
        r"\pagestyle{empty}",
        r"\begin{document}",
        r"\begin{center}",
        r"{\Huge\bfseries " + _latex_escape(document.get("name", "").strip()) + r"}\\[4pt]",
        r"\small " + _latex_escape(document.get("contact", "").strip()),
        r"\end{center}",
        "",
    ]
    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        lines.extend([rf"\section*{{{title}}}"])
        if field == "experience":
            lines.extend(_experience_tex(content))
        elif field == "skills":
            lines.extend(_skills_tex(content))
        elif field == "education":
            lines.extend(_education_tex(content))
        else:
            lines.extend(
                _latex_escape(item.strip()) + r"\par"
                for item in content.splitlines()
                if item.strip()
            )
        lines.append("")
    lines.extend([r"\vfill", r"\centering{\footnotesize Last updated: \today}"])
    lines.append(r"\end{document}")
    return "\n".join(lines) + "\n"


def export_pdf(document: dict[str, str], destination: Path) -> None:
    """Render a portable PDF without requiring an installed TeX distribution."""
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import inch
    from reportlab.platypus import Flowable, HRFlowable, Paragraph, SimpleDocTemplate, Table, TableStyle
    from xml.sax.saxutils import escape

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ResumeTitle",
        parent=styles["Title"],
        fontName="Times-Bold",
        fontSize=24,
        leading=27,
        textColor=colors.black,
        alignment=TA_CENTER,
        spaceAfter=3,
    )
    contact_style = ParagraphStyle(
        "ResumeContact",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontSize=8.5,
        leading=11,
        spaceAfter=10,
    )
    section_style = ParagraphStyle(
        "ResumeSection",
        parent=styles["Heading2"],
        fontName="Times-Bold",
        fontSize=13,
        leading=15,
        textColor=colors.black,
        spaceBefore=7,
        spaceAfter=3,
    )
    body_style = ParagraphStyle(
        "ResumeBody",
        parent=styles["BodyText"],
        fontSize=9,
        leading=11.5,
        spaceAfter=2,
    )
    group_style = ParagraphStyle(
        "ResumeExperienceGroup",
        parent=body_style,
        fontName="Times-Bold",
        spaceBefore=3,
        spaceAfter=2,
    )
    date_style = ParagraphStyle(
        "ResumeDate",
        parent=body_style,
        fontName="Times-Roman",
        alignment=TA_RIGHT,
    )
    story: list[Flowable] = [
        Paragraph(escape(document.get("name", "").strip()) or "Your Name", title_style),
        Paragraph(
            escape(document.get("contact", "").strip()).replace("\n", " | "),
            contact_style,
        ),
    ]
    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        story.append(Paragraph(escape(title), section_style))
        story.append(HRFlowable(width="100%", thickness=0.6, color=colors.black, spaceAfter=5))
        if field == "experience":
            for kind, first, second in _experience_items(content):
                if kind == "group":
                    story.append(Paragraph(escape(first) + ":", group_style))
                elif kind == "job":
                    story.append(
                        Table(
                            [[
                                Paragraph("<b>" + escape(first) + "</b>", body_style),
                                Paragraph(escape(second), date_style),
                            ]],
                            colWidths=[5.7 * inch, 1.1 * inch],
                            style=TableStyle(
                                [
                                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                                    ("TOPPADDING", (0, 0), (-1, -1), 1),
                                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                                ]
                            ),
                        )
                    )
                else:
                    story.append(
                        Paragraph(
                            escape(first),
                            body_style,
                            bulletText="--" if kind == "bullet" else None,
                        )
                    )
        elif field == "skills":
            rows = []
            for line in content.splitlines():
                if line.strip():
                    label, value, is_bullet = _skill_row(line)
                    rows.append(
                        [
                            Paragraph("<b>" + escape(label) + "</b>", body_style),
                            Paragraph(
                                escape(value),
                                body_style,
                                bulletText="--" if is_bullet else None,
                            ),
                        ]
                    )
            if rows:
                story.append(
                    Table(
                        rows,
                        colWidths=[1.55 * inch, 5.25 * inch],
                        style=TableStyle(
                            [
                                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                                ("TOPPADDING", (0, 0), (-1, -1), 1),
                                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                            ]
                        ),
                    )
                )
        elif field == "education":
            rows = []
            for line in content.splitlines():
                if line.strip():
                    year, qualification, result = _education_row(line.strip())
                    rows.append(
                        [
                            Paragraph("<b>" + escape(year) + "</b>", body_style),
                            Paragraph(escape(qualification), body_style),
                            Paragraph(escape(result), date_style),
                        ]
                    )
            if rows:
                story.append(
                    Table(
                        rows,
                        colWidths=[0.6 * inch, 5.15 * inch, 1.05 * inch],
                        style=TableStyle(
                            [
                                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                                ("TOPPADDING", (0, 0), (-1, -1), 2),
                                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                            ]
                        ),
                    )
                )
        else:
            for line in content.splitlines():
                if line.strip():
                    story.append(Paragraph(escape(line.strip()), body_style))
    story.extend(
        [
            HRFlowable(width="100%", thickness=0.3, color=colors.HexColor("#94a3b8"), spaceBefore=8),
            Paragraph(
                f"<font size='8'>Last updated: {date.today().strftime('%B')} {date.today().day}, {date.today().year}</font>",
                ParagraphStyle("ResumeFooter", parent=body_style, alignment=TA_CENTER),
            ),
        ]
    )
    SimpleDocTemplate(
        str(destination),
        pagesize=A4,
        rightMargin=0.7 * inch,
        leftMargin=0.7 * inch,
        topMargin=0.55 * inch,
        bottomMargin=0.55 * inch,
        title=document.get("name", "ResumeForge CV"),
        author="ResumeForge",
    ).build(story)


def export_pdf_with_latex(
    document: dict[str, str],
    destination: Path,
    compiler: str,
) -> None:
    """Compile the generated TeX template in a temporary directory."""
    with tempfile.TemporaryDirectory(prefix="resumeforge-") as directory:
        working_directory = Path(directory)
        source = working_directory / "ResumeForge.tex"
        source.write_text(generate_tex(document), encoding="utf-8")
        _compile_latex_source(
            source,
            destination,
            compiler,
            working_directory,
            include_synctex=False,
        )


def export_pdf_with_synctex(
    document: dict[str, str],
    destination: Path,
    compiler: str,
) -> Path:
    """Compile a PDF and keep its LaTeX source and SyncTeX map beside it."""
    sync_path = destination.with_suffix(".synctex.gz")
    if sync_path.exists() and not destination.exists():
        raise FileExistsError(
            f"Refusing to overwrite an existing SyncTeX file: {sync_path}"
        )
    source_text = generate_tex(document)
    source_stem = f"{destination.stem}.resumeforge"
    source = destination.with_name(f"{source_stem}.tex")
    suffix = 2
    while source.exists() and source.read_text(encoding="utf-8") != source_text:
        source = destination.with_name(f"{source_stem}-{suffix}.tex")
        suffix += 1
    source.write_text(source_text, encoding="utf-8")
    with tempfile.TemporaryDirectory(prefix="resumeforge-") as directory:
        _compile_latex_source(
            source,
            destination,
            compiler,
            Path(directory),
            include_synctex=True,
        )
    return source


def _compile_latex_source(
    source: Path,
    destination: Path,
    compiler: str,
    working_directory: Path,
    *,
    include_synctex: bool,
) -> None:
    destination_existed = destination.exists()
    arguments = [
        compiler,
        "-halt-on-error",
        "-interaction=nonstopmode",
    ]
    if include_synctex:
        arguments.append("-synctex=1")
    arguments.extend(
        [
            f"-output-directory={working_directory}",
            str(source),
        ]
    )
    result = subprocess.run(
        arguments,
        cwd=working_directory,
        capture_output=True,
        text=True,
        timeout=90,
        check=False,
    )
    output_pdf = working_directory / f"{source.stem}.pdf"
    if result.returncode or not output_pdf.is_file():
        details = (result.stdout + "\n" + result.stderr).strip()
        raise RuntimeError(
            "LaTeX could not compile this CV."
            + (f"\n\n{details[-3000:]}" if details else "")
        )
    output_synctex: Path | None = None
    if include_synctex:
        output_synctex = working_directory / f"{source.stem}.synctex.gz"
        if not output_synctex.is_file():
            raise RuntimeError("LaTeX did not produce the requested SyncTeX map.")
        destination_synctex = destination.with_suffix(".synctex.gz")
        if destination_synctex.exists() and not destination_existed:
            raise FileExistsError(
                f"Refusing to overwrite an existing SyncTeX file: {destination_synctex}"
            )
    shutil.copy2(output_pdf, destination)
    if output_synctex:
        shutil.copy2(output_synctex, destination.with_suffix(".synctex.gz"))


def export_docx(document: dict[str, str], destination: Path) -> None:
    """Write the editable CV fields to a Word document."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
    from docx.table import Table as DocxTable
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    output = Document()
    section = output.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    normal = output.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10)

    name = output.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = name.add_run(document.get("name", "").strip() or "Your Name")
    run.bold = True
    run.font.size = Pt(24)
    run.font.name = "Times New Roman"
    if document.get("contact", "").strip():
        contact = output.add_paragraph(document["contact"].strip())
        contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in contact.runs:
            run.font.size = Pt(9)

    def remove_table_borders(table: DocxTable) -> None:
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{edge}")
            border.set(qn("w:val"), "nil")
            borders.append(border)
        table._tbl.tblPr.append(borders)

    def add_section(title: str) -> None:
        heading = output.add_paragraph()
        heading.paragraph_format.space_before = Pt(7)
        heading.paragraph_format.space_after = Pt(2)
        run = heading.add_run(title)
        run.bold = True
        run.font.size = Pt(14)
        run.font.name = "Times New Roman"
        paragraph_borders = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "3")
        bottom.set(qn("w:color"), "000000")
        paragraph_borders.append(bottom)
        heading._p.get_or_add_pPr().append(paragraph_borders)

    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        add_section(title)
        if field == "experience":
            for kind, first, second in _experience_items(content):
                if kind == "group":
                    group = output.add_paragraph()
                    group.paragraph_format.space_before = Pt(3)
                    run = group.add_run(first + ":")
                    run.bold = True
                elif kind == "job":
                    table = output.add_table(rows=1, cols=2)
                    table.autofit = False
                    table.columns[0].width = Inches(5.5)
                    table.columns[1].width = Inches(1.3)
                    title_cell, date_cell = table.rows[0].cells
                    title_cell.width = Inches(5.5)
                    date_cell.width = Inches(1.3)
                    title_cell.paragraphs[0].add_run(first).bold = True
                    date_paragraph = date_cell.paragraphs[0]
                    date_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    date_paragraph.add_run(second)
                    remove_table_borders(table)
                elif kind == "bullet":
                    output.add_paragraph(first, style="List Bullet")
                else:
                    output.add_paragraph(first)
        elif field == "skills":
            rows = [
                _skill_row(line)
                for line in content.splitlines()
                if line.strip()
            ]
            table = output.add_table(rows=0, cols=2)
            table.autofit = False
            table.columns[0].width = Inches(1.55)
            table.columns[1].width = Inches(5.25)
            for label, value, is_bullet in rows:
                cells = table.add_row().cells
                cells[0].width = Inches(1.55)
                cells[1].width = Inches(5.25)
                if label:
                    cells[0].paragraphs[0].add_run(label + ":").bold = True
                cells[1].text = ("-- " if is_bullet else "") + value
            remove_table_borders(table)
        elif field == "education":
            table = output.add_table(rows=0, cols=3)
            table.autofit = False
            for width, column in ((0.6, 0), (5.15, 1), (1.05, 2)):
                table.columns[column].width = Inches(width)
            for line in content.splitlines():
                if not line.strip():
                    continue
                year, qualification, result = _education_row(line.strip())
                cells = table.add_row().cells
                for cell, width in zip(cells, (0.6, 5.15, 1.05)):
                    cell.width = Inches(width)
                cells[0].paragraphs[0].add_run(year).bold = True
                cells[1].text = qualification
                cells[2].text = result
                cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            remove_table_borders(table)
        else:
            for line in content.splitlines():
                if line.strip():
                    output.add_paragraph(line.strip())
    footer = output.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.space_before = Pt(8)
    run = footer.add_run(
        f"Last updated: {date.today().strftime('%B')} {date.today().day}, {date.today().year}"
    )
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(100, 100, 100)
    output.save(destination)


class ResumeForgeApp:
    """Tk desktop interface for importing, editing, and exporting a CV."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("1180x800")
        self.root.minsize(900, 620)
        self.root.configure(bg="#f3f5f8")
        self.document = empty_document()
        self.project_path: Path | None = None
        self.widgets: dict[str, tk.Text | ttk.Entry] = {}
        self.editor_tabs: dict[str, ttk.Frame] = {}
        self._preview_regions: list[tuple[float, float, str]] = []
        self._preview_pages: list[tuple[float, float, float, float]] = []
        self.render_job: str | None = None
        self.dirty = False
        self._configure_style()
        self._build_menu()
        self._build_ui()
        self._set_document(self.document)
        self._refresh_preview()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("TFrame", background="#f3f5f8")
        style.configure("TLabel", background="#f3f5f8", foreground="#24334a")
        style.configure("Title.TLabel", font=("TkDefaultFont", 19, "bold"), foreground="#183153")
        style.configure("Hint.TLabel", font=("TkDefaultFont", 9), foreground="#64748b")
        style.configure("TButton", padding=(10, 7))
        style.configure("Accent.TButton", background="#183153", foreground="white")
        style.map("Accent.TButton", background=[("active", "#27466f")])
        style.configure("TNotebook", background="#f3f5f8", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(12, 8))

    def _build_menu(self) -> None:
        menu = tk.Menu(self.root)
        file_menu = tk.Menu(menu, tearoff=False)
        file_menu.add_command(label="Import CV…", command=self.import_cv, accelerator="⌘/Ctrl+O")
        file_menu.add_command(label="Open ResumeForge project…", command=self.open_project)
        file_menu.add_command(label="Save project", command=self.save_project, accelerator="⌘/Ctrl+S")
        file_menu.add_command(label="Save project as…", command=self.save_project_as)
        file_menu.add_separator()
        file_menu.add_command(label="Export PDF…", command=self.export_pdf_dialog)
        file_menu.add_command(
            label="Export PDF with SyncTeX source…",
            command=self.export_synctex_pdf_dialog,
        )
        file_menu.add_command(label="Export Word document…", command=self.export_docx_dialog)
        file_menu.add_command(label="Export LaTeX source…", command=self.export_tex_dialog)
        menu.add_cascade(label="File", menu=file_menu)
        self.root.config(menu=menu)
        self.root.bind_all("<Control-s>", lambda _event: self.save_project())
        self.root.bind_all("<Control-o>", lambda _event: self.import_cv())
        if sys.platform == "darwin":
            self.root.bind_all("<Command-s>", lambda _event: self.save_project())
            self.root.bind_all("<Command-o>", lambda _event: self.import_cv())
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=(22, 18, 22, 12))
        outer.pack(fill="both", expand=True)
        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 14))
        ttk.Label(header, text="ResumeForge", style="Title.TLabel").pack(side="left")
        ttk.Label(
            header,
            text="A classic, professional CV layout—edit the content; we handle the formatting.",
            style="Hint.TLabel",
        ).pack(side="left", padx=(14, 0), pady=(8, 0))
        actions = ttk.Frame(header)
        actions.pack(side="right")
        ttk.Button(actions, text="Import CV", command=self.import_cv).pack(side="left", padx=3)
        ttk.Button(actions, text="Save project", command=self.save_project).pack(side="left", padx=3)
        ttk.Button(
            actions,
            text="Export PDF",
            style="Accent.TButton",
            command=self.export_pdf_dialog,
        ).pack(side="left", padx=(3, 0))

        panes = ttk.Panedwindow(outer, orient="horizontal")
        panes.pack(fill="both", expand=True)
        editor_frame = ttk.Frame(panes, padding=(0, 0, 10, 0))
        preview_frame = ttk.Frame(panes, padding=(10, 0, 0, 0))
        panes.add(editor_frame, weight=1)
        panes.add(preview_frame, weight=1)

        ttk.Label(editor_frame, text="Your CV", font=("TkDefaultFont", 13, "bold")).pack(
            anchor="w", pady=(0, 7)
        )
        ttk.Label(
            editor_frame,
            text="Edit the content here. The preview updates as you type.",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(0, 10))
        notebook = ttk.Notebook(editor_frame)
        notebook.pack(fill="both", expand=True)
        self.editor_notebook = notebook
        self._add_profile_tab(notebook)
        for field in ("summary", "experience", "education", "skills"):
            tab = ttk.Frame(notebook, padding=12)
            self.editor_tabs[field] = tab
            notebook.add(tab, text=FIELD_LABELS[field])
            ttk.Label(
                tab,
                text=self._field_hint(field),
                style="Hint.TLabel",
                wraplength=440,
            ).pack(anchor="w", pady=(0, 9))
            text = tk.Text(
                tab,
                wrap="word",
                undo=True,
                font=("TkDefaultFont", 11),
                relief="solid",
                borderwidth=1,
                padx=10,
                pady=9,
                height=14,
            )
            text.pack(fill="both", expand=True)
            text.bind("<KeyRelease>", self._on_edit)
            self.widgets[field] = text
        ttk.Label(preview_frame, text="Live preview", font=("TkDefaultFont", 13, "bold")).pack(
            anchor="w", pady=(0, 7)
        )
        ttk.Label(
            preview_frame,
            text="Click anywhere on a page to jump to its nearest editor section.",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(0, 10))
        canvas_frame = ttk.Frame(preview_frame)
        canvas_frame.pack(fill="both", expand=True)
        self.preview = tk.Canvas(
            canvas_frame,
            background="#dce2ea",
            highlightthickness=0,
            yscrollincrement=18,
        )
        scroll = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=scroll.set)
        self.preview.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.preview.bind("<Configure>", lambda _event: self._refresh_preview())
        self.preview.bind("<Button-1>", self._on_preview_click)
        self.preview.configure(cursor="hand2")
        self.status = ttk.Label(outer, text="Ready", style="Hint.TLabel")
        self.status.pack(anchor="w", pady=(8, 0))

    def _add_profile_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        self.editor_tabs["profile"] = tab
        notebook.add(tab, text="Profile")
        for label, field in (("Name", "name"), ("Contact details", "contact")):
            ttk.Label(tab, text=label).pack(anchor="w", pady=(2, 5))
            entry = ttk.Entry(tab, font=("TkDefaultFont", 11))
            entry.pack(fill="x", pady=(0, 14))
            entry.bind("<KeyRelease>", self._on_edit)
            self.widgets[field] = entry
        ttk.Label(
            tab,
            text="Separate profile links, email, phone, and location with | characters.",
            style="Hint.TLabel",
            wraplength=440,
        ).pack(anchor="w")

    @staticmethod
    def _field_hint(field: str) -> str:
        hints = {
            "summary": "A short introduction. Use a new line for each paragraph.",
            "experience": "Use a group label ending in a colon, then one role per line as “Role, Company — Dates”. Add achievements with “- ” bullets.",
            "education": "Use one row per qualification: Year | Degree, Institution | Result.",
            "skills": "Use one row per skill group: Category: details.",
        }
        return hints[field]

    def _get_document(self) -> dict[str, str]:
        data: dict[str, str] = {}
        for field, widget in self.widgets.items():
            if isinstance(widget, tk.Text):
                data[field] = widget.get("1.0", "end-1c").strip()
            else:
                data[field] = widget.get().strip()
        return data

    def _set_document(self, document: dict[str, str]) -> None:
        for field, widget in self.widgets.items():
            value = document.get(field, "")
            if isinstance(widget, tk.Text):
                widget.delete("1.0", "end")
                widget.insert("1.0", value)
            else:
                widget.delete(0, "end")
                widget.insert(0, value)
        self.document = {field: document.get(field, "") for field in FIELDS}
        self.dirty = False
        self._update_title()

    def _on_edit(self, _event: tk.Event | None = None) -> None:
        self.dirty = True
        self._update_title()
        if self.render_job:
            self.root.after_cancel(self.render_job)
        self.render_job = self.root.after(180, self._refresh_preview)

    def _on_preview_click(self, event: tk.Event) -> None:
        x = self.preview.canvasx(event.x)
        y = self.preview.canvasy(event.y)
        if not any(
            left <= x <= right and top <= y <= bottom
            for left, top, right, bottom in self._preview_pages
        ):
            return
        field = _preview_field_at_y(self._preview_regions, y)
        if field is None:
            return
        tab = self.editor_tabs[field]
        self.editor_notebook.select(tab)
        target_field = "name" if field == "profile" else field
        self.widgets[target_field].focus_set()
        label = "Profile" if field == "profile" else FIELD_LABELS[field]
        self.status.configure(text=f"Jumped to {label} from the live preview")

    def _update_title(self) -> None:
        marker = " •" if self.dirty else ""
        filename = f" — {self.project_path.name}" if self.project_path else ""
        self.root.title(f"{APP_NAME}{filename}{marker}")

    def _refresh_preview(self) -> None:
        self.render_job = None
        self.document = self._get_document() if self.widgets else self.document
        canvas = self.preview
        canvas.delete("all")
        self._preview_regions = []
        self._preview_pages = []
        canvas_width = max(canvas.winfo_width(), 1)
        page_width = _preview_page_width(canvas_width)
        scale = page_width / 595
        page_height = 842 * scale
        x_left = (canvas_width - page_width) / 2
        margin = 48 * scale
        page_number = 0
        content_left = x_left + margin
        content_right = x_left + page_width - margin
        content_width = content_right - content_left
        text_font = tkfont.Font(family="Times", size=max(7, round(9 * scale)))
        job_font = tkfont.Font(
            family="Times", size=max(7, round(9.5 * scale)), weight="bold"
        )
        section_font = tkfont.Font(
            family="Times", size=max(9, round(13 * scale)), weight="bold"
        )
        group_font = tkfont.Font(
            family="Times", size=max(8, round(10 * scale)), weight="bold"
        )
        name_font = tkfont.Font(
            family="Times", size=max(16, round(25 * scale)), weight="bold"
        )
        contact_font = tkfont.Font(family="Times", size=max(7, round(8 * scale)))
        date_font = tkfont.Font(family="Times", size=max(7, round(8 * scale)))
        y = 18

        def new_page() -> float:
            nonlocal page_number, y
            page_number += 1
            top = 18 + (page_number - 1) * (page_height + 18)
            canvas.create_rectangle(
                x_left,
                top,
                x_left + page_width,
                top + page_height,
                fill="white",
                outline="#cbd5e1",
            )
            self._preview_pages.append(
                (x_left, top, x_left + page_width, top + page_height)
            )
            y = top + margin
            return top + margin

        def page_bottom() -> float:
            page_top = 18 + (page_number - 1) * (page_height + 18)
            return page_top + page_height - margin

        def ensure_space(current_y: float, height: float) -> float:
            if current_y + height > page_bottom():
                return new_page()
            return current_y

        def draw_wrapped(
            text: str,
            x: float,
            current_y: float,
            width: float,
            font: tkfont.Font,
            *,
            fill: str = "#202020",
            anchor: Literal[
                "nw", "n", "ne", "w", "center", "e", "sw", "s", "se"
            ] = "nw",
        ) -> float:
            item = canvas.create_text(
                x,
                current_y,
                text=text,
                font=font,
                fill=fill,
                anchor=anchor,
                width=width,
            )
            bounds = canvas.bbox(item)
            if bounds and bounds[3] > page_bottom() and current_y > page_bottom() - page_height + 2 * margin:
                canvas.delete(item)
                current_y = new_page()
                item = canvas.create_text(
                    x,
                    current_y,
                    text=text,
                    font=font,
                    fill=fill,
                    anchor=anchor,
                    width=width,
                )
                bounds = canvas.bbox(item)
            return (bounds[3] if bounds else current_y + font.metrics("linespace")) + 3 * scale

        y = new_page()
        profile_top = y
        center = x_left + page_width / 2
        canvas.create_text(
            center,
            y,
            text=self.document.get("name", "").strip() or "Your Name",
            font=name_font,
            fill="#111111",
            anchor="n",
        )
        y += name_font.metrics("linespace") + 4 * scale
        contact = self.document.get("contact", "").strip()
        if contact:
            canvas.create_text(
                center,
                y,
                text=contact.replace("\n", " | "),
                font=contact_font,
                fill="#222222",
                anchor="n",
                width=page_width - 2 * margin,
                justify="center",
            )
            y += contact_font.metrics("linespace") + 10 * scale
        self._preview_regions.append((profile_top, y, "profile"))
        for field, title in FIELD_LABELS.items():
            content = self.document.get(field, "").strip()
            if not content:
                continue
            y = ensure_space(y, 38 * scale)
            field_top = y
            heading = canvas.create_text(
                content_left,
                y,
                text=title,
                font=section_font,
                fill="#111111",
                anchor="nw",
            )
            heading_bounds = canvas.bbox(heading)
            heading_bottom = heading_bounds[3] if heading_bounds else y + section_font.metrics("linespace")
            canvas.create_line(
                content_left,
                heading_bottom + 3 * scale,
                content_right,
                heading_bottom + 3 * scale,
                fill="#222222",
                width=max(1, round(scale)),
            )
            y = heading_bottom + 8 * scale
            if field == "experience":
                for kind, first, second in _experience_items(content):
                    if kind == "group":
                        y = ensure_space(y, group_font.metrics("linespace") + 5 * scale)
                        y = draw_wrapped(
                            first + ":",
                            content_left,
                            y,
                            content_width,
                            group_font,
                        )
                    elif kind == "job":
                        date_width = min(
                            max(date_font.measure(second) + 2 * scale, 68 * scale),
                            content_width * 0.42,
                        )
                        title_width = content_width - date_width - 8 * scale
                        y = ensure_space(y, job_font.metrics("linespace") + 5 * scale)
                        title_item = canvas.create_text(
                            content_left,
                            y,
                            text=first,
                            font=job_font,
                            fill="#202020",
                            anchor="nw",
                            width=title_width,
                        )
                        date_item = canvas.create_text(
                            content_right,
                            y,
                            text=second,
                            font=date_font,
                            fill="#202020",
                            anchor="ne",
                            width=date_width,
                        )
                        title_bounds = canvas.bbox(title_item)
                        date_bounds = canvas.bbox(date_item)
                        if title_bounds and title_bounds[3] > page_bottom():
                            canvas.delete(title_item)
                            canvas.delete(date_item)
                            y = new_page()
                            title_item = canvas.create_text(
                                content_left,
                                y,
                                text=first,
                                font=job_font,
                                fill="#202020",
                                anchor="nw",
                                width=title_width,
                            )
                            date_item = canvas.create_text(
                                content_right,
                                y,
                                text=second,
                                font=date_font,
                                fill="#202020",
                                anchor="ne",
                                width=date_width,
                            )
                            title_bounds = canvas.bbox(title_item)
                            date_bounds = canvas.bbox(date_item)
                        y = max(
                            title_bounds[3] if title_bounds else y + job_font.metrics("linespace"),
                            date_bounds[3] if date_bounds else y + date_font.metrics("linespace"),
                        ) + 3 * scale
                    elif kind == "bullet":
                        y = draw_wrapped(
                            "--  " + first,
                            content_left + 10 * scale,
                            y,
                            content_width - 10 * scale,
                            text_font,
                        )
                    else:
                        y = draw_wrapped(first, content_left, y, content_width, text_font)
            elif field == "skills":
                label_width = content_width * 0.22
                for line in content.splitlines():
                    if not line.strip():
                        continue
                    label, value, is_bullet = _skill_row(line)
                    y = ensure_space(y, text_font.metrics("linespace") + 5 * scale)
                    label_item = canvas.create_text(
                        content_left,
                        y,
                        text=label + (":" if label else ""),
                        font=group_font,
                        fill="#202020",
                        anchor="nw",
                        width=label_width,
                    )
                    value_item = canvas.create_text(
                        content_left + label_width,
                        y,
                        text=("--  " if is_bullet else "") + value,
                        font=text_font,
                        fill="#202020",
                        anchor="nw",
                        width=content_width - label_width,
                    )
                    label_bounds = canvas.bbox(label_item)
                    value_bounds = canvas.bbox(value_item)
                    y = max(
                        label_bounds[3] if label_bounds else y + text_font.metrics("linespace"),
                        value_bounds[3] if value_bounds else y + text_font.metrics("linespace"),
                    ) + 3 * scale
            elif field == "education":
                year_width = 45 * scale
                result_width = 58 * scale
                for line in content.splitlines():
                    if not line.strip():
                        continue
                    year, qualification, result = _education_row(line.strip())
                    y = ensure_space(y, text_font.metrics("linespace") + 5 * scale)
                    year_item = canvas.create_text(
                        content_left,
                        y,
                        text=year,
                        font=group_font,
                        fill="#202020",
                        anchor="nw",
                        width=year_width,
                    )
                    qualification_item = canvas.create_text(
                        content_left + year_width,
                        y,
                        text=qualification,
                        font=text_font,
                        fill="#202020",
                        anchor="nw",
                        width=content_width - year_width - result_width,
                    )
                    result_item = canvas.create_text(
                        content_right,
                        y,
                        text=result,
                        font=text_font,
                        fill="#202020",
                        anchor="ne",
                        width=result_width,
                    )
                    bounds = [
                        box for box in (
                            canvas.bbox(year_item),
                            canvas.bbox(qualification_item),
                            canvas.bbox(result_item),
                        ) if box
                    ]
                    y = max(box[3] for box in bounds) + 3 * scale if bounds else y + text_font.metrics("linespace")
            else:
                for line in content.splitlines():
                    if line.strip():
                        y = draw_wrapped(line.strip(), content_left, y, content_width, text_font)
            y += 6 * scale
            self._preview_regions.append((field_top, y, field))
        y = ensure_space(y, 20 * scale)
        footer = canvas.create_text(
            center,
            y,
            text=f"Last updated: {date.today().strftime('%B')} {date.today().day}, {date.today().year}",
            font=tkfont.Font(family="Times", size=max(6, round(7 * scale))),
            fill="#64748b",
            anchor="n",
        )
        footer_bounds = canvas.bbox(footer)
        if footer_bounds:
            y = footer_bounds[3]
        total_height = 18 + page_number * (page_height + 18)
        canvas.configure(scrollregion=(0, 0, canvas_width, total_height))
        self.status.configure(
            text=f"{'Unsaved changes • ' if self.dirty else ''}Preview updates as you type"
        )

    def import_cv(self) -> None:
        filename = filedialog.askopenfilename(filetypes=IMPORT_TYPES)
        if not filename:
            return
        path = Path(filename)
        try:
            extracted = extract_text(path)
            imported = parse_imported_text(extracted)
        except (
            OSError,
            UnicodeError,
            ValueError,
            ImportError,
            RuntimeError,
            subprocess.TimeoutExpired,
            zipfile.BadZipFile,
            KeyError,
            ElementTree.ParseError,
        ) as error:
            messagebox.showerror("Could not import CV", str(error), parent=self.root)
            return
        if not any(imported.values()):
            messagebox.showwarning(
                "No text found",
                "No readable text was found in this file. You can still enter your CV manually.",
                parent=self.root,
            )
            return
        self.project_path = None
        self._set_document(imported)
        self.dirty = True
        self._update_title()
        self._refresh_preview()
        self.status.configure(text=f"Imported text from {path.name}. Review and correct the fields.")

    def open_project(self) -> None:
        filename = filedialog.askopenfilename(
            filetypes=(("ResumeForge project", "*.resume.json"), ("JSON", "*.json"))
        )
        if not filename:
            return
        path = Path(filename)
        try:
            payload = json.loads(path.read_text(encoding="utf-8"))
            if payload.get("format") != "resumeforge" or not isinstance(payload.get("document"), dict):
                raise ValueError("This file is not a valid ResumeForge project.")
            if any(not isinstance(payload["document"].get(field, ""), str) for field in FIELDS):
                raise ValueError("Project fields must contain text.")
        except (OSError, json.JSONDecodeError, AttributeError, ValueError) as error:
            messagebox.showerror("Could not open project", str(error), parent=self.root)
            return
        self.project_path = path
        self._set_document(payload["document"])
        self._refresh_preview()
        self.status.configure(text=f"Opened {path.name}")

    def save_project(self) -> None:
        if self.project_path is None:
            self.save_project_as()
            return
        self._write_project(self.project_path)

    def save_project_as(self) -> None:
        filename = filedialog.asksaveasfilename(
            defaultextension=PROJECT_EXTENSION,
            initialfile="my-cv.resume.json",
            filetypes=(("ResumeForge project", "*.resume.json"),),
        )
        if filename:
            self.project_path = Path(filename)
            self._write_project(self.project_path)

    def _write_project(self, path: Path) -> None:
        payload = {"format": "resumeforge", "version": 1, "document": self._get_document()}
        try:
            path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        except OSError as error:
            messagebox.showerror("Could not save project", str(error), parent=self.root)
            return
        self.document = payload["document"]
        self.dirty = False
        self._update_title()
        self.status.configure(text=f"Saved {path.name}")

    def _export_to(self, kind: str) -> None:
        types = {
            "PDF": (".pdf", (("PDF document", "*.pdf"),)),
            "PDF (SyncTeX)": (".pdf", (("PDF document", "*.pdf"),)),
            "Word": (".docx", (("Word document", "*.docx"),)),
            "LaTeX": (".tex", (("LaTeX source", "*.tex"),)),
        }
        extension, filetypes = types[kind]
        filename = filedialog.asksaveasfilename(
            defaultextension=extension,
            initialfile=f"{Path(self.document.get('name') or 'my-cv').stem}{extension}",
            filetypes=filetypes,
        )
        if not filename:
            return
        destination = Path(filename)
        export_note = ""
        try:
            if kind == "PDF (SyncTeX)":
                compiler = shutil.which("pdflatex")
                if not compiler:
                    raise RuntimeError(
                        "SyncTeX export requires pdflatex. Install a LaTeX distribution "
                        "or use the regular PDF export."
                    )
                source = export_pdf_with_synctex(
                    self._get_document(),
                    destination,
                    compiler,
                )
                export_note = (
                    f" (SyncTeX source saved as {source.name}; "
                    f"map saved as {destination.stem}.synctex.gz)"
                )
            elif kind == "PDF":
                compiler = shutil.which("pdflatex")
                if compiler:
                    export_pdf_with_latex(self._get_document(), destination, compiler)
                    export_note = " (compiled from the generated LaTeX template)"
                else:
                    export_pdf(self._get_document(), destination)
                    export_note = " (built-in PDF layout; install a LaTeX distribution for TeX rendering)"
            elif kind == "Word":
                export_docx(self._get_document(), destination)
            else:
                destination.write_text(generate_tex(self._get_document()), encoding="utf-8")
        except (
            OSError,
            ImportError,
            ValueError,
            RuntimeError,
            subprocess.TimeoutExpired,
        ) as error:
            messagebox.showerror(f"Could not export {kind}", str(error), parent=self.root)
            return
        self.status.configure(text=f"Exported {destination.name}{export_note}")

    def export_pdf_dialog(self) -> None:
        self._export_to("PDF")

    def export_synctex_pdf_dialog(self) -> None:
        self._export_to("PDF (SyncTeX)")

    def export_docx_dialog(self) -> None:
        self._export_to("Word")

    def export_tex_dialog(self) -> None:
        self._export_to("LaTeX")

    def _on_close(self) -> None:
        if self.dirty and not messagebox.askyesno(
            "Unsaved changes",
            "Your latest edits have not been saved as a ResumeForge project. Close anyway?",
            parent=self.root,
        ):
            return
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    ResumeForgeApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
