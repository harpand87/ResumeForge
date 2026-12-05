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
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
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


def tex_to_text(source: str) -> str:
    """Extract readable text from common LaTeX CV templates."""
    document_start = source.find(r"\begin{document}")
    if document_start >= 0:
        source = source[document_start + len(r"\begin{document}") :]
    source = re.sub(r"(?m)^\s*%.*$", "", source)
    source = re.sub(r"\\section\*?\{([^{}]*)\}", r"\n\1\n", source)
    source = re.sub(
        r"\\begin\{job(?:short|long)\}\{([^{}]*)\}\{([^{}]*)\}",
        r"\n\1 — \2\n",
        source,
    )
    source = re.sub(r"\\href\{[^{}]*\}\{([^{}]*)\}", r" \1 ", source)
    source = re.sub(r"\\url\{([^{}]*)\}", r" \1 ", source)
    source = re.sub(r"\\item\b", "- ", source)
    source = re.sub(r"\\(?:begin|end)\{[^{}]*\}", "\n", source)
    source = re.sub(r"\\\\(?:\[[^\]]*\])?", "\n", source)
    source = re.sub(r"\\(?:textbf|textit|emph|underline)\{([^{}]*)\}", r" \1 ", source)
    source = re.sub(r"\\[a-zA-Z@]+(?:\[[^\]]*\])?", " ", source)
    source = re.sub(r"\\([%&_#$])", r"\1", source)
    source = source.replace("~", " ")
    source = source.replace("{", "").replace("}", "").replace("$", "")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in source.splitlines()]
    return "\n".join(line for line in lines if line)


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
            result["contact"] = " | ".join(before_sections[1:])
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


def generate_tex(document: dict[str, str]) -> str:
    lines = [
        r"\documentclass[11pt,a4paper]{article}",
        r"\usepackage[margin=0.7in]{geometry}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage{lmodern}",
        r"\usepackage{enumitem}",
        r"\usepackage{hyperref}",
        r"\setlist[itemize]{leftmargin=1.2em,itemsep=2pt,topsep=2pt}",
        r"\pagestyle{empty}",
        r"\begin{document}",
        r"\begin{center}",
        r"{\LARGE\bfseries " + _latex_escape(document.get("name", "").strip()) + r"}\\[4pt]",
        _latex_escape(document.get("contact", "").strip()),
        r"\end{center}",
        "",
    ]
    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        lines.extend([rf"\section*{{{title}}}"])
        items = [line.strip() for line in content.splitlines() if line.strip()]
        if field in ("experience", "education", "skills") and items:
            lines.append(r"\begin{itemize}")
            lines.extend(
                r"\item " + _latex_escape(item.removeprefix("- ").strip())
                for item in items
            )
            lines.append(r"\end{itemize}")
        else:
            lines.extend(_latex_escape(item) + r"\par" for item in items)
        lines.append("")
    lines.append(r"\end{document}")
    return "\n".join(lines) + "\n"


def export_pdf(document: dict[str, str], destination: Path) -> None:
    """Render a portable PDF without requiring an installed TeX distribution."""
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import inch
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
    from xml.sax.saxutils import escape

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ResumeTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=20,
        leading=24,
        textColor=colors.HexColor("#183153"),
        alignment=TA_CENTER,
        spaceAfter=6,
    )
    contact_style = ParagraphStyle(
        "ResumeContact",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontSize=9,
        leading=12,
        spaceAfter=16,
    )
    section_style = ParagraphStyle(
        "ResumeSection",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#183153"),
        spaceBefore=10,
        spaceAfter=5,
    )
    body_style = ParagraphStyle(
        "ResumeBody",
        parent=styles["BodyText"],
        fontSize=9.5,
        leading=13,
        spaceAfter=4,
    )
    story = [
        Paragraph(escape(document.get("name", "").strip()) or "Your Name", title_style),
        Paragraph(escape(document.get("contact", "").strip()).replace("\n", " | "), contact_style),
    ]
    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        story.append(Paragraph(escape(title), section_style))
        for line in content.splitlines():
            line = line.strip()
            if not line:
                continue
            is_bullet = line.startswith("- ")
            paragraph = Paragraph(
                escape(line.removeprefix("- ").strip()).replace("\n", "<br/>"),
                body_style,
                bulletText="•" if is_bullet else None,
            )
            story.append(paragraph)
    SimpleDocTemplate(
        str(destination),
        pagesize=A4,
        rightMargin=0.72 * inch,
        leftMargin=0.72 * inch,
        topMargin=0.62 * inch,
        bottomMargin=0.62 * inch,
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
        result = subprocess.run(
            [
                compiler,
                "-halt-on-error",
                "-interaction=nonstopmode",
                f"-output-directory={working_directory}",
                str(source),
            ],
            cwd=working_directory,
            capture_output=True,
            text=True,
            timeout=90,
            check=False,
        )
        output_pdf = working_directory / "ResumeForge.pdf"
        if result.returncode or not output_pdf.is_file():
            details = (result.stdout + "\n" + result.stderr).strip()
            raise RuntimeError(
                "LaTeX could not compile this CV."
                + (f"\n\n{details[-3000:]}" if details else "")
            )
        shutil.copy2(output_pdf, destination)


def export_docx(document: dict[str, str], destination: Path) -> None:
    """Write the editable CV fields to a Word document."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor

    output = Document()
    section = output.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    normal = output.styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(10)

    name = output.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = name.add_run(document.get("name", "").strip() or "Your Name")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(24, 49, 83)
    if document.get("contact", "").strip():
        contact = output.add_paragraph(document["contact"].strip())
        contact.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for field, title in FIELD_LABELS.items():
        content = document.get(field, "").strip()
        if not content:
            continue
        heading = output.add_heading(title, level=2)
        for run in heading.runs:
            run.font.color.rgb = RGBColor(24, 49, 83)
        for line in content.splitlines():
            line = line.strip()
            if not line:
                continue
            if line.startswith("- "):
                output.add_paragraph(line[2:].strip(), style="List Bullet")
            else:
                output.add_paragraph(line)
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
        self.widgets: dict[str, tk.Widget] = {}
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
            text="A calm, live CV editor. Focus on your story; we handle the formatting.",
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
        self._add_profile_tab(notebook)
        for field in ("summary", "experience", "education", "skills"):
            tab = ttk.Frame(notebook, padding=12)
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
            text="A clean, print-ready layout. Export as PDF or Word when you’re ready.",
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
        self.status = ttk.Label(outer, text="Ready", style="Hint.TLabel")
        self.status.pack(anchor="w", pady=(8, 0))

    def _add_profile_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        notebook.add(tab, text="Profile")
        for label, field in (("Name", "name"), ("Contact details", "contact")):
            ttk.Label(tab, text=label).pack(anchor="w", pady=(2, 5))
            entry = ttk.Entry(tab, font=("TkDefaultFont", 11))
            entry.pack(fill="x", pady=(0, 14))
            entry.bind("<KeyRelease>", self._on_edit)
            self.widgets[field] = entry
        ttk.Label(
            tab,
            text="Tip: include email, phone, city, and profile links on one line.",
            style="Hint.TLabel",
            wraplength=440,
        ).pack(anchor="w")

    @staticmethod
    def _field_hint(field: str) -> str:
        hints = {
            "summary": "A short introduction. Use a new line for each paragraph.",
            "experience": "One achievement or responsibility per line. Start a line with “- ” to make it a bullet.",
            "education": "Add one qualification per line. Start a line with “- ” for a bullet.",
            "skills": "Add one skill or skill group per line. Start a line with “- ” for a bullet.",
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

    def _update_title(self) -> None:
        marker = " •" if self.dirty else ""
        filename = f" — {self.project_path.name}" if self.project_path else ""
        self.root.title(f"{APP_NAME}{filename}{marker}")

    def _refresh_preview(self) -> None:
        self.render_job = None
        self.document = self._get_document() if self.widgets else self.document
        canvas = self.preview
        canvas.delete("all")
        canvas_width = max(canvas.winfo_width(), 520)
        page_width = min(595, canvas_width - 36)
        scale = page_width / 595
        page_height = 842 * scale
        x_left = (canvas_width - page_width) / 2
        y = 18
        margin = 48 * scale
        page_number = 0
        text_font = tkfont.Font(family="Helvetica", size=max(8, round(10 * scale)))
        heading_font = tkfont.Font(
            family="Helvetica", size=max(9, round(12 * scale)), weight="bold"
        )
        name_font = tkfont.Font(
            family="Helvetica", size=max(16, round(24 * scale)), weight="bold"
        )

        def new_page() -> float:
            nonlocal page_number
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
            return top + margin

        y = new_page()
        center = x_left + page_width / 2
        canvas.create_text(
            center,
            y,
            text=self.document.get("name", "").strip() or "Your Name",
            font=name_font,
            fill="#183153",
            anchor="n",
        )
        y += name_font.metrics("linespace") + 6 * scale
        contact = self.document.get("contact", "").strip()
        if contact:
            canvas.create_text(
                center,
                y,
                text=contact.replace("\n", " | "),
                font=text_font,
                fill="#475569",
                anchor="n",
                width=page_width - 2 * margin,
                justify="center",
            )
            y += text_font.metrics("linespace") + 12 * scale
        for field, title in FIELD_LABELS.items():
            content = self.document.get(field, "").strip()
            if not content:
                continue
            if y + 34 * scale > 18 + page_number * (page_height + 18):
                y = new_page()
            canvas.create_text(
                x_left + margin,
                y,
                text=title,
                font=heading_font,
                fill="#183153",
                anchor="nw",
            )
            y += heading_font.metrics("linespace") + 4 * scale
            for line in content.splitlines():
                line = line.strip()
                if not line:
                    continue
                bullet = line.startswith("- ")
                line = ("•  " if bullet else "") + line.removeprefix("- ").strip()
                item = canvas.create_text(
                    x_left + margin + (8 * scale if bullet else 0),
                    y,
                    text=line,
                    font=text_font,
                    fill="#24334a",
                    anchor="nw",
                    width=page_width - 2 * margin - 10 * scale,
                )
                bounds = canvas.bbox(item)
                y = (bounds[3] if bounds else y + text_font.metrics("linespace")) + 4 * scale
                bottom = 18 + (page_number - 1) * (page_height + 18) + page_height - margin
                if y > bottom:
                    y = new_page()
            y += 6 * scale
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
            if kind == "PDF":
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
        except (OSError, ImportError, ValueError, RuntimeError) as error:
            messagebox.showerror(f"Could not export {kind}", str(error), parent=self.root)
            return
        self.status.configure(text=f"Exported {destination.name}{export_note}")

    def export_pdf_dialog(self) -> None:
        self._export_to("PDF")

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
