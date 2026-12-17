import gzip
import shutil
import tempfile
import tkinter as tk
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from tkinter import ttk
from typing import cast
from unittest.mock import Mock, call

from resumeforge import (
    ResumeForgeApp,
    empty_document,
    export_docx,
    export_pdf,
    export_pdf_with_latex,
    export_pdf_with_synctex,
    extract_text,
    _experience_items,
    generate_tex,
    parse_imported_text,
    _preview_field_at_y,
    _preview_page_width,
    tex_to_text,
)


class ResumeForgeCoreTests(unittest.TestCase):
    def test_import_splits_recognized_sections(self) -> None:
        document = parse_imported_text(
            "Alex Morgan\nalex@example.com\n\nSummary\nBuilds useful tools.\n"
            "Work Experience\n- Improved reliability\nEducation\nBSc Computer Science\n"
            "Skills\nPython"
        )
        self.assertEqual(document["name"], "Alex Morgan")
        self.assertEqual(document["contact"], "alex@example.com")
        self.assertEqual(document["summary"], "Builds useful tools.")
        self.assertEqual(document["experience"], "- Improved reliability")
        self.assertEqual(document["education"], "BSc Computer Science")
        self.assertEqual(document["skills"], "Python")

    def test_import_without_headings_preserves_all_text(self) -> None:
        document = parse_imported_text("Alex Morgan\nalex@example.com\nA third line\nA fourth line")
        self.assertEqual(document["name"], "Alex Morgan")
        self.assertEqual(document["contact"], "alex@example.com")
        self.assertEqual(document["summary"], "A third line\nA fourth line")

    def test_latex_import_extracts_cv_text(self) -> None:
        source = (
            r"\begin{document}\textbf{Alex Morgan}"
            r"\section{Summary}Builds \textit{useful} tools."
            r"\begin{jobshort}{Engineer}{2024}"
            r"\item Improved reliability"
            r"\end{jobshort}\end{document}"
        )
        text = tex_to_text(source)
        self.assertIn("Summary", text)
        self.assertIn("Engineer — 2024", text)
        self.assertIn("Improved reliability", text)

    def test_latex_font_commands_do_not_consume_adjacent_name_text(self) -> None:
        text = tex_to_text(
            r"\begin{document}{\Large\textbf{Alex Morgan}}\\"
            r"\section{Summary}Builds reliable software.\end{document}"
        )
        self.assertIn("Alex Morgan", text)
        document = parse_imported_text(text)
        self.assertEqual(document["name"], "Alex Morgan")

    def test_imports_generated_template_tabular_roles_and_bullet_options(self) -> None:
        source = r"""
\begin{document}
\section*{Experience}
\begin{tabularx}{\linewidth}{@{}X r@{}}
\textbf{Engineer, Example Co} & 2022 - Present \\
\end{tabularx}
\begin{itemize}[nosep,after=\strut,leftmargin=1em]
\item Shipped a product.
\end{itemize}
\end{document}
"""
        document = parse_imported_text(tex_to_text(source))
        self.assertNotIn("nosep", document["experience"])
        self.assertEqual(
            _experience_items(document["experience"]),
            [
                ("job", "Engineer, Example Co", "2022 - Present"),
                ("bullet", "Shipped a product.", ""),
            ],
        )

    def test_imports_classic_cv_header_experience_and_table_rows(self) -> None:
        source = r"""
\begin{document}
\pagestyle{empty}
\begin{center}
{\Huge\bfseries Alex Morgan}\\[4pt]
\small
\href{https://example.test/profile}{LinkedIn} \quad $|$ \quad
\href{mailto:alex@example.test}{\raisebox{-0.05\height}\faEnvelope\ alex@example.test} \quad $|$ \quad
\href{tel:+15550100}{\raisebox{-0.05\height}\faMobile\ +1 555 0100}
\end{center}
\section{Summary}
Product-minded engineer.
\section{Work Experience}
\textbf{Technical Work Experience:}
\begin{jobshort}{Engineer, Example Company}{2022 - Present}
\item Improved reliability.
\end{jobshort}
\section{Skills}
\begin{tabularx}{\linewidth}{@{}>{\bfseries}p{0.22\textwidth} X@{}}
ATE: & Test program development.\\
\end{tabularx}
\section{Education}
\begin{tabularx}{\linewidth}{@{}>{\bfseries}p{0.08\textwidth} X r@{}}
2020 & BSc, Example University & (85\%)\\
\end{tabularx}
\end{document}
"""
        document = parse_imported_text(tex_to_text(source))
        self.assertEqual(document["name"], "Alex Morgan")
        self.assertIn("LinkedIn", document["contact"])
        self.assertIn("alex@example.test", document["contact"])
        self.assertNotIn("mailto:", document["contact"])
        self.assertIn("Technical Work Experience:", document["experience"])
        self.assertIn("Engineer, Example Company — 2022 - Present", document["experience"])
        self.assertIn("ATE: | Test program development.", document["skills"])
        self.assertIn("2020 | BSc, Example University | (85%)", document["education"])

    def test_tex_export_escapes_special_characters_and_keeps_editable_content(self) -> None:
        document = empty_document()
        document.update(
            name="Alex & Morgan",
            summary="Build 100% better tools.",
            skills="- C++",
        )
        tex = generate_tex(document)
        self.assertIn(r"Alex \& Morgan", tex)
        self.assertIn(r"100\%", tex)
        self.assertIn("& -- C++", tex)
        self.assertIn(r"\titleformat{\section}", tex)
        self.assertIn(r"\begin{tabularx}", tex)

    def test_preview_click_position_resolves_to_nearest_editor_section(self) -> None:
        regions = [(10.0, 20.0, "summary"), (30.0, 50.0, "experience")]
        self.assertEqual(_preview_field_at_y(regions, 15.0), "summary")
        self.assertEqual(_preview_field_at_y(regions, 26.0), "experience")
        self.assertIsNone(_preview_field_at_y([], 15.0))

    def test_preview_page_width_fits_the_available_viewport(self) -> None:
        self.assertEqual(_preview_page_width(344), 308)
        self.assertEqual(_preview_page_width(700), 595)
        self.assertEqual(_preview_page_width(1), 1)

    def test_preview_click_selects_matching_editor_tab_and_ignores_outside_page(self) -> None:
        app = object.__new__(ResumeForgeApp)
        app.preview = Mock()
        app.preview.canvasx.side_effect = lambda value: value
        app.preview.canvasy.side_effect = lambda value: value
        app._preview_pages = [(0.0, 0.0, 100.0, 100.0)]
        app._preview_regions = [(10.0, 20.0, "experience")]
        tab = cast(ttk.Frame, Mock())
        app.editor_tabs = {"experience": tab}
        notebook = Mock()
        editor = Mock()
        status = Mock()
        app.editor_notebook = notebook
        app.widgets = {"experience": editor}
        app.status = status

        app._on_preview_click(cast(tk.Event, SimpleNamespace(x=25.0, y=15.0)))

        self.assertEqual(notebook.method_calls, [call.select(tab)])
        self.assertEqual(editor.method_calls, [call.focus_set()])
        self.assertEqual(
            status.method_calls,
            [call.configure(text="Jumped to Experience from the live preview")],
        )

        app._on_preview_click(cast(tk.Event, SimpleNamespace(x=110.0, y=15.0)))
        self.assertEqual(notebook.method_calls, [call.select(tab)])

    def test_exports_create_nonempty_pdf_and_word_files(self) -> None:
        document = empty_document()
        document.update(
            name="Alex Morgan",
            contact="alex@example.com",
            summary="A thoughtful engineer.",
            experience="Technical Work Experience:\nEngineer, Example Co — 2022 - Present\n- Built reliable software",
            education="2020 | BSc Computer Science, Example University | (85%)",
            skills="Python: automation\n- SQL",
        )
        with tempfile.TemporaryDirectory() as directory:
            pdf = Path(directory) / "resume.pdf"
            docx = Path(directory) / "resume.docx"
            export_pdf(document, pdf)
            export_docx(document, docx)
            self.assertGreater(pdf.stat().st_size, 100)
            self.assertGreater(docx.stat().st_size, 100)
            for path in (pdf, docx):
                rendered_text = extract_text(path)
                self.assertIn("Engineer, Example Co", rendered_text)
                self.assertIn("2022 - Present", rendered_text)
                self.assertIn("BSc Computer Science", rendered_text)
                self.assertIn("Python", rendered_text)

    @unittest.skipUnless(shutil.which("pdflatex"), "LaTeX is not installed")
    def test_pdf_export_compiles_generated_latex_when_available(self) -> None:
        document = empty_document()
        document.update(
            name="Alex Morgan",
            summary="A thoughtful engineer.",
            experience="Technical Work Experience:\nEngineer, Example Co — 2022 - Present\n- Built reliable software",
            education="2020 | BSc Computer Science, Example University | (85%)",
            skills="Python: automation",
        )
        with tempfile.TemporaryDirectory() as directory:
            pdf = Path(directory) / "resume.pdf"
            compiler = shutil.which("pdflatex")
            self.assertIsNotNone(compiler)
            if compiler is None:
                return
            export_pdf_with_latex(document, pdf, compiler)
            self.assertGreater(pdf.stat().st_size, 100)

    @unittest.skipUnless(shutil.which("pdflatex"), "LaTeX is not installed")
    def test_synctex_export_keeps_source_and_position_map(self) -> None:
        document = empty_document()
        document.update(
            name="Alex Morgan",
            summary="A thoughtful engineer.",
            experience="Technical Work Experience:\nEngineer, Example Co — 2022 - Present",
        )
        with tempfile.TemporaryDirectory() as directory:
            pdf = Path(directory) / "resume.pdf"
            original_source = Path(directory) / "resume.resumeforge.tex"
            original_source.write_text("keep existing file", encoding="utf-8")
            compiler = shutil.which("pdflatex")
            self.assertIsNotNone(compiler)
            if compiler is None:
                return

            source = export_pdf_with_synctex(document, pdf, compiler)
            synctex = pdf.with_suffix(".synctex.gz")

            self.assertTrue(pdf.is_file())
            self.assertEqual(original_source.read_text(encoding="utf-8"), "keep existing file")
            self.assertEqual(source.name, "resume.resumeforge-2.tex")
            with gzip.open(synctex, "rt", encoding="utf-8") as mapping:
                self.assertIn(str(source), mapping.read())

    def test_imports_supported_document_formats(self) -> None:
        from docx import Document

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            word = root / "resume.docx"
            document = Document()
            document.add_paragraph("Alex Morgan")
            document.add_paragraph("Work Experience")
            document.add_paragraph("- Built reliable software")
            document.save(word)
            self.assertIn("Built reliable software", extract_text(word))

            odt = root / "resume.odt"
            with zipfile.ZipFile(odt, "w") as archive:
                archive.writestr(
                    "content.xml",
                    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
                    "<text:p>Alex Morgan</text:p></office:document-content>",
                )
            self.assertEqual(extract_text(odt), "Alex Morgan")

            rtf = root / "resume.rtf"
            rtf.write_text(r"{\rtf1\ansi Alex Morgan\par}", encoding="utf-8")
            self.assertIn("Alex Morgan", extract_text(rtf))

            plain_text = root / "resume.txt"
            plain_text.write_text("Alex Morgan", encoding="utf-8")
            self.assertEqual(extract_text(plain_text), "Alex Morgan")

            pdf = root / "resume.pdf"
            sample = empty_document()
            sample.update(name="Alex Morgan", summary="Builds reliable software.")
            export_pdf(sample, pdf)
            self.assertIn("Builds reliable software", extract_text(pdf))

    def test_bundled_input_samples_import_all_cv_sections(self) -> None:
        samples = Path(__file__).parent.parent / "samples" / "input"
        for suffix in (".tex", ".docx", ".pdf", ".odt", ".rtf", ".txt"):
            with self.subTest(format=suffix):
                document = parse_imported_text(
                    extract_text(samples / f"sample-cv{suffix}")
                )
                self.assertTrue(document["name"])
                for field in ("summary", "experience", "education", "skills"):
                    self.assertTrue(document[field], f"{suffix} did not import {field}")


if __name__ == "__main__":
    unittest.main()
