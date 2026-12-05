import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path

from resumeforge import (
    empty_document,
    export_docx,
    export_pdf,
    export_pdf_with_latex,
    extract_text,
    generate_tex,
    parse_imported_text,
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
        self.assertIn(r"\item C++", tex)

    def test_exports_create_nonempty_pdf_and_word_files(self) -> None:
        document = empty_document()
        document.update(
            name="Alex Morgan",
            contact="alex@example.com",
            summary="A thoughtful engineer.",
            experience="- Built reliable software",
            education="BSc Computer Science",
            skills="Python",
        )
        with tempfile.TemporaryDirectory() as directory:
            pdf = Path(directory) / "resume.pdf"
            docx = Path(directory) / "resume.docx"
            export_pdf(document, pdf)
            export_docx(document, docx)
            self.assertGreater(pdf.stat().st_size, 100)
            self.assertGreater(docx.stat().st_size, 100)

    @unittest.skipUnless(shutil.which("pdflatex"), "LaTeX is not installed")
    def test_pdf_export_compiles_generated_latex_when_available(self) -> None:
        document = empty_document()
        document.update(name="Alex Morgan", summary="A thoughtful engineer.")
        with tempfile.TemporaryDirectory() as directory:
            pdf = Path(directory) / "resume.pdf"
            compiler = shutil.which("pdflatex")
            self.assertIsNotNone(compiler)
            if compiler is None:
                return
            export_pdf_with_latex(document, pdf, compiler)
            self.assertGreater(pdf.stat().st_size, 100)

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


if __name__ == "__main__":
    unittest.main()
