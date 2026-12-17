# ResumeForge

ResumeForge is a cross-platform desktop CV editor. Import a common CV document, edit the content in simple fields, see a live preview, and export a clean CV as PDF or Word—without hand-editing LaTeX. Its default classic template uses a centered header, ruled sections, dated experience rows, a skills table, and compact education rows.

The application keeps imported content on your computer. Your original files are not changed when you import them.

## Features

- Live preview as you edit your profile, summary, work experience, education, and skills.
- Click the live preview to jump to the corresponding editor section.
- Import text from LaTeX (`.tex`), Word (`.docx`), PDF (`.pdf`), OpenDocument (`.odt`), Rich Text (`.rtf`), and plain text (`.txt`) files.
- Save an editable ResumeForge project (`.resume.json`) and reopen it later.
- Export as PDF, Word (`.docx`), or generated LaTeX source (`.tex`).
- Export a PDF with SyncTeX source files for compatible PDF viewers and LaTeX editors.
- Runs on Windows, macOS, and Linux. The source CV and project files stay local unless you choose to share them.

Download the latest standalone app for [Windows, macOS, or Linux](https://github.com/harpand87/ResumeForge/releases/latest).

The [`samples/input/`](samples/input/) folder contains fictional `.tex`, `.docx`, PDF, ODT, RTF, and text inputs for import testing. The matching editable project is in [`samples/project/`](samples/project/), and example classic-template exports are in [`samples/output/`](samples/output/).

Import extracts readable text and maps recognizable headings and table rows into CV sections. The original source formatting is not retained exactly; all exports use ResumeForge's classic template. Review and correct the imported fields before exporting. Scanned PDFs without a text layer and unsupported formats need OCR or conversion to one of the supported types first.

When `pdflatex` is installed, PDF export compiles the generated LaTeX template. Standalone builds use the built-in PDF renderer if no LaTeX compiler is installed, so a separate TeX distribution is not required.

## Run from source

Requirements: Python 3.10 or later and Tkinter.

```bash
python -m venv .venv
```

Activate the environment:

```bash
# macOS / Linux
source .venv/bin/activate

# Windows PowerShell
.venv\Scripts\Activate.ps1
```

Install dependencies and run the app:

```bash
python -m pip install -r requirements.txt
python resumeforge.py
```

On some Linux distributions, Tkinter is a separate system package (often named `python3-tk`).

## Use

1. Select **Import CV** and choose a supported file, or start with the empty editor.
2. Check the imported profile and sections. Import is best-effort: layouts are not retained, and you should proofread every field.
3. Edit the fields. The preview refreshes as you type.
4. Save a `.resume.json` project to keep a fully editable copy.
5. Choose **Export PDF** or use **File → Export Word document**. LaTeX source is also available from the File menu.

For the classic template, write experience groups as a heading ending with `:`, role rows as `Role, Company — Dates`, and achievements as `- ` bullets. Enter education as `Year | Degree, Institution | Result` and skills as `Category: details`. Content is escaped and arranged automatically.

Click any page in the live preview to open its nearest section in the editor. For source navigation from an exported PDF, choose **File → Export PDF with SyncTeX source**. This requires `pdflatex` and creates a `.synctex.gz` map plus a companion `.resumeforge.tex` file beside the PDF. Open the PDF in a SyncTeX-capable viewer configured for inverse search to jump from a PDF click to the corresponding LaTeX source location; a standard PDF viewer may not support this. The companion source contains your CV content and stays in the export folder; ordinary PDF export does not create these sidecar files.

## Build a standalone application

Build on each target operating system; PyInstaller does not cross-compile desktop apps.

```bash
python -m pip install -r requirements.txt pyinstaller
```

Build a single-file executable on Windows and Linux:

```bash
pyinstaller --onefile --windowed --name ResumeForge resumeforge.py
```

On macOS, build a standard app bundle:

```bash
pyinstaller --windowed --name ResumeForge resumeforge.py
```

Windows and Linux executables are written to `dist/`; the macOS app is `dist/ResumeForge.app`. On Linux, build on a distribution compatible with the oldest Linux version you intend to support. Tagging a release as `v*` runs the GitHub Actions workflow to build downloadable apps for Windows, macOS, and Linux and attach them to a GitHub Release.

Prebuilt downloads are not code-signed; Windows SmartScreen or macOS Gatekeeper may show a first-run warning.

## Contributing

Issues and pull requests are welcome:

1. Open an issue to report a bug or propose a feature. Include your OS, Python version, steps to reproduce, and expected behavior. Do not attach a CV containing personal information; use a sanitized sample.
2. Fork the repository and create a focused branch.
3. Install dependencies and run the tests: `python -m unittest discover -s tests`.
4. Open a pull request describing the change and how you tested it.

Please keep user documents and personal data out of commits, test fixtures, and issue attachments.

## License

This project is released under the MIT License. See [LICENSE](LICENSE).
