# References Checker

**Citation and bibliography consistency checker**

References Checker is a tool for authors, researchers, students and scientific editors. It automatically checks the consistency between in-text citations and bibliography entries.

Developed by Thomas Perrin — CNRS, UMR 5608 TRACES.

---

## 🎯 What is it for?

References Checker helps you check that:

- All in-text citations have a corresponding bibliography entry.
- All bibliography entries are actually cited in the text.
- The bibliography contains no duplicate references.
- Multiple references by the same author published in the same year are properly distinguished (`2018a`, `2018b`, etc.).
- The bibliography follows a consistent alphabetical order.
- Spelling variations in author names are identified.

The application generates an interactive HTML report and a CSV report for further analysis.

---

## 🔔 Stay informed about updates

Subscribe to the References Checker mailing list to receive announcements about new versions, improvements and bug fixes:

👉 [References Checker – News](https://listes.services.cnrs.fr/wws/info/references-checker_news)

Subscription is open to everyone, and you can unsubscribe at any time.

---

## ✨ Features

### Supported formats

- **DOCX** (Microsoft Word), including footnotes and endnotes.
- **ODT** (OpenDocument / LibreOffice), including footnotes.
- **PDF** (text-based PDF, not scanned documents).
- **TXT** (plain text).
- **MD** (Markdown).

### Two analysis modes

- **Two separate files**: a manuscript and a bibliography.
- **Single file**: detection of the bibliography section within a complete document.

Recognised section headings include `Bibliography`, `Bibliographie`, `References`, `Références` and `Works Cited`.

### Citation and author detection

- Parenthetical and narrative citations.
- Multiple authors: `et al.`, `et`, `&`, `and`.
- Compound surnames and surnames with particles: `de`, `du`, `van`, `von`, `der`, `i`, `y`, `e`, `und`, etc.
- Editorial roles: `ed.`, `dir.`, `(ed.)`, `[ed.]`, etc.
- Multiple citations within the same parentheses.
- Spelling variations: accents, hyphens and spaces, name particles, uppercase/lowercase and punctuation.

Different citation forms matching the same bibliography entry are grouped together in the report.

### Bibliography checks

- Citations missing from the bibliography.
- Bibliography entries not cited in the text.
- Duplicate references (same author, same year).
- Ambiguous publication years, particularly when multiple references use suffixes such as `a`, `b`, etc.
- Suggestions for possible matches when the cited year is close to a bibliography year.
- Alphabetical ordering of bibliography entries.

### Interface

- Graphical interface built with Tkinter.
- Bilingual application: French / English.
- No command line required for normal use.
- Can be distributed as a standalone executable.

### Bibliographic style checking

An indicative check of bibliography formatting is available for several styles:

- APA 7th edition
- BSPF (Bulletin de la Société préhistorique française)
- Chicago
- Gallia Préhistoire
- Harvard
- IEEE
- ISO 690
- MLA 9th edition
- Nature
- Vancouver

This check relies on simplified rules and does not provide full validation of any style.

### Reports

**Interactive HTML report:**
- Tables sortable by clicking on column headers.
- Navigation between report sections.
- Buttons to copy result lists.
- Colour coding to distinguish matches, warnings and errors.

**CSV report:**
- Export of results for further analysis in Excel or LibreOffice.
- Citation and bibliography information retained.

---

## ⚠️ Warning

References Checker is an assistance tool, not an automatic validation system. Its results should always be checked manually.

Detection relies on rules for recognising citations and bibliography entries. Errors or omissions are still possible, particularly in the following cases:

- Citation formats that differ substantially from common author-date conventions.
- Significant typos in author names or publication years.
- Citations contained in images, tables, appendices or external files that are not analysed.
- Numbered bibliographies (IEEE, Vancouver): recognition of numbered in-text citations is not currently supported.
- Incomplete extraction of certain notes or PDF content.

Spelling-variant detection may also produce matches that require human verification.

Bibliographic style checking is indicative: it does not cover every typographic or editorial rule specific to each publication.

---

## 🚀 Installation

### Option 1: use a standalone executable

Download the executable for your operating system from the [Releases](../../releases) page.

No Python installation is required.

Under **Windows**, an antivirus warning may appear on first launch. 

Under **macOS**, when you launch the app for the first time, you may see a warning stating that “References Checker is from an unidentified developer.” This is normal (due to the lack of an Apple Developer signature) and in no way means that the app poses a risk. There are two ways to launch the app:

- **Method 1 – Using Finder**
	1. Locate References Checker.app in Finder.
	2. Right-click (or Control-click) the application.
	3. Select Open.
	4. Click Open again in the warning dialog to confirm.

- **Method 2 – Using macOS System Settings**
	1. Try to open the application once.
	2. Open System Settings > Privacy & Security.
	3. Under Security, locate the message concerning References Checker.
	4. Click Open Anyway, then confirm your choice.

These steps are generally only required the first time the application is launched. They allow you to authorize References Checker individually without disabling macOS security protections globally.

*Important: Only use these methods if you downloaded the application from the official References Checker GitHub repository.*

### Option 2: run from source

Requirements: Python 3.9 or later.

```bash
git clone https://github.com/tomax31/references-checker.git
cd references-checker
python references_checker.py
```

Required dependencies are installed automatically at first launch if they are missing.

Main dependencies:
- `python-docx`
- `odfpy`
- `pypdf`

---

## 📖 Usage

### Mode 1: two separate files

1. Select the manuscript.
2. Select the bibliography file.
3. Click "Check".

### Mode 2: single file

1. Select the complete document.
2. Enter the heading of the bibliography section.
3. Click "Check".

### Results

Two files are generated:

- `<name>_reference_report.html`: interactive report.
- `<name>_reference_report.csv`: results export.

---

## 🧪 Test files

The repository includes a test folder to check the application's behaviour:

- Single-file and two-file modes.
- French and English.
- DOCX, ODT, PDF, TXT and MD formats.

The test documents deliberately include several bibliography inconsistencies to check the different features.

See the README in the test folder for detailed instructions.

---

## 🛠️ Building an executable

The application can be packaged using PyInstaller:

```bash
pip install pyinstaller

pyinstaller --onefile --windowed \
    --icon=icon_ref_checker.ico \
    --add-data "icon_ref_checker.ico;." \
    references_checker.py
```

The executable is generated in the `dist/` folder.

On macOS and Linux, replace the semicolon `;` with a colon `:` in the `--add-data` option.

PyInstaller does not cross-compile: a Windows executable must be built on Windows, a macOS application on macOS, etc.

---

## 📄 License

This project is distributed under the MIT license. See [LICENSE](LICENSE).

---

## 📚 Citation

If you use this tool in research work, you may cite it as follows:

```bibtex
@software{perrin_references_checker_2026,
  author    = {Perrin, Thomas},
  title     = {References Checker},
  year      = {2026},
  version   = {1.1.0},
  publisher = {CNRS, UMR 5608 TRACES},
  url       = {https://github.com/tomax31/references-checker}
}
```

---

## 🤝 Contributing

Feedback, suggestions and contributions are welcome.

- Bug or issue: open an [issue](../../issues).
- Suggestion: open an issue with the `enhancement` label.
- Contributions: pull requests are welcome.

---

## 🙏 Acknowledgements

Thanks to the colleagues who tested the application and reported edge cases.

---

## 📞 Contact

**Thomas Perrin**  
CNRS, UMR 5608 TRACES  
thomas.perrin@cnrs.fr

For questions or suggestions, feel free to open an issue on GitHub or contact me directly.
