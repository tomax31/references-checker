[Français](./README.md) | [**English**](./README.en.md)

# References Checker

**Citation and bibliography consistency checker**

A tool to automatically verify that all in-text citations have a matching bibliography entry, and vice versa.

Developed by [Thomas Perrin](mailto:thomas.perrin@cnrs.fr) — CNRS, UMR 5608 TRACES

---

## 🎯 What is it for?

You are writing or reviewing an article, a thesis, or a dissertation and you want to check that:

- ✅ All in-text citations have their reference in the bibliography.
- ✅ All bibliography entries are cited somewhere in the text.
- ✅ There are no duplicates (same author, same year).
- ✅ Multiple references by the same author for the same year are properly   distinguished (`2018a`, `2018b`, ...).
- ✅ The bibliography follows a defined style (APA, IEEE, BSPF, Gallia   Préhistoire, etc.).

**References Checker** does all of this automatically and generates an HTML report with detected issues, along with a CSV report for analysis.

---

## ✨ Features

### Supported formats

- **DOCX** (Word) — including footnotes and endnotes.
- **ODT** (OpenDocument/LibreOffice) — including footnotes.
- **PDF** (text-based PDF, not scans).
- **TXT** and **MD** (Markdown).

### Two analysis modes

- **Two separate files**: a manuscript + a bibliography.
- **Single file**: automatic detection of the bibliography section (works with   `Bibliography`, `Bibliographie`, `References`, `Références`, `Works Cited`,   etc.).

### Interface

- 🌍 **Bilingual**: French / English.
- 🖥️ **Graphical interface** (Tkinter) — no command line needed.
- 📦 **Distributable** as a standalone executable (Windows, macOS, Linux).

### Smart detection

- **Compound names**: `Aubry et al.`, `Bridault et Chaix`,
  `Martí Oliver et Hernández Pérez`, `Fat Cheung`, `Albrecht et Moser`.
- **Particles**: `de`, `du`, `van`, `von`, `i` (Catalan), `y` (Spanish),   `e` (Italian), `und` (German).
- **Roles**: `dir.`, `ed.`, `(ed.)`, `[ed.]`.
- **Co-authors**: `et al.`, `&`, `and`, `et`.
- **Multiple citations**: `(Dupont, 2020 ; Durand, 2021)`,   `(Cadenel 2022, 2023)`.
- **Variants**: hyphens, accents, uppercase/lowercase, punctuation.

### Style checking

**Light** verification of the conformity of references to a bibliographic style:

- APA 7th edition
- BSPF (Bulletin de la Société préhistorique française)
- Chicago (author-date and notes-bibliography)
- Gallia Préhistoire
- Harvard
- IEEE
- ISO 690
- MLA 9th edition
- Nature
- Vancouver

Warning: typographic enhancements (bold, italics, etc.) are not tested.

### Reports

- **Interactive HTML report**:
  - Tables sortable by clicking on headers.
  - Anchors for navigating between sections.
  - "Copy list" buttons to paste results into an email or text document.
  - Clear color coding (green = OK, orange = warning, red = error).
- **CSV report**: full export for analysis in Excel/LibreOffice.

---

## ⚠️ Warning

**References Checker** is an assistance tool, not an automatic validation tool. Its results should always be manually verified.

### Possible false negatives

The detection is designed to be **very tolerant** (spelling variants, accents, hyphens, particles, compound names, `et al.`, `ed.`, etc.), but it cannot catch everything. False negatives may occur in the following cases:

- **Non-compliance with basic typographic rules** in the manuscript or   bibliography (for example: author and year not separated by a comma, missing parentheses, inconsistent punctuation, etc.).
- **References cited in external files**: images, tables, appendices, non-standard endnotes, attached files, etc. Only the files provided as input are analyzed.
- **Typos** in author names or years: a single-character difference may prevent recognition (for example `Dupond` instead of `Dupont`).
- **Citation formats very far** from common author-date conventions.
- **Numbered bibliographies** (IEEE, Vancouver styles): detection of numbered in-text citations is not currently supported.
- **Footnotes or endnotes in PDF files**: their extraction may be incomplete depending on PDF quality.

### Style-checking tool: indicative only

The conformity check to a bibliographic style (APA, IEEE, BSPF, Gallia Préhistoire, etc.) is **currently indicative**. It relies on simple rules (presence of parentheses, order of elements, punctuation) and **does not check**:

- Typographic enrichment (bold, italics, small caps, etc.)
- The fine rules of each style (exact punctuation, order of first names, etc.)
- Consistency between the in-text citation and the bibliography style

Reported non-conformities should therefore be **interpreted with caution** and manually verified.

### In short

> **References Checker** helps you spot the most common inconsistencies, but **does not replace careful human proofreading**.
> Treat its results as an aid to verification, not as absolute truth.

---

## 🚀 Installation

### Option 1: Using the executable (recommended for users)

Download the `.exe` (Windows), `.app` (macOS), or binary (Linux) from the [Releases](../../releases) page and launch it by double-clicking.

No Python installation is required.

> **Note**: on first launch **under Windows**, your antivirus may report a > false positive. This is a known issue with executables generated by > PyInstaller. Click on "More information" and then "Run anyway".
> Under **macOS**: References Checker is an "unsigned" application, which will > trigger a warning message on first launch. Right-click > "Open" to bypass > the block.

### Option 2: Running from source (for developers)

**Requirements**: Python 3.9 or higher.

```bash
# Clone the repository
git clone https://github.com/tomax31/references-checker.git
cd references_checker

# Install dependencies
pip install -r requirements.txt

# Launch the application
python references_checker.py
```

The executable will be in the `dist/` folder.

**Notes**:
- On macOS/Linux, replace `;` with `:` in `--add-data`
- PyInstaller **does not cross-compile**: a Windows `.exe` must be built on Windows, a macOS `.app` on macOS, etc.

---

## 📄 License

This project is distributed under the **MIT** license. See the  file for more details.

In short: you may use, modify, and redistribute this software freely, including for commercial purposes, provided you retain the copyright notice.

---

## 📚 Citation

If you use this tool in research work, you may cite it as follows:

```bibtex
@software{perrin_references_checker_2026,
  author    = {Perrin, Thomas},
  title     = {References Checker},
  year      = {2026},
  version   = {1.0},
  publisher = {CNRS, UMR 5608 TRACES},
  url       = {https://github.com/tomax31/references-checker.git}
}
```

## 🤝 Contributing

Feedback, suggestions, and contributions are welcome.

- **Bug or issue**: open an [issue](../../issues) describing the problem
- **Suggestion**: open an issue with the `enhancement` label
- **Pull request**: welcome! Please explain the context in the description

---

## 🙏 Acknowledgements

Thanks to the colleagues who tested the tool and reported edge cases

---

## 📞 Contact

**Thomas Perrin**
CNRS, UMR 5608 TRACES
📧 thomas.perrin@cnrs.fr

For any questions or suggestions, feel free to open an issue on GitHub or contact me directly.
