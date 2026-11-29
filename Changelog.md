# Changelog

All notable changes to References Checker are documented in this file.

The format follows the principles of [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and version numbers follow [Semantic Versioning](https://semver.org/).

## [1.1.0] - 2026-11-28

### Added
- Improved recognition of narrative and parenthetical citations.
- Improved extraction of compound author names and surnames containing particles.
- Detection of spelling variations involving accents, hyphens, spaces and name particles.
- Grouping of multiple citation forms matching the same bibliography entry in HTML and CSV reports.
- Improved detection and reporting of ambiguous references with year suffixes (`1968a`, `1968b`, etc.).
- Alphabetical bibliography order checking.
- Improved support for DOCX, ODT, PDF, TXT and Markdown input files.
- Test documents covering the supported formats in French and English.
- Automatic update checking.

### Improved
- More reliable author and co-author extraction.
- Better handling of bibliography section headings.
- More informative reports for ambiguous publication years.
- Improved bilingual interface and documentation.

### Fixed
- Various citation detection and bibliography parsing issues.
- Text extraction issues in ODT, TXT and PDF files.
- False matches involving co-authors in narrative citations.

---

## [1.0.0]

Initial public version.

