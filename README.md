# My Press Engine (v2.1) — Semantic Markdown & Obsidian Publishing Suite

**Author:** Ferencz Lazar-Mand  
**License:** MIT / Open Source  

**My Press Engine** is a modular, open-source Python publishing and editorial auditing engine designed for **writers, investigative journalists, editors, and researchers**. It transforms plain Markdown (`.md`) manuscripts and **Obsidian** vaults into print-ready books, newspapers/custom layouts, and fluid eBooks (`.docx` for Kindle KDP & Print-on-Demand) directly from a single source of truth.

---

## Key Features

* **Native Obsidian & Multi-File Assembly (`md_assembler.py`):**
  * Automatically resolves recursive Obsidian transclusions (`![[File Name]]`) across project subfolders.
  * Supports loading and reordering standalone `.md` chapters, front matter, and note files via the desktop GUI.
* **Polymorphic Layout Engine (`styles_config.py` & `md_parser.py`):**
  * **Print Profiles (`paperback_5x8`, `paperback_6x9`, `A5`, `A4`):** Injects native OpenXML mirrored margins (`w:mirrorMargins`), automatic hyphenation (`w:autoHyphenation`), recto/verso odd-page section breaks (`[ODD_PAGE_BREAK]`), and true page-bottom **Word Footnotes** (`word/footnotes.xml`).
  * **Digital eBook Profile (`kindle`):** Strips blank print transition pages, suppresses page numbers in the Table of Contents (`TOC \o "1-2" \h \n`), and converts annotations into **bidirectional hyperlinked Endnotes**.
  * **Custom Millimeter Dimensions (`custom`):** Allows editors and newsrooms to define exact width/height in millimeters (e.g., tabloid, broadsheet, magazine, or pamphlet formats) with optional mirrored margins.
* **Customizable Typography:**
  * User-selectable typefaces (`Georgia`, `Garamond`, `Times New Roman`, `Palatino Linotype`, `Calibri`, `Arial`) and scalable base font sizes directly from the GUI or CLI.
* **Multilingual Editorial Proofreader (`proofreader.py`):**
  * Integrates **LanguageTool** across 8+ languages (`English`, `Romanian`, `Hungarian`, `German`, `French`, `Spanish`, `Italian`, `Portuguese`).
  * Strips custom editorial tags before auditing, filters literary false positives, honors author-defined exception dictionaries, and exports a structured Markdown correction report (`_proofread_<lang>.md`) without altering the manuscript.

---

## Code Architecture

```text
my-press-engine/
├── 06 - The Great Gatsby/   # Public domain test suite (Master file + modular chapters & notes)
├── styles_config.py         # Page geometry (Presets + Custom mm), OpenXML margins, typography
├── md_assembler.py          # Recursive Obsidian ![] resolver & multi-file stream builder
├── md_parser.py             # Semantic Markdown & editorial tag parser + OpenXML Footnotes/TOC
├── proofreader.py           # Multilingual LanguageTool auditor & correction report generator
├── cli_runner.py            # Terminal batch compiler for automated/headless workflows
├── my_press_gui.py          # Tkinter desktop interface for writers and editors
└── README.md                # Project documentation
```

---

## Public Repository & Dummy Testing Data
*Note on Copyright: The operational core of this framework was stress-tested during the production of the bilingual novels "The Other Side of Now" and "Shadows in Nara" by Ferencz Lazar-Mand (available on Amazon & Google Play Books). Because those commercial manuscripts are protected under copyright laws, this public repository includes the `06 - The Great Gatsby` folder (an annotated public-domain excerpt from F. Scott Fitzgerald's novel) for immediate testing.*

### Included Test Files (`06 - The Great Gatsby/`):
* `00_front_matter.md` — Title page, copyright, dedication, motto, and dynamic Table of Contents hooks.
* `01_chapter1_en.md` — Opening chapter with Markdown formatting, scene breaks, and inline footnote references.
* `02_notes_en.md` — Explanatory footnotes mapped polymorphically to Word Footnotes (Print) or Endnotes (Kindle).
* `03_master_gatsby.md` — Obsidian Master File assembling the three modules via `![[...]]` transclusions.

---

## Installation & Quick Start

1. Install dependencies:
   ```bash
   pip install python-docx
   # Optional (for offline local proofreading):
   pip install language-tool-python
   ```
2. Launch the Graphical User Interface:
   ```bash
   python my_press_gui.py
   ```
3. Click **Add .md File(s)** and select either `06 - The Great Gatsby/03_master_gatsby.md` (Master File mode) or select the individual `.md` files (`00_front_matter.md`, `01_chapter1_en.md`, `02_notes_en.md`) to test multi-file assembly.
4. Choose your target format (`paperback_5x8`, `paperback_6x9`, `A5`, `A4`, `kindle`, or `custom`), typeface, and optional proofreading language, then click **Compile Manuscript (.docx)**.

---

## Supported Markup Syntax

| Syntax / Tag | Behavior |
| :--- | :--- |
| `# Title` / `## Chapter` | Native Word `Heading 1` and `Heading 2` (auto-indexed in TOC) |
| `*italic*` / `**bold**` | Native Word character formatting |
| `***` or `* * *` | Centered typographic scene break |
| `[^1]` and `[^1]: Text` | Standard Markdown footnote (Print Footnote / Kindle Hyperlinked Endnote) |
| `[[Notes#^id\|[1]]]` | Native Obsidian block-ID footnote reference |
| `[BFI]` | Body paragraph without first-line indentation (dramatic / opening paragraph) |
| `[PAGE_BREAK]` | Standard page break (verso / next screen) |
| `[ODD_PAGE_BREAK]` | Forces right-hand recto page (`ODD_PAGE`) in Print; standard page break on Kindle |
| `[TOC_GENERAL]` | Injects dynamic Word Table of Contents |
| `[TITLE]`, `[SUBTITLE]`, `[AUTHOR]`, `[DEDICATION]`, `[MOTTO]`, `[SMALL]` | Dedicated book front-matter typography |

---

## Innovation Roadmap (Fellowship Objectives)
* **Technical & STEM Publishing:** Native LaTeX equation conversion (`$$...$$` and `$...$`) to editable Word OMML math objects, Markdown/CSV data tables (`[TABLE]`), and automated figure scaling (`![[figure.png]]`).
* **Standalone Desktop Binaries:** Packaging zero-setup installers for macOS (`.app`), Windows (`.exe`), and Linux (`.deb`).
