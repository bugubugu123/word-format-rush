# Word Format Rush

[![Latest stable release](https://badgen.net/github/release/bugubugu123/word-format-rush/stable?label=Latest%20release&color=e46e29)](https://github.com/bugubugu123/word-format-rush/releases/latest)
[![Total release asset downloads](https://badgen.net/github/assets-dl/bugubugu123/word-format-rush/total?label=Release%20asset%20downloads&color=a4a61d)](https://github.com/bugubugu123/word-format-rush/releases)
[![License](https://img.shields.io/github/license/bugubugu123/word-format-rush)](LICENSE)
[![Windows platform](https://img.shields.io/badge/Platform-Windows-0078D4)](#requirements)
[![Tests](https://img.shields.io/github/actions/workflow/status/bugubugu123/word-format-rush/release.yml?branch=main&event=push&label=Tests&logo=github)](https://github.com/bugubugu123/word-format-rush/actions/workflows/release.yml)

**For when your boss says, “Just make this document match that template. Quickly.”**

[简体中文](README.md) · [English](README_EN.md)

> Boss / supervisor: “It should only take a few minutes. Just follow the template.”  
> You: *Here we go again—fonts, spacing, numbering, and tables trapped in screenshots…*

**Word Format Rush** is an AI Skill for formatting Chinese-language Word documents without spending an afternoon fighting layout details. Give it a document, an optional reference template, and a clear instruction. It can infer formatting rules, apply changes within the requested scope, and check whether important content was unintentionally altered.

It goes beyond fonts and line spacing: **text, tables, and equations embedded in screenshots can also be recognized, reviewed, and rebuilt as editable Word content.** It is particularly useful for academic manuscripts, design specifications, technical reports, and last-minute submissions.

## ✨ Features

| Feature | What it helps with |
| --- | --- |
| **Template-based formatting** | Compare a reference template with the source document, infer consistent rules, and adjust fonts, sizes, spacing, indentation, alignment, and paragraph settings. |
| **Heading styles and numbering** | Apply confirmed rules to heading levels 1–3 and multilevel numbering—or update styles while keeping existing numbers. |
| **Rebuild screenshot content** | Use the assistant's vision capabilities or available OCR tools to recognize text, tables, and equations; after verification, reconstruct editable text, merged-cell tables, or native Word equations. |
| **Captions and cross-references** | Flag duplicate, missing, or out-of-order figure/table numbers and potentially invalid references, while distinguishing continued tables, chapter-based numbering, and external identifiers. |
| **Post-edit verification** | Reopen the output to compare text, numbers, units, super/subscripts, equation structure, images, bookmarks, and fields; compare screenshot table values cell by cell where applicable. |
| **Source protection** | Preserve a source snapshot and processing record; prefer saving a separate output and overwrite only with explicit authorization. Stop when the source or verification state is no longer safe. |
| **Conversion and preview** | Where supported, use desktop Microsoft Word for DOC/DOCX conversion, refresh, and rereading, with PDF exports and page-by-page previews for additional review. |
| **Version maintenance** | Support version checks and authorized updates, backups, self-checks, and recovery for this Skill. A standalone distribution endpoint is not yet live. |

### Two principles behind the workflow

**① A template can contain mistakes, too.** An occasional odd font size does not necessarily define a rule. The Skill examines style definitions and multiple examples, and flags conflicting or under-supported formatting patterns instead of blindly copying every anomaly.

**② Keeping every number is not the same as keeping the data correct.** Suppose a table has columns labeled `0.20g` and `0.30g`, with values `120` and `100` beneath them. Swapping the values is an error even if no number disappears. Verification therefore considers *where* data appears, not only whether its characters remain.

## 🚀 Getting started

This project is a **Skill for AI assistants that support skill loading**, **not a standalone Word desktop application**. Installation depends on your assistant and its Skills mechanism; import the project according to your platform's instructions.

You will need:

1. **The Word document to edit** (DOCX is the primary supported format).
2. **A reference template** (optional; rules can also be inferred from the existing document).
3. **A clear request** identifying what may change and what must stay untouched.

Here are some example prompts:

**Scenario A | “Make it look like the template”**

> Match the body text and heading levels 1–3 to the reference template. Preserve the cover information and do not change technical statements or data. Save a new file, then check figure and table numbering.

**Scenario B | Turn screenshots into editable content**

> Recognize and reconstruct screenshot text, tables, and equations as editable Word objects. Preserve merged-cell structure where possible. Leave structural diagrams and photographs as images. Flag uncertain readings for review.

**Scenario C | Audit first, edit later**

> Do not modify the file yet. Inspect its formatting, summarize the dominant body and heading styles, and list anomalies or conflicting rules for my approval.

**Scenario D | Numbering and reference check only**

> Check figure/table numbers and references for duplicates, gaps, and incorrect order. Keep continued-table numbering and external standard identifiers unchanged.

**Recommended workflow:** inspect the rules → confirm the editing scope → save a new document → review differences.

<a name="requirements"></a>

## 🛠️ Requirements

| Component | Requirement / notes |
| --- | --- |
| Core document processing | Python **3.10+**, `python-docx`, and `lxml`; primarily DOCX. |
| Native Word conversion, refresh, and rereading | **Microsoft Word for Windows (desktop)** and **PowerShell 7**. |
| Screenshot recognition | The AI assistant's vision capability or an available OCR tool. |
| PDF previews and some equation conversions | Additional components may be needed depending on the enabled workflow. |

Install the core Python dependencies with:

```bash
python -m pip install python-docx lxml
```

> This command installs the listed Python packages only. It does not install the Skill into an AI assistant or provide Microsoft Word, PowerShell, or optional conversion components.

## ⚠️ Limitations

- **Screenshot recognition must be checked.** Blurry numbers, complex equations, merged cells, and ambiguous references may require manual comparison with the original image or source.
- **Formatting is not scientific peer review.** The Skill does not validate technical conclusions or determine whether cited literature supports a claim.
- **Passing checks is not a guarantee of perfection.** It means the checks actually performed passed. Covers, complex sections, special fields, font substitutions, and pagination across applications still need review in the target environment.
- **Originals are not overwritten by default.** Explicit authorization is required. Overwriting should stop if the source changes, verification becomes invalid, or the source is locked.
- **Compatibility is bounded.** The main workflow targets DOCX and desktop Word on Windows; support for every WPS version or complex layout has not been established.

## 🧪 Version and verification status

**Current version: v0.1.2 (pre-release review)**

Version v0.1.2 passed **109 tests** in a local Windows environment: **29** covering document workflows and **80** covering version checking, installation, and recovery.

A separate Microsoft Word test covered a **one-page synthetic table**, including DOCX → DOC → DOCX conversion and a PDF preview. It confirmed that the trailing zeros in `0.20g` and `0.30g` and their corresponding column values were preserved. **These results do not establish compatibility with all documents, WPS versions, or complex layouts.**

A standalone release source has not yet been brought online. When online version verification is unavailable, the Skill may report that the installed version is unverified rather than claim the check succeeded.

## 🤝 Feedback and contributions

Found a template conflict, screenshot-table recognition issue, numbering problem, or compatibility bug? Please open an **Issue** with reproduction steps and **sanitized** sample files when possible. Improvements through **Pull Requests** are welcome.

Do not post personal information, confidential data, or manuscripts you are not authorized to share in public issues.

---

**Spend less time fighting Word formatting and more time doing work that matters.**
