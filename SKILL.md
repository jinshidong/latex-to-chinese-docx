---
name: latex-to-chinese-docx
description: Convert a LaTeX paper (.tex) into a Chinese Word (.docx) file with paper-like formatting. Use when the user asks to translate/convert a LaTeX manuscript into a Chinese Word document, or wants a Chinese .docx version of a .tex paper. Translation is loose (readable, not publication-grade). Produces structured output with titles, headings, equations, tables, figures captions, and code/verbatim blocks.
---

# latex-to-chinese-docx

Build a Chinese Word document (`.docx`) from a LaTeX paper, mimicking a conference-paper layout.

## When to use

Trigger this skill when the user requests any of:
- "把这个 tex 转成中文 word"
- "帮我生成论文的中文 docx 版本"
- "translate paper.tex to Chinese .docx"
- Similar requests referencing a `.tex` source and a Chinese Word target

## Dependencies

Requires `python-docx`. Install if missing:

```bash
pip install python-docx
```

## Workflow

1. **Read the `.tex` source.** Identify sections, tables, equations, figure captions, `lstlisting` / `graylisting` / verbatim blocks. Note the title, author block, abstract, keywords, and bibliography style.

2. **Copy the template script** at `assets/build_chinese_docx.py` into the user's working directory (or a subfolder they specify). Rename if useful.

3. **Translate and adapt the content in the script** rather than trying to parse LaTeX automatically. The script is a flat sequence of `add_heading`, `add_para`, `add_equation`, `add_table`, `add_code_block`, `add_caption` calls — edit these in order to match the source paper. Translation should be natural academic Chinese but not publication-grade.

4. **Preserve structure, not LaTeX syntax.** Convert:
   - `\section` → `add_heading(..., level=1)`
   - `\subsection` → `level=2`; `\subsubsection` → `level=3`
   - `\begin{equation}...\end{equation}` → `add_equation(doc, "...", "(n)")` with a plain-text Unicode math rendering (use `·`, `Σ`, `×`, `√`, `≤`, `≥`, `←`, `→`, `⇒`, subscripts like `_i`, superscripts like `^2`). Don't try to embed real Office equations.
   - `\begin{tabular}` → `add_table(doc, headers, rows, caption=...)`; paste numeric cells verbatim, use `↑` `↓` for direction arrows, keep `best` cells as plain strings (no color).
   - `\begin{graylisting}`, `\begin{verbatim}`, code samples → `add_code_block(doc, "...")` (preserve line breaks with `\n`).
   - `\cite{...}` → delete inline (bibliography is dropped; this is a translation, not a re-typeset paper).
   - `\textsc{S\textsuperscript{2}-RAG}` → `"S²-RAG"` (literal Unicode).
   - Figures → `add_caption(doc, "图 N：...")` only; images are not embedded unless the user explicitly asks.

5. **Run the script.** Output is `paper_cn.docx` in the working directory by default; configurable via the `out` path at the bottom of the script.

6. **Verify.** Confirm the file size is reasonable (>20KB for a full paper) and report the output path to the user as a clickable markdown link.

## Fonts and layout

The template uses:
- Chinese text: 宋体 (SimSun); headings: 黑体 (SimHei)
- English text: Times New Roman
- Code blocks: Consolas 9pt on a light gray shaded paragraph
- Page margins: 2.2cm all sides
- Body 10.5pt, line spacing 1.25, first-line indent 0.74cm (disable with `indent_first=False` for list-like paragraphs)

These match a generic Chinese conference/journal look. Do not switch fonts unless requested.

## What NOT to do

- Do not try to parse arbitrary LaTeX with regex — write the script as a direct transcription.
- Do not include `\cite` keys, `\ref` labels, or LaTeX commands in the Chinese output.
- Do not attempt to render real math via OMML; Unicode plain-text math is fine for this use case.
- Do not embed figures unless the user explicitly asks (image paths in the `.tex` are usually relative and may break).
- Do not add a bibliography section (this is a translation draft, not a submission).

## Assets

- `assets/build_chinese_docx.py` — reference template. Contains helper functions (`add_para`, `add_heading`, `add_equation`, `add_table`, `add_code_block`, `add_caption`, `add_title`, `add_centered`, `set_cn_font`) and a fully worked example translating an English LaTeX paper into Chinese. Copy, then edit the `main()` body to match the user's paper.
