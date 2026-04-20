# latex-to-chinese-docx

A [Claude Code](https://claude.com/claude-code) skill that converts a LaTeX paper (`.tex`) into a Chinese Word document (`.docx`) with a conference-paper-like layout.

Translation is loose (readable, not publication-grade). The output preserves section structure, equations, tables, captions, and verbatim/code blocks.

## Install

Clone into your Claude Code skills directory:

```bash
# Linux / macOS
git clone https://github.com/<your-user>/latex-to-chinese-docx ~/.claude/skills/latex-to-chinese-docx

# Windows (Git Bash)
git clone https://github.com/<your-user>/latex-to-chinese-docx /c/Users/<you>/.claude/skills/latex-to-chinese-docx
```

Install the Python dependency:

```bash
pip install python-docx
```

## Use

In Claude Code, ask:

> 帮我把 paper.tex 转成中文 word 文件

or

> translate paper.tex into a Chinese .docx

Claude will:

1. Read the LaTeX source.
2. Copy `assets/build_chinese_docx.py` into your working directory.
3. Edit the `main()` body to transcribe your paper's structure — headings, paragraphs, equations, tables, captions, code blocks — with natural Chinese translation.
4. Run the script and save `paper_cn.docx` next to it.

## What it does *not* do

- Does not parse arbitrary LaTeX with regex — it transcribes section by section.
- Does not embed figure images (captions only).
- Does not reproduce the bibliography.
- Does not render real OMML math — uses plain Unicode math (`Σ`, `·`, `×`, `↑`, `↓`, subscripts/superscripts).

## Layout defaults

- Chinese text: 宋体 (SimSun); headings: 黑体 (SimHei)
- English text: Times New Roman
- Code blocks: Consolas 9pt on light gray shading
- Page margins: 2.2 cm; body 10.5 pt; line spacing 1.25; first-line indent 0.74 cm

## Files

- `SKILL.md` — the skill manifest Claude Code loads
- `assets/build_chinese_docx.py` — reference template with all helpers and a worked example

## License

MIT
