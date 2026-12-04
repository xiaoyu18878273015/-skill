---
name: thesis-1to1-formatter
description: Format Chinese liberal arts undergraduate thesis manuscripts (.docx or .md) 1:1 against the Guangxi Minzu University continuing education template with zero manual rewriting. Use when the user asks to format a thesis, adjust paper layout, apply the school Word template, clean formatting, fix headings/spacing/captions/citations, or batch-process thesis drafts into submission-ready .docx files.
---
# Thesis 1:1 Formatter

Deterministic local Python formatter bundled with the cleaned official school base template (`assets/school_template_base.docx`) and production script (`scripts/formatter.py`) so thesis formatting runs in one shell command (~1 second) with minimal token cost.

## When to Use

- User uploads a thesis `.docx` draft and asks to format, polish, or apply the school template 1:1.
- User provides a Markdown thesis draft (`.md` or pasted text) and asks to export a formatted Word document.
- User asks to fix cover alignment, black-dot pagination flags, heading spacing, figure/table captions, three-line tables, or clickable reference citations.

## Steps

1. Fetch bundled resources using `get_skill_resources` for `user:thesis-1to1-formatter` with `filenames: ["scripts/formatter.py", "assets/school_template_base.docx"]` and stage them into a working directory (keeping `scripts/formatter.py` and `assets/school_template_base.docx` as sibling folders).
2. Run the bundled formatter directly in a single command without rewriting formatting logic:

   - For an uploaded `.docx` draft (in-place mode, preserves native Word charts and merged tables):

     ```bash
     python3 scripts/formatter.py --inplace "<input.docx>" "artifacts/file_generation/ttl=63d/output/<output_name>.docx"
     ```

   - For a Markdown draft (`.md`):

     ```bash
     python3 scripts/formatter.py "<draft.md>" "artifacts/file_generation/ttl=63d/output/<output_name>.docx"
     ```

3. Verify the generated `.docx` exists and present it immediately via `google:show_file`.

## Enforced 1:1 Formatting Rules (Built Into `scripts/formatter.py`)

- Page Margins: Top 2.54cm, Bottom 2.54cm, Left 2.50cm, Right 2.00cm across all sections.
- Cover & TOC: Cleaned 5-column school base template (两端对齐 宋体加粗小一号大标题, 1 blank line before cover table; all cover table cells 段前1行 单倍行距, left labels & values 两端对齐, 「职称」右对齐); native Word/WPS `<w:sdt>` Table of Contents control under `目  录`.
- Abstract & Keywords: 论文题目下空一行居中「摘要」（黑体加粗小三号 15pt 单倍行距）；摘要正文四号宋体固定值 20 磅首行缩进 2 字符；摘要正文下空一行顶格「关键词：」（小三黑体加粗）+ 四号宋体单个空格分隔。
- Headings & Body: H1 黑体加粗小三居中, 段前段后 0 行, 固定值 20 磅; H2 黑体加粗四号首行缩进 2 字符, 段前段后 0 行, 固定值 20 磅 (first H2 under each H1 gets 1 blank line above; any H2 directly followed by H3 gets 1 blank line below; H2 directly followed by body text has NO blank line below); H3 (`1.标题`, no space after dot) 黑体加粗小四, 1.5x line spacing, 段前段后 0 行; Body 宋体小四 + Times New Roman 固定值 20 磅段前段后 1 行首行缩进 2 字符; zero black-dot flags.
- Tables, Charts & Citations: Supports & preserves native editable Word charts (embedded .xlsx, data labels ON, zero gridlines, single auto line spacing) and merged cells; auto-normalizes `图1-1`/`表3-1` to `图1.1`/`表3.1`; unbolded 宋体五号 tables with automatic vertical merging of identical column-0 group labels; 楷体小四居中 table/figure captions (表题段前1行段后0行, 图题段前0行段后1行); 仿宋五号参考文献 with clickable pure-black `[1]` superscript hyperlinks.
