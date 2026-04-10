#!/usr/bin/env python3
"""Convert a Markdown file to a DOCX document with support for headings and tables."""

import argparse
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote, unquote

import yaml
import mistune
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from pygments import lex
from pygments.lexers import get_lexer_by_name, TextLexer
from pygments.token import Token

# Mapping from Pygments token types to RGB colors (JetBrains-inspired, white background)
TOKEN_COLORS: dict = {
    # Keywords — vivid blue
    Token.Keyword:                  RGBColor(0x00, 0x33, 0xB3),
    Token.Keyword.Constant:         RGBColor(0x00, 0x33, 0xB3),  # True / False / None
    Token.Keyword.Type:             RGBColor(0x00, 0x33, 0xB3),

    # Strings — vivid green
    Token.Literal.String:           RGBColor(0x06, 0x7D, 0x17),
    Token.String:                   RGBColor(0x06, 0x7D, 0x17),
    Token.String.Doc:               RGBColor(0x62, 0x97, 0x55),  # docstrings → muted green

    # Comments — warm grey
    Token.Comment:                  RGBColor(0x8C, 0x8C, 0x8C),

    # Numbers — bright blue/indigo
    Token.Number:                   RGBColor(0x17, 0x50, 0xEB),
    Token.Literal.Number:           RGBColor(0x17, 0x50, 0xEB),

    # Functions & methods — dark teal
    Token.Name.Function:            RGBColor(0x00, 0x62, 0x7A),
    Token.Name.Function.Magic:      RGBColor(0x00, 0x62, 0x7A),

    # Classes — dark teal
    Token.Name.Class:               RGBColor(0x00, 0x62, 0x7A),

    # Decorators — bold orange
    Token.Name.Decorator:           RGBColor(0xC7, 0x50, 0x00),

    # Built-ins — deep purple
    Token.Name.Builtin:             RGBColor(0x87, 0x10, 0x94),

    # Variables (bash $VAR, Python self, etc.) — rust orange
    Token.Name.Variable:            RGBColor(0xC7, 0x50, 0x00),
    Token.Name.Variable.Instance:   RGBColor(0xC7, 0x50, 0x00),

    # Operators — dark navy
    Token.Operator:                 RGBColor(0x00, 0x00, 0x80),
    Token.Operator.Word:            RGBColor(0x00, 0x33, 0xB3),  # and / or / not → blue

    # Punctuation — near-black
    Token.Punctuation:              RGBColor(0x23, 0x23, 0x23),

    # JSON keys / YAML keys — dark teal (same as functions)
    Token.Name.Tag:                 RGBColor(0x00, 0x62, 0x7A),

    # YAML plain scalars (values) — rust orange
    Token.Literal.Scalar.Plain:     RGBColor(0xC7, 0x50, 0x00),
}
DEFAULT_CODE_COLOR = RGBColor(0x23, 0x23, 0x23)  # fallback: near-black


def _token_color(ttype):
    """Walk up the token type hierarchy to find a matching color."""
    while ttype is not Token:
        if ttype in TOKEN_COLORS:
            return TOKEN_COLORS[ttype]
        ttype = ttype.parent
    return DEFAULT_CODE_COLOR


def add_highlighted_code(doc, code: str, lang: str):
    """Add a syntax-highlighted code block to the document."""
    try:
        lexer = get_lexer_by_name(lang, stripall=False)
    except Exception:
        lexer = TextLexer()

    para = doc.add_paragraph(style="No Spacing")
    for ttype, value in lex(code.rstrip("\n"), lexer):
        if not value:
            continue
        # Split on newlines so we can insert line breaks as separate runs
        lines = value.split("\n")
        for li, segment in enumerate(lines):
            if li > 0:
                para.add_run("\n")
            if not segment:
                continue
            run = para.add_run(segment)
            run.font.name = "Courier New"
            run.font.size = Pt(9)
            run.font.color.rgb = _token_color(ttype)


# Obsidian wikilink image: ![[filename.png]] or ![[filename.png|600]]
_OBSIDIAN_IMG_RE = re.compile(r'!\[\[([^\]|]+?)(?:\|([^\]]*))?\]\]')

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tiff", ".svg"}
MAX_IMAGE_WIDTH = Inches(5.5)  # fits inside standard margins


def preprocess_obsidian(md_text: str) -> str:
    """Convert Obsidian ![[image]] syntax to standard markdown ![image](encoded_url).

    Spaces in filenames are percent-encoded so mistune parses them as image tokens.
    """
    def replace(m):
        name = m.group(1)
        caption = m.group(2) or name  # text after | is the caption; fall back to filename
        encoded = quote(name, safe="/")  # encode spaces but keep slashes
        return f"![{caption}]({encoded})"
    return _OBSIDIAN_IMG_RE.sub(replace, md_text)


def resolve_image(src: str, md_dir: Path) -> Path | None:
    """Resolve an image by looking in the Pictures folder next to the markdown file."""
    name = Path(unquote(src)).name  # decode percent-encoding before path lookup
    candidate = md_dir / "Pictures" / name
    return candidate if candidate.exists() else None


_figure_counter = 0


def insert_image(doc, src: str, md_dir: Path, alt: str = ""):
    """Add an image paragraph to the document, or a placeholder if not found."""
    global _figure_counter
    img_path = resolve_image(src, md_dir)
    if img_path is None or img_path.suffix.lower() not in IMAGE_EXTENSIONS:
        para = doc.add_paragraph(f"[Image not found: {src}]")
        para.runs[0].italic = True
        return
    try:
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run()
        run.add_picture(str(img_path), width=MAX_IMAGE_WIDTH)
    except Exception as exc:
        para = doc.add_paragraph(f"[Could not embed image {src}: {exc}]")
        para.runs[0].italic = True
        return
    if alt:
        _figure_counter += 1
        cap = doc.add_paragraph(style="Caption")
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.add_run("Figure ")
        _add_field(cap.add_run(), "SEQ Figure \\* ARABIC", default=str(_figure_counter))
        # Separator + caption text
        cap.add_run(f"  {alt}")


def insert_mermaid(doc, code: str, caption: str = ""):
    """Render a Mermaid diagram via mmdc CLI and embed the resulting PNG."""
    global _figure_counter
    with tempfile.TemporaryDirectory() as tmp:
        mmd_file = Path(tmp) / "diagram.mmd"
        png_file = Path(tmp) / "diagram.png"
        mmd_file.write_text(code, encoding="utf-8")
        try:
            subprocess.run(
                ["mmdc", "-i", str(mmd_file), "-o", str(png_file),
                 "-b", "white", "--scale", "2"],
                check=True, capture_output=True,
            )
        except FileNotFoundError:
            para = doc.add_paragraph("[Mermaid diagram — mmdc not found. Install with: npm install -g @mermaid-js/mermaid-cli]")
            para.runs[0].italic = True
            return
        except subprocess.CalledProcessError as exc:
            para = doc.add_paragraph(f"[Mermaid render error: {exc.stderr.decode().strip()}]")
            para.runs[0].italic = True
            return
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.add_run().add_picture(str(png_file), width=MAX_IMAGE_WIDTH)
        if caption:
            _figure_counter += 1
            cap = doc.add_paragraph(style="Caption")
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.add_run("Figure ")
            _add_field(cap.add_run(), "SEQ Figure \\* ARABIC", default=str(_figure_counter))
            cap.add_run(f"  {caption}")


def add_inline_content(paragraph, children, md_dir: Path | None = None):
    """Add inline tokens (bold, italic, code, text, image) to a paragraph."""
    for child in children or []:
        raw = child.get("raw", "")
        ctype = child.get("type", "")

        if ctype == "strong":
            run = paragraph.add_run()
            run.bold = True
            for sub in child.get("children", []):
                run.text += sub.get("raw", "")
        elif ctype == "emphasis":
            run = paragraph.add_run()
            run.italic = True
            for sub in child.get("children", []):
                run.text += sub.get("raw", "")
        elif ctype == "codespan":
            run = paragraph.add_run(raw)
            run.font.name = "Courier New"
            run.font.size = Pt(10)
        elif ctype == "softbreak" or ctype == "linebreak":
            paragraph.add_run("\n")
        elif ctype == "image" and md_dir is not None:
            src = child.get("attrs", {}).get("url", "")
            img_path = resolve_image(src, md_dir)
            if img_path and img_path.suffix.lower() in IMAGE_EXTENSIONS:
                try:
                    paragraph.add_run().add_picture(str(img_path), width=MAX_IMAGE_WIDTH)
                except Exception:
                    paragraph.add_run(f"[Image: {src}]").italic = True
            else:
                paragraph.add_run(f"[Image not found: {src}]").italic = True
        else:
            paragraph.add_run(raw)


def add_list(doc, token, md_dir: Path, depth: int = 1):
    """Recursively render a list token, preserving nesting depth."""
    ordered = token.get("attrs", {}).get("ordered", False)
    level = min(depth, 3)  # Word only has List Bullet/Number 1-3
    suffix = f" {level}" if level > 1 else ""
    style = f"List Number{suffix}" if ordered else f"List Bullet{suffix}"

    for item in token.get("children", []):
        para = None
        for child in item.get("children", []):
            if child.get("type") in ("block_text", "paragraph"):
                para = doc.add_paragraph(style=style)
                add_inline_content(para, child.get("children", []), md_dir)
            elif child.get("type") == "list":
                add_list(doc, child, md_dir, depth=depth + 1)


_CALLOUT_RE = re.compile(r"^\[!(\w+)\]\s*(.*)", re.DOTALL)
# Callout type → background / text color (extend as needed)
_CALLOUT_STYLES = {
    "info":     ("#D6E4F7", "#1F3864"),
    "note":     ("#D6E4F7", "#1F3864"),
    "warning":  ("#FFF2CC", "#7F6000"),
    "danger":   ("#FCE4D6", "#833C00"),
    "tip":      ("#E2EFDA", "#375623"),
    "success":  ("#E2EFDA", "#375623"),
    "folder":   ("#F2F2F2", "#404040"),
}
_CALLOUT_DEFAULT = ("#D6E4F7", "#1F3864")


def _hex_to_rgb(hex_color: str):
    h = hex_color.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def _set_cell_bg(cell, hex_color: str):
    """Set a table cell's background fill color via XML."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color.lstrip("#"))
    tcPr.append(shd)


def _set_cell_left_border(cell, hex_color: str, size_pt: int = 3):
    """Set a thick left border on a table cell (size in points, 1pt = 8 eighths)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size_pt * 8))   # size in eighths of a point
    left.set(qn("w:space"), "0")
    left.set(qn("w:color"), hex_color.lstrip("#"))
    tcBorders.append(left)
    tcPr.append(tcBorders)


def _style_run(run, bold: bool, italic: bool, hex_color: str, size_pt: int = 9):
    r, g, b = _hex_to_rgb(hex_color)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(r, g, b)


def _add_callout_list(cell, token, md_dir: Path, text_color: str, depth: int = 1):
    """Render a list token into a cell with callout italic styling."""
    ordered = token.get("attrs", {}).get("ordered", False)
    level = min(depth, 3)
    suffix = f" {level}" if level > 1 else ""
    style = f"List Number{suffix}" if ordered else f"List Bullet{suffix}"

    for item in token.get("children", []):
        for child in item.get("children", []):
            if child.get("type") in ("block_text", "paragraph"):
                para = cell.add_paragraph(style=style)
                add_inline_content(para, child.get("children", []), md_dir)
                for run in para.runs:
                    _style_run(run, bold=False, italic=True, hex_color=text_color)
            elif child.get("type") == "list":
                _add_callout_list(cell, child, md_dir, text_color, depth=depth + 1)


def _render_folder_items(cell, items, text_color: str, prefix: str = ""):
    """Recursively render folder tree items into the cell with tree-line prefixes."""
    for idx, item in enumerate(items):
        is_last = idx == len(items) - 1
        connector = "└── " if is_last else "├── "
        child_prefix = prefix + ("    " if is_last else "│   ")

        # Extract the inline children of this list item
        inline_children = []
        sub_list = None
        for child in item.get("children", []):
            if child.get("type") in ("block_text", "paragraph"):
                inline_children = child.get("children", [])
            elif child.get("type") == "list":
                sub_list = child

        para = cell.add_paragraph(style="No Spacing")
        # Tree prefix in monospace
        prefix_run = para.add_run(prefix + connector)
        prefix_run.font.name = "Courier New"
        prefix_run.font.size = Pt(9)
        r, g, b = _hex_to_rgb(text_color)
        prefix_run.font.color.rgb = RGBColor(r, g, b)

        # Inline content with special formatting per token type
        for c in inline_children:
            ctype = c.get("type", "")
            raw = c.get("raw", "")
            if ctype == "emphasis":
                # em → italic grey (dimmed comment)
                run = para.add_run("".join(s.get("raw", "") for s in c.get("children", [])))
                run.font.name = "Courier New"
                run.font.size = Pt(9)
                run.italic = True
                run.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
            elif ctype == "codespan":
                run = para.add_run(raw)
                run.font.name = "Courier New"
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(r, g, b)
            else:
                run = para.add_run(raw)
                run.font.name = "Courier New"
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(r, g, b)

        if sub_list:
            _render_folder_items(cell, sub_list.get("children", []), text_color, prefix=child_prefix)


def render_folder_callout(doc, title: str, children: list, bg_color: str, text_color: str):
    """Render a [!folder] callout as a monospace tree inside a styled 1×1 table."""
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    _set_cell_bg(cell, bg_color)
    _set_cell_left_border(cell, text_color, size_pt=3)

    # Title paragraph
    if title:
        title_para = cell.paragraphs[0]
        run = title_para.add_run(title)
        _style_run(run, bold=True, italic=False, hex_color=text_color)
    else:
        cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)

    # Walk children to find the list token
    for child in children:
        if child.get("type") == "list":
            _render_folder_items(cell, child.get("children", []), text_color)


def render_callout(doc, token, md_dir: Path):
    """Render an Obsidian > [!type] Title callout as a styled 1×1 Word table."""
    children = token.get("children", [])
    if not children:
        return

    # The first child is always a paragraph whose children contain the [!type] header.
    # When the content is a plain paragraph (no list), mistune merges it into the same
    # paragraph separated by a softbreak token:
    #   [text:"["], [text:"!tip] Title"], [softbreak], [text:"Content line"]
    # When the content is a list, it appears as a sibling child of the block_quote.
    first_para_children = children[0].get("children", [])

    # Split on the first softbreak to separate title tokens from inline content tokens
    title_tokens, inline_content_tokens = [], []
    found_break = False
    for c in first_para_children:
        if not found_break and c.get("type") == "softbreak":
            found_break = True
        elif not found_break:
            title_tokens.append(c)
        else:
            inline_content_tokens.append(c)

    raw_title = "".join(c.get("raw", "") for c in title_tokens)
    m = _CALLOUT_RE.match(raw_title)
    if not m:
        # Not a callout — fall back to plain blockquote rendering
        for child in children:
            if child.get("type") == "paragraph":
                para = doc.add_paragraph()
                add_inline_content(para, child.get("children", []), md_dir)
        return

    callout_type = m.group(1).lower()
    title = m.group(2).strip()
    bg_color, text_color = _CALLOUT_STYLES.get(callout_type, _CALLOUT_DEFAULT)

    # Folder callout — special monospace tree renderer
    if callout_type == "folder":
        render_folder_callout(doc, title, children[1:], bg_color, text_color)
        doc.add_paragraph()
        return

    # Build 1×1 table
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    _set_cell_bg(cell, bg_color)
    _set_cell_left_border(cell, text_color, size_pt=3)

    # Title paragraph — bold + italic
    if title:
        title_para = cell.paragraphs[0]
        run = title_para.add_run(title)
        _style_run(run, bold=True, italic=True, hex_color=text_color)
    else:
        cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)

    # Inline content from the same paragraph (after the softbreak)
    if inline_content_tokens:
        para = cell.add_paragraph()
        add_inline_content(para, inline_content_tokens, md_dir)
        for run in para.runs:
            _style_run(run, bold=False, italic=True, hex_color=text_color)

    # Block-level content — remaining siblings (lists, paragraphs)
    for child in children[1:]:
        ctype = child.get("type", "")
        if ctype == "paragraph":
            para = cell.add_paragraph()
            add_inline_content(para, child.get("children", []), md_dir)
            for run in para.runs:
                _style_run(run, bold=False, italic=True, hex_color=text_color)
        elif ctype == "list":
            _add_callout_list(cell, child, md_dir, text_color)

    doc.add_paragraph()  # spacing after callout


def process_tokens(doc, tokens, md_dir: Path):
    """Walk top-level tokens and add content to the document."""
    i = 0
    while i < len(tokens):
        token = tokens[i]
        ttype = token.get("type", "")

        if ttype == "heading":
            level = token.get("attrs", {}).get("level", 1)
            style = f"Heading {min(level, 9)}"
            para = doc.add_paragraph(style=style)
            add_inline_content(para, token.get("children", []), md_dir)

        elif ttype == "paragraph":
            children = token.get("children", [])
            # If the paragraph is a single standalone image, render it block-level
            if len(children) == 1 and children[0].get("type") == "image":
                img_token = children[0]
                src = img_token.get("attrs", {}).get("url", "")
                alt = "".join(c.get("raw", "") for c in img_token.get("children", []))
                insert_image(doc, src, md_dir, alt=alt)
            else:
                para = doc.add_paragraph()
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                add_inline_content(para, children, md_dir)

        elif ttype == "block_code":
            code = token.get("raw", "")
            info = token.get("attrs", {}).get("info", "").strip()
            lang_parts = info.split(None, 1)  # split on first whitespace
            lang = lang_parts[0].lower() if lang_parts else ""
            caption = lang_parts[1].strip() if len(lang_parts) > 1 else ""
            _lang = "yaml" if lang == "yml" else lang
            if _lang == "mermaid":
                insert_mermaid(doc, code, caption=caption)
            elif _lang in ("python", "sql", "bash", "sh", "shell", "json", "yaml"):
                add_highlighted_code(doc, code, _lang)
            else:
                para = doc.add_paragraph(style="No Spacing")
                run = para.add_run(code)
                run.font.name = "Courier New"
                run.font.size = Pt(9)

        elif ttype == "list":
            add_list(doc, token, md_dir, depth=1)

        elif ttype == "table":
            children = token.get("children", [])
            # mistune AST: first child is table_head, second is table_body
            head_node = next((c for c in children if c["type"] == "table_head"), None)
            body_node = next((c for c in children if c["type"] == "table_body"), None)

            head_cells = head_node.get("children", []) if head_node else []
            body_rows = body_node.get("children", []) if body_node else []

            col_count = len(head_cells)
            if col_count == 0:
                i += 1
                continue

            table = doc.add_table(rows=1 + len(body_rows), cols=col_count)
            table.style = "Medium Shading 1 Accent 1"
            table.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Header row — bold cells
            for ci, cell_token in enumerate(head_cells):
                cell = table.rows[0].cells[ci]
                para = cell.paragraphs[0]
                add_inline_content(para, cell_token.get("children", []), md_dir)
                for run in para.runs:
                    run.bold = True

            # Body rows
            for ri, row_token in enumerate(body_rows, start=1):
                for ci, cell_token in enumerate(row_token.get("children", [])):
                    cell = table.rows[ri].cells[ci]
                    para = cell.paragraphs[0]
                    add_inline_content(para, cell_token.get("children", []), md_dir)

            doc.add_paragraph()  # spacing after table

        elif ttype == "block_quote":
            render_callout(doc, token, md_dir)

        elif ttype == "thematic_break":
            doc.add_paragraph("─" * 40)

        elif ttype == "block_html":
            pass  # skip raw HTML

        i += 1


def _add_field(run, instruction: str, default: str = ""):
    """Insert a Word field (PAGE, SEQ, …) into a run.

    Includes a cached result so Word displays the value without needing
    a manual field-update (Ctrl+A F9).
    """
    # begin
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)

    # instruction
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    run._r.append(instr)

    # separate — marks start of cached result
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run._r.append(fld_sep)

    # cached result text (shown until Word recalculates)
    cached = OxmlElement("w:t")
    cached.text = default
    run._r.append(cached)

    # end
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_end)


def _add_page_number(run):
    _add_field(run, "PAGE", default="1")


def _insert_title_section_break(para):
    """Attach a next-page section break with vertical centering to the title paragraph.

    This confines vAlign=center to the title page only; the rest of the
    document uses the default top alignment.
    """
    pPr = para._p.get_or_add_pPr()
    sectPr = OxmlElement("w:sectPr")

    # Next-page break so content starts on a fresh page
    typ = OxmlElement("w:type")
    typ.set(qn("w:val"), "nextPage")
    sectPr.append(typ)

    # Vertical centering for this section only
    vAlign = OxmlElement("w:vAlign")
    vAlign.set(qn("w:val"), "center")
    sectPr.append(vAlign)

    pPr.append(sectPr)


def _set_para_border(para, side: str, hex_color: str = "2E74B5", size_pt: int = 1):
    """Add a single-line border on the given side ('bottom' or 'top') of a paragraph."""
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    border = OxmlElement(f"w:{side}")
    border.set(qn("w:val"), "single")
    border.set(qn("w:sz"), str(size_pt * 8))
    border.set(qn("w:space"), "1")
    border.set(qn("w:color"), hex_color.lstrip("#"))
    pBdr.append(border)
    pPr.append(pBdr)


def _remove_table_borders(table):
    """Remove all borders from a table via XML (makes it invisible)."""
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        tblBorders.append(el)
    tblPr.append(tblBorders)


def add_header(doc, title: str, footer_text: str = "", logo_path: Path | None = None):
    """Add a header with the document title left and optional logo right,
    and a footer with footer text left and page number right."""
    section = doc.sections[0]

    # Replace the default empty paragraph with a borderless 1×2 table
    header = section.header
    # Clear the existing paragraph (keep it to avoid empty-header issues but hide it)
    default_para = header.paragraphs[0]
    default_para.clear()

    tbl = header.add_table(rows=1, cols=2, width=Inches(6.5))
    _remove_table_borders(tbl)

    # Left cell — title text
    left_cell = tbl.cell(0, 0)
    left_para = left_cell.paragraphs[0]
    left_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run_title = left_para.add_run(title)
    run_title.font.size = Pt(9)
    run_title.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    # Right cell — logo image (if found)
    right_cell = tbl.cell(0, 1)
    right_para = right_cell.paragraphs[0]
    right_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if logo_path and logo_path.exists():
        right_para.add_run().add_picture(str(logo_path), height=Pt(18))

    # Draw the blue line as a cell bottom border on both cells so it stays one continuous line
    for cell in (left_cell, right_cell):
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "8")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "2E74B5")
        tcBorders.append(bottom)
        tcPr.append(tcBorders)

    # Footer — footer text left, page number right
    footer_para = section.footer.paragraphs[0]
    footer_para.clear()
    footer_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    _set_para_border(footer_para, "top")
    run_left = footer_para.add_run(footer_text)
    run_left.font.size = Pt(9)
    run_left.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    run_page = footer_para.add_run("\t\t")
    run_page.font.size = Pt(9)
    run_page.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    _add_page_number(run_page)


_FRONTMATTER_RE = re.compile(r"^\s*---\s*\n.*?\n---\s*\n", re.DOTALL)


def parse_frontmatter(md_text: str) -> dict:
    """Extract the YAML frontmatter as a dict. Returns {} if none found."""
    m = _FRONTMATTER_RE.match(md_text)
    if not m:
        return {}
    try:
        return yaml.safe_load(m.group(0).strip("- \n")) or {}
    except yaml.YAMLError:
        return {}


def _insert_toc(doc):
    """Insert a Word TOC field that Word populates on first open (Ctrl+A F9)."""
    para = doc.add_paragraph()
    run = para.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    fld_begin.set(qn("w:dirty"), "true")
    run._r.append(fld_begin)

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    run._r.append(instr)

    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_end)

    # Page break after TOC so content starts on a fresh page
    doc.add_page_break()


def strip_frontmatter(md_text: str) -> str:
    """Remove YAML frontmatter block (Obsidian properties) from the top of the file."""
    return _FRONTMATTER_RE.sub("", md_text, count=1)


def convert(md_path: Path, out_path: Path, ignore_properties: bool = False):
    global _figure_counter
    _figure_counter = 0
    md_text = md_path.read_text(encoding="utf-8")
    frontmatter = parse_frontmatter(md_text)
    if ignore_properties:
        md_text = strip_frontmatter(md_text)
    md_text = preprocess_obsidian(md_text)  # ![[image.png]] → ![image.png](image.png)

    md = mistune.create_markdown(renderer=None, plugins=["table"])  # AST renderer
    tokens = md(md_text)

    fm_lower = {k.lower(): v for k, v in frontmatter.items()}
    header_text = str(fm_lower.get("header", md_path.stem))
    footer_text = str(fm_lower["footer"]) if "footer" in fm_lower else ""
    logo_path = md_path.parent.resolve() / "Pictures" / "logo.png"
    doc = Document()
    add_header(doc, header_text, footer_text=footer_text, logo_path=logo_path)
    title_para = doc.add_paragraph(md_path.stem, style="Title")
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _insert_title_section_break(title_para)
    _insert_toc(doc)
    process_tokens(doc, tokens, md_dir=md_path.parent.resolve())
    for section in doc.sections:
        section.top_margin    = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin   = Inches(1.0)
        section.right_margin  = Inches(1.0)
    doc.save(out_path)
    print(f"Saved: {out_path}")


OUTPUT_DIR = Path.cwd()


def main():
    parser = argparse.ArgumentParser(description="Convert Markdown to DOCX")
    parser.add_argument("input", help="Input .md file")
    parser.add_argument(
        "-o", "--output", help="Output .docx file path (overrides --output-dir)"
    )
    parser.add_argument(
        "--include-properties",
        action="store_true",
        help="Include Obsidian YAML frontmatter in the output (stripped by default)",
    )
    parser.add_argument(
        "-d", "--output-dir",
        help="Directory for the output file (default: current working directory)",
        type=Path,
        default=OUTPUT_DIR,
    )
    args = parser.parse_args()

    md_path = Path(args.input).resolve()
    if not md_path.exists():
        print(f"Error: file not found: {md_path}", file=sys.stderr)
        sys.exit(1)

    if args.output:
        out_path = Path(args.output)
    elif args.output_dir is not OUTPUT_DIR:
        out_path = args.output_dir / md_path.with_suffix(".docx").name
    else:
        out_path = md_path.with_suffix(".docx")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    convert(md_path, out_path, ignore_properties=not args.include_properties)


if __name__ == "__main__":
    main()
