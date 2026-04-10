# md-docx-converter

Converts Obsidian Markdown files to Word (`.docx`) documents with rich formatting: syntax-highlighted code, images with captions, callout boxes, folder trees, Mermaid diagrams, tables, and more.

---

## Requirements

```bash
uv sync
```

| Package | Purpose |
|---|---|
| `python-docx` | Build `.docx` files |
| `mistune` | Parse Markdown to AST |
| `pygments` | Syntax highlighting |
| `pyyaml` | Parse YAML frontmatter |

**For Mermaid diagrams** (optional):

```bash
npm install -g @mermaid-js/mermaid-cli
```

---

## Usage

```bash
uv run python convert.py <input.md> [options]
```

| Option | Description |
|---|---|
| `-o <file>` | Output `.docx` path (overrides `--output-dir`) |
| `-d <dir>` | Output directory (default: same folder as the source `.md` file) |
| `--include-properties` | Include Obsidian YAML frontmatter in the output (stripped by default) |

---

## Markdown authoring guide

### Frontmatter (Obsidian properties)

Frontmatter is **stripped by default**. Three special keys are read and applied to the document:

```yaml
---
tags:
  - MyTag
Header: Text shown in the page header
Footer: Text shown in the page footer
---
```

| Key | Effect |
|---|---|
| `Header` | Appears in the Word header (left side, every content page). Defaults to the filename if omitted. |
| `Footer` | Appears in the Word footer (left side, every page). Page number appears on the right. |

> Use `--include-properties` if you want frontmatter written as content into the document.

---

### Document title

The **filename** (without extension) is automatically used as the Word document title — centered and vertically centred on its own first page. No special syntax needed.

---

### Table of contents

A Table of Contents is automatically inserted on the page after the title. It covers `Heading 1` – `Heading 3`.

> **Note:** The TOC renders blank when the file is first opened. Press `Ctrl+A` then `F9` in Word to update all fields and populate it.

---

### Headings

```markdown
# Heading 1
## Heading 2
### Heading 3
#### Heading 4
```

Maps to Word's built-in `Heading 1` – `Heading 6` styles. Headings are automatically included in the Table of Contents.

---

### Paragraphs and inline formatting

```markdown
Normal paragraph text is justified automatically.

**Bold text**, *italic text*, `inline code`.
```

---

### Lists

Both tight (no blank lines) and loose (blank lines between items) lists are supported. Nesting up to 3 levels deep.

**Unordered:**
```markdown
- Item one
- Item two
- Item three
```

**Ordered:**
```markdown
1. First step
2. Second step
3. Third step
```

**Nested (numbered inside bulleted):**
```markdown
- APSA
    1. service-one
    2. service-two
- CIAM
    1. service-three
```

---

### Tables

```markdown
| Name  | Role     | Status |
|-------|----------|--------|
| Alice | Engineer | Active |
| Bob   | Designer | Active |
```

- Header row is rendered bold.
- Inline formatting inside cells is supported.
- Tables use the `Medium Shading 1 Accent 1` style and are centered.

---

### Code blocks

Fenced code blocks with syntax highlighting. Supported languages:

| Language tag | Highlighted |
|---|---|
| `python` | Yes |
| `sql` | Yes |
| `bash` / `sh` / `shell` | Yes |
| `json` | Yes |
| `yaml` / `yml` | Yes |
| `mermaid` | Rendered as image (requires `mmdc`) |
| Any other | Plain `Courier New` 9pt |

The color scheme is JetBrains-inspired (white background): keywords blue, strings green, comments grey, numbers indigo, functions/classes teal, decorators orange, built-ins purple.

````markdown
```python
def hello(name: str) -> str:
    return f"Hello, {name}!"
```
````

---

### Mermaid diagrams

Mermaid code blocks are rendered to PNG via the `mmdc` CLI and embedded as centered images. An optional caption can be added after the language tag.

**Requirement:** `npm install -g @mermaid-js/mermaid-cli`

````markdown
```mermaid
flowchart LR
    A[Ingest] --> B[Normalize]
    B --> C[Correlate]
    C --> D[Alert]
```
````

**With caption:**
````markdown
```mermaid Data flow overview
flowchart LR
    A[Ingest] --> B[Normalize]
```
````

If `mmdc` is not installed, a placeholder message is inserted instead of crashing.

---

### Images

**Obsidian wikilink (no caption):**
```markdown
![[Pasted image 20240101.png]]
```

**Obsidian wikilink with caption:**
```markdown
![[Pasted image 20240101.png|My caption text]]
```

**Standard Markdown:**
```markdown
![Caption text](Pictures/screenshot.png)
```

- Images are resolved from the **`Pictures/` folder** inside the same directory as the `.md` file.
- A `logo.png` file in `Pictures/` is automatically used as the header logo (right side).
- Filenames with spaces are handled automatically.
- If an image is not found a placeholder `[Image not found: ...]` is inserted.
- Captions are rendered as `Figure N  <caption>` using Word's `Caption` style, numbered sequentially.
- Images and captions are centered.
- Maximum image width is 5.5" (fits inside standard 1" margins).

---

### Horizontal rule

A Markdown thematic break is rendered as a line of `─` characters:

```markdown
---
```

---

### Callouts (info boxes)

Renders as a styled 1×1 table with a colored background, thick left border, bold-italic title, and italic content.

**Syntax:**
```markdown
> [!type] Title text
> Content line or paragraph.
> - Bullet item one
> - Bullet item two
```

- The **title is optional** — omit it and write content directly.
- Content supports plain paragraphs and bullet/numbered lists.
- Title is rendered **bold + italic**; content is rendered *italic*.

---

#### `[!info]` and `[!note]`

General information, context, summaries, logical flows.

- Background: `#D6E4F7` (light blue) · Text: `#1F3864` (dark navy)

```markdown
> [!info] Flujo lógico de datos
> - Eventos llegan a través de BHII → BHOM.
> - BHOM aplica normalización y deduplicación.
> - BMC Helix AIOps genera situaciones.
```

```markdown
> [!note] Nota
> Este componente requiere configuración previa del tenant.
```

---

#### `[!warning]`

Caveats, prerequisites, things to watch out for.

- Background: `#FFF2CC` (light yellow) · Text: `#7F6000` (dark amber)

```markdown
> [!warning] Fuera de alcance
> - Incidentes ITSM, change/problem/request.
> - Flujos de service desk.
```

---

#### `[!danger]`

Critical issues, blocking conditions, errors.

- Background: `#FCE4D6` (light orange-red) · Text: `#833C00` (dark brown)

```markdown
> [!danger] Riesgo crítico
> Sin configuración de rate limits, el conector puede saturar la API.
```

---

#### `[!tip]` and `[!success]`

Recommendations, confirmations, best practices, positive outcomes.

- Background: `#E2EFDA` (light green) · Text: `#375623` (dark green)

```markdown
> [!tip] Recomendación
> Usar márgenes normales para documentos técnicos.
```

```markdown
> [!success] Validado en DEV
> - Conectores activos y reportando eventos.
> - Políticas de normalización aplicando correctamente.
```

---

#### `[!folder]`

Renders a folder/file tree in monospace with `├──`, `└──`, `│` tree lines.

- Background: `#F2F2F2` (light grey) · Text: `#404040` (dark grey)
- Items are rendered in `Courier New`.
- `*italic text*` inside an item is rendered dimmed grey (useful for comments).
- `` `code` `` inside an item is rendered in the same monospace style.

```markdown
> [!folder] Project Structure
> - src/
>   - components/
>     - Header.tsx
>     - Footer.tsx
>   - utils/
>     - helpers.ts *(generated)*
> - README.md
> - package.json
```

---

## File and folder layout

```
your-vault/
├── MyDocument.md          # source file
└── Pictures/
    ├── logo.png           # header logo (auto-detected)
    ├── screenshot.png     # referenced images
    └── diagram.png
```

The converter always looks for images in `Pictures/` relative to the `.md` file. The output `.docx` is saved in the same folder as the source file by default.

---

## Output structure

| Element | Word style / behavior |
|---|---|
| Filename | `Title` — centered, vertically centered on page 1 |
| Table of contents | Word TOC field (update with Ctrl+A F9), covers H1–H3 |
| `# Heading` | `Heading 1` |
| `## Heading` | `Heading 2` |
| Paragraph | `Normal` — justified |
| Bullet item | `List Bullet` / `List Bullet 2` / `List Bullet 3` |
| Numbered item | `List Number` / `List Number 2` / `List Number 3` |
| Table | `Medium Shading 1 Accent 1` — centered |
| Code block | `No Spacing`, `Courier New` 9pt, syntax-highlighted |
| Mermaid block | Centered PNG image via `mmdc` |
| Image caption | `Caption` style — `Figure N  text` |
| Callout box | 1×1 styled table with left border |
| Folder tree | 1×1 grey table, monospace tree lines |
| Horizontal rule | Line of `─` characters |
| Header | Title text (left) + logo (right) with blue bottom line |
| Footer | `Footer` property (left) + page number (right) with blue top line |
| Margins | 1" all sides (Normal) |
