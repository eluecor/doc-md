# DocxMD Studio

**Bidirectional Markdown + LaTeX ↔ Microsoft Word (`.docx`) Editor**

🚀 **Live Demo (GitHub Pages):** https://eluecor.github.io/doc-md/

DocxMD Studio is a standalone, zero-backend web application built with **HTML, JavaScript, and CSS** for authoring technical documents in Markdown with LaTeX math and converting them bidirectionally with **Microsoft Word (`.docx`)** while preserving custom styles, native Word equations (OMML), tables, images, charts, and vector shapes.

---

## Key Features

- **Word-Style Ribbon Interface**: Familiar Office-inspired title bar, Quick Access Toolbar, collapsible ribbon (`Ctrl+F1`), custom style gallery, and multi-document tab bar.
- **Bidirectional `.docx` ↔ Markdown Round-Trip**:
  - **Import**: Open `.docx`, `.pdf`, `.md`/`.markdown`, `.txt`, `.zip` (`.md` + `media/`), or image files.
  - **Export**: Export to `.docx` (Word), `.html` (standalone web), `.md` (embedded Base64 or canonical file/clipboard), `.zip` (`.md` + `media/`), and print-ready `.pdf`.
- **Custom Word Styles Preservation**:
  - **Headings**: `Titulo` (`# ... {.Titulo}`), `Titulo 1` (`# ...`), `Titulo 2` (`## ...`), `Titulo 3` (`### ...`), `Titulo 4` (`#### ...`).
  - **Paragraphs**: `Normal`, `Normal Rev` (red text `{.Normal-Rev}`), `Normal OK` (green text `{.Normal-OK}`).
  - **Lists**:
    - Bulleted: `Párrafo lista` (`- ...`), `Párrafo lista Rev` (`- ... {.Parrafo-lista-Rev}`), `Párrafo lista OK` (`- ... {.Parrafo-lista-OK}`).
    - Numbered: `Párrafo numerado` (`1. ...`), `Párrafo numerado Rev` (`1. ... {.Parrafo-numerado-Rev}`), `Párrafo numerado OK` (`1. ... {.Parrafo-numerado-OK}`).
  - **Tables & Figures**: `Tabla`, `Pie de Tabla` (`{.Pie-de-Tabla}`), `Imagen` (`![...](media/...) {.Imagen}`), `Pie de Imagen` (`{.Pie-de-Imagen}`).
  - **Custom Style Editor**: Inspect and customize Word style mappings directly in the UI.
- **Bidirectional Equation Editor (`Ctrl+E`)**:
  - Real-time synchronization between **MathLive** visual editor ↔ **LaTeX** ↔ **Markdown** (`$...$` / `$$...$$`) ↔ **Word preview**.
  - Click any rendered formula in the preview pane to highlight, locate in Markdown, and edit it visually or in LaTeX.
  - Native Word **OMML** (`<m:oMath>` / `<m:oMathPara>`) conversion on `.docx` import and export (via KaTeX MathML + `mathml2omml-plus`).
  - Automatic offline fallback to **KaTeX + LaTeX** with a symbol and structure template gallery when MathLive CDN is unavailable.
- **Images, Shapes & Charts**:
  - **Images**: Extracts `word/media/*` into a local asset store (`media/...`) with preview, drag-and-drop / `Ctrl+V` paste support, and `.docx` re-embedding.
  - **Shapes**: DrawingML/VML shapes from Word import as editable `<svg>` blocks in Markdown. Unmodified shapes preserve their original XML on `.docx` export; edited or newly created shapes (via the **SVG Shape Builder**) are rasterized to high-resolution PNGs inside the `.docx`.
  - **Charts**: Built-in **Chart Builder** modal for creating and embedding charts.
- **Productivity & Review Tools**:
  - **Command Palette** (`Ctrl+Shift+P`), **Find & Replace** (`Ctrl+F`), **Undo/Redo** (`Ctrl+Z` / `Ctrl+Y`).
  - **Document Outline**: Live heading index and navigation pane.
  - **Review Comments & Version History**: Comment tracking and snapshot line diffs powered by a background Web Worker (`md-worker.js`).
  - **Assets Manager**: Browse and manage embedded images and SVG shapes.

---

## Getting Started

### Option 1: Windows Local Server (Recommended)

Double-click `iniciar-servidor.bat` (or run `server.ps1` with PowerShell). This starts a lightweight local HTTP server on `http://127.0.0.1:8090/` (automatically trying ports `8090`–`8099` if busy) and opens the app in your default browser.

```bat
iniciar-servidor.bat
```

Or via PowerShell:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\server.ps1 -Port 8090
```

### Option 2: Any Static HTTP Server

Because DocxMD Studio is pure HTML/JS/CSS (with a Web Worker `md-worker.js`), you can serve the folder with any static web server:

```bash
python -m http.server 8090
```

Then open `http://127.0.0.1:8090/` in your browser.

---

## Project Structure

```text
docx-markdown-studio/
├── index.html             # Application shell, Ribbon UI, and modals
├── styles.css             # Word-inspired light/dark styling and print CSS
├── app.js                 # Core editor state, UI controllers, and sync engine
├── docx-bridge.js         # Bidirectional .docx / OMML / DrawingML parser & builder
├── md-worker.js           # Web Worker for line indexing, search, outline, and diffs
├── server.ps1             # Local PowerShell static HTTP server (Windows)
├── iniciar-servidor.bat   # One-click Windows launcher
├── README.md              # Project documentation
└── vendor/                # Bundled offline dependencies
    ├── jszip.min.js       # ZIP/.docx archive handling
    ├── katex.min.js       # Offline LaTeX rendering & MathML generation
    ├── katex.min.css
    └── fonts/             # KaTeX WOFF2 web fonts
```

---

## Screenshots

| Main Workspace (Ribbon + Split Editor & Preview) | Bidirectional Equation Editor (`Ctrl+E`) |
| :---: | :---: |
| ![Main Workspace](screenshots/01-main-workspace.png) | ![Equation Editor](screenshots/02-equation-editor.png) |

| Document Outline & Style Panel | SVG Shape Builder |
| :---: | :---: |
| ![Outline and Styles](screenshots/03-outline-and-styles.png) | ![SVG Shape Builder](screenshots/04-svg-shape-builder.png) |

---

## Bundled Dependencies

- [JSZip](https://stuk.github.io/jszip/) — Client-side `.docx` and `.zip` archive reading/writing
- [KaTeX](https://katex.org/) — Fast offline math rendering and MathML generation
- [MathLive](https://cortexjs.io/mathlive/) *(optional CDN)* — Visual WYSIWYG math editor with automatic offline KaTeX fallback
