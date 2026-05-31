# Markdown-to-DOCX Specification Converter

This Python tool compiles a specification Markdown (`.md`) file into a highly polished, professionally styled Microsoft Word (`.docx`) document. 

It handles advanced layout configurations (A3 Portrait page setup), custom typography replacement, data table styling, Callout note blocks, syntax highlighting, network-cached Mermaid diagram rendering, and Pillow-based local ASCII diagram conversion.

---

## Features

### 1. Modern Typography & Custom Geometry
* **A3 Portrait Page Geometry**: Configured with a `11.69" x 16.54"` canvas and `1-inch` margins to align complex structural tables and block elements cleanly.
* **Prose & Code Fonts**: Easily replace Calibri and Consolas with modern typefaces (e.g. Arial, Roboto Mono) via command-line arguments.
* **Cover Page Generation**: Automatically extracts metadata (Title, Subtitle, Date, Authors, Repo version) to lay out a structured cover sheet, appending a section page-break.

### 2. Advanced Layout Rendering
* **Styled Tables**: Headers are styled with a Dark Blue background (`#1F497D`) and bold white text. Body rows use tight cell margins and alternating backgrounds (`#EEF4FB` / `#FFFFFF`) to maintain readability.
* **Callout Note Boxes**: Standard blockquotes (`> text`) are styled as single-cell warning blocks featuring a yellow background (`#FFF3CD`) and an amber left border (`3pt #FFC107`).
* **Heading Borders**: Main sections (Heading level 1 and 2) automatically receive bottom border rules (`#1F497D`) to break up prose sections visually.

### 3. Diagram Compilation & Caching
* **Mermaid Ink Integration**: Automatically parses Mermaid syntax blocks, base64 encodes the graph definitions, fetches high-resolution PNG structures via the `mermaid.ink` REST API, and inserts them scaled and centered.
* **MD5 Cache System**: Mermaid and ASCII diagrams are hashed to prevent redundant downloads and rebuilds. Cached files are stored in your configured caching folder.
* **Aspect Ratio Scaling**: Oversized diagrams are automatically scaled down to fit the printable margin cap of `9.5 inches` while maintaining height proportions.

### 4. Monokai Syntax Highlighting
* **Pygments Lexing**: Integrates syntax highlighting using the `pygments` library.
* **Dual Theme Formatting**:
  * *Highlighted Code*: Supported programming language blocks (such as `systemverilog`) are rendered in a dark Monokai layout (`#272822` background, `#3E3D32` borders) with colored runs matching Token mappings.
  * *Fallback Code*: Unlabeled code blocks or unsupported languages fall back to a clean, light-grey text block layout (`#F8F9FA` background, `#E9ECEF` border).

### 5. Local ASCII Art Image rendering
* **Text Diagram Classifier**: Features a heuristic classifier that detects boxes, borders (`+---+`), and connected drawing symbols to separate diagrams from normal code segments or directory trees.
* **No-Wrap PIL Renderer**: Renders detected text diagrams into crisp PNG diagrams using local system monospace fonts (Menlo, Courier New). This guarantees box-drawing borders align perfectly and never wrap on different Word viewers.

---

## Dependencies

The script requires **Python 3.9+** and the following dependencies:

* **python-docx** (DOCX generation)
* **requests** (Mermaid API downloads)
* **Pillow** (ASCII image rendering & scaling dimensions)
* **pygments** (Optional; needed for Monokai syntax highlighting)

### Installation

You can install all dependencies via `pip` or your favorite package manager:

```bash
pip install python-docx requests Pillow pygments
```

---

## Command Line Usage

Execute the script from your terminal using the following options:

```bash
python3 markdown2docx.py [input_file.md] [FLAGS]
```

### Supported Arguments & Flags

| Option / Flag | Argument Type | Default Value | Description |
|---|---|---|---|
| `markdown_file` | Positional | `specification.md` | Path to the input markdown specification file. |
| `--font` | `str` | `Calibri` | Font family used for standard body prose (e.g. `"Arial"`). |
| `--mono-font` | `str` | `Consolas` | Monospaced font family used for code blocks and tables (e.g. `"Roboto Mono"`). |
| `--highlight` | *switch* | `False` | Enables Monokai syntax highlighting for code blocks using Pygments. |
| `--render-ascii` | *switch* | `False` | Enables Pillow-based rendering of ASCII/Unicode text diagrams into PNGs. |
| `--cache-dir` | `str` | `.mermaid_cache` | Directory to store fetched or rendered diagram files. |

### Compilation Examples

1. **Baseline compilation** (Standard Calibri/Consolas formatting):
   ```bash
   python3 markdown2docx.py specification.md
   ```

2. **Full Premium Layout compilation** (Custom typography, Pygments syntax highlighting, and text diagram rendering):
   ```bash
   python3 markdown2docx.py specification.md --font "Arial" --mono-font "Roboto Mono" --highlight --render-ascii
   ```

The script automatically names the generated output document based on active features, using the base name of the input file. For example, if the input is `specification.md`:
`specification_Arial_RobotoMono_Highlighted_Ascii.docx`

---

## Code Architecture

The script has been refactored to conform to clean code standards and decouples globals into a single config state:

* **`Config`**: A dataclass holding paths and compilation parameters.
* **`insert_scaled_image()`**: Unified image loader that opens files via context managers and calculates A3 scaling.
* **`parse_metadata()`**: Extractor for frontmatter titles, subtitles, and document revisions.
* **`render_cover_page()`**: Standardized cover-page drawing logic.
* **`render_block()`**: Dispatch loop that renders blocks to paragraphs and tables.

---

## Privacy & Security (External APIs)

> [!WARNING]
> This script sends encoded Mermaid diagram code blocks to the public web service `https://mermaid.ink/` to retrieve PNG images. 
> If your Markdown document contains confidential, proprietary, or sensitive specification logic inside Mermaid code blocks, that data will be sent over the internet to a third-party server.
>
> To safeguard sensitive designs:
> 1. Disable Mermaid block processing or run a local rendering service.
> 2. Ensure your diagrams do not contain plain-text credentials or proprietary structural details.

---

## Running Unit & Integration Tests

A comprehensive unit test suite with 30 assertions covers parsing, layout colors, image scaling calculations, and integration flows. Run the test suite using Python's built-in `unittest` module:

```bash
python3 -m unittest test_markdown2docx.py
```
