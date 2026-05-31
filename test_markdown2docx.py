import os
import unittest
import tempfile
import shutil
from unittest.mock import patch, MagicMock
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn
from PIL import Image

# Import functions from the script under test
import markdown2docx

class TestGenerateDocx(unittest.TestCase):

    def setUp(self):
        # Create a temp directory for tests that read/write files (cache, images)
        self.test_dir = tempfile.mkdtemp()
        
        # Instantiate standard test configuration
        self.config = markdown2docx.Config(
            md_path="dummy.md",
            cache_dir=self.test_dir,
            sans_font="Calibri",
            mono_font="Consolas",
            highlight_code=False,
            render_ascii=False
        )

    def tearDown(self):
        # Clean up temp directory
        shutil.rmtree(self.test_dir)

    # --- 1. Tests for split_table_row ---
    def test_split_table_row_simple(self):
        row = "| Cell 1 | Cell 2 | Cell 3 |"
        result = markdown2docx.split_table_row(row)
        self.assertEqual(result, ["Cell 1", "Cell 2", "Cell 3"])

    def test_split_table_row_escaped_pipe(self):
        row = r"| Cell with \| pipe | Cell 2 |"
        result = markdown2docx.split_table_row(row)
        self.assertEqual(result, ["Cell with | pipe", "Cell 2"])

    def test_split_table_row_empty_cells(self):
        row = "| | Cell 2 | |"
        result = markdown2docx.split_table_row(row)
        self.assertEqual(result, ["", "Cell 2", ""])

    # --- 2. Tests for is_ascii_diagram ---
    def test_is_ascii_diagram_unicode_box(self):
        text = "┌──────────┐\n│ Diagram  │\n└──────────┘"
        self.assertTrue(markdown2docx.is_ascii_diagram(text))

    def test_is_ascii_diagram_traditional_ascii(self):
        text = "+----------+\n| Diagram  |\n+----------+"
        self.assertTrue(markdown2docx.is_ascii_diagram(text))

    def test_is_ascii_diagram_double_border(self):
        text = "+==========+\n| Diagram  |\n+==========+"
        self.assertTrue(markdown2docx.is_ascii_diagram(text))

    def test_is_ascii_diagram_file_tree(self):
        text = "├── file.txt\n└── folder/\n    └── subfile.txt"
        self.assertFalse(markdown2docx.is_ascii_diagram(text))

    def test_is_ascii_diagram_plain_code(self):
        text = "def hello_world():\n    print('Hello World')\n    return True"
        self.assertFalse(markdown2docx.is_ascii_diagram(text))

    def test_is_ascii_diagram_high_density_symbols(self):
        text = "   A ----> B\n   |       |\n   v       v\n   C <---- D"
        self.assertTrue(markdown2docx.is_ascii_diagram(text))

    # --- 3. Tests for get_monokai_color ---
    @unittest.skipIf(not markdown2docx.PYGMENTS_AVAILABLE, "Pygments library not available")
    def test_get_monokai_color_known(self):
        from pygments.token import Token
        color = markdown2docx.get_monokai_color(Token.Comment)
        self.assertEqual(color, RGBColor(0x75, 0x71, 0x5E))

    @unittest.skipIf(not markdown2docx.PYGMENTS_AVAILABLE, "Pygments library not available")
    def test_get_monokai_color_traversal(self):
        from pygments.token import Token
        color = markdown2docx.get_monokai_color(Token.Comment.Single)
        self.assertEqual(color, RGBColor(0x75, 0x71, 0x5E))

    def test_get_monokai_color_unknown(self):
        color = markdown2docx.get_monokai_color(None)
        self.assertEqual(color, RGBColor(0xF8, 0xF8, 0xF2))

    # --- 4. Tests for parse_markdown_blocks ---
    def test_parse_markdown_blocks_headings(self):
        lines = [
            "# Heading 1",
            "## Heading 2",
            "### Heading 3",
            "#### Heading 4"
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 4)
        self.assertEqual(blocks[0], {"type": "heading", "level": 1, "text": "Heading 1"})
        self.assertEqual(blocks[1], {"type": "heading", "level": 2, "text": "Heading 2"})
        self.assertEqual(blocks[2], {"type": "heading", "level": 3, "text": "Heading 3"})
        self.assertEqual(blocks[3], {"type": "heading", "level": 4, "text": "Heading 4"})

    def test_parse_markdown_blocks_blockquote(self):
        lines = [
            "> This is a note box line 1",
            "> line 2 of note box"
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0], {"type": "blockquote", "text": "This is a note box line 1 line 2 of note box"})

    def test_parse_markdown_blocks_code(self):
        lines = [
            "```python",
            "def foo():",
            "    return 'bar'",
            "```"
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0], {
            "type": "code",
            "lang": "python",
            "text": "def foo():\n    return 'bar'"
        })

    def test_parse_markdown_blocks_lists(self):
        lines = [
            "- Bullet item 1",
            "  - Nested bullet",
            "1. Numbered item 1"
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 3)
        self.assertEqual(blocks[0], {"type": "list_item", "list_type": "bullet", "indent": 0, "text": "Bullet item 1"})
        self.assertEqual(blocks[1], {"type": "list_item", "list_type": "bullet", "indent": 1, "text": "Nested bullet"})
        self.assertEqual(blocks[2], {"type": "list_item", "list_type": "numbered", "indent": 0, "text": "Numbered item 1"})

    def test_parse_markdown_blocks_tables(self):
        lines = [
            "| Header 1 | Header 2 |",
            "|----------|----------|",
            "| Row 1 A  | Row 1 B  |"
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0]["type"], "table")
        self.assertEqual(blocks[0]["lines"], ["| Header 1 | Header 2 |", "| Row 1 A  | Row 1 B  |"])

    def test_parse_markdown_blocks_paragraphs(self):
        lines = [
            "This is paragraph one.",
            "It has two lines.",
            "",
            "This is paragraph two."
        ]
        blocks = markdown2docx.parse_markdown_blocks(lines)
        self.assertEqual(len(blocks), 2)
        self.assertEqual(blocks[0], {"type": "paragraph", "text": "This is paragraph one. It has two lines."})
        self.assertEqual(blocks[1], {"type": "paragraph", "text": "This is paragraph two."})

    # --- 5. Tests for add_formatted_text ---
    def test_add_formatted_text_mixed_formatting(self):
        doc = Document()
        p = doc.add_paragraph()
        markdown2docx.add_formatted_text(p, "Normal **bold** *italic* `code` text", self.config)
        
        runs = p.runs
        self.assertEqual(len(runs), 7)
        
        self.assertEqual(runs[0].text, "Normal ")
        self.assertFalse(runs[0].bold)
        self.assertFalse(runs[0].italic)

        self.assertEqual(runs[1].text, "bold")
        self.assertTrue(runs[1].bold)
        self.assertFalse(runs[1].italic)

        self.assertEqual(runs[2].text, " ")

        self.assertEqual(runs[3].text, "italic")
        self.assertFalse(runs[3].bold)
        self.assertTrue(runs[3].italic)

        self.assertEqual(runs[4].text, " ")

        self.assertEqual(runs[5].text, "code")
        self.assertEqual(runs[5].font.name, self.config.mono_font)
        self.assertEqual(runs[5].font.color.rgb, RGBColor(0x9E, 0x2A, 0x2B))

        self.assertEqual(runs[6].text, " text")

    # --- 6. Tests for render_ascii_to_image ---
    def test_render_ascii_to_image_creation(self):
        diagram = "+-----+\n| CPU |\n+-----+"
        out_path = os.path.join(self.test_dir, "test_diagram.png")
        success = markdown2docx.render_ascii_to_image(diagram, out_path)
        self.assertTrue(success)
        self.assertTrue(os.path.exists(out_path))
        from PIL import Image
        with Image.open(out_path) as img:
            self.assertEqual(img.format, "PNG")
            self.assertGreater(img.size[0], 0)
            self.assertGreater(img.size[1], 0)

    # --- 7. Tests for fetch_mermaid_diagram ---
    @patch("markdown2docx.requests.get")
    def test_fetch_mermaid_diagram_cache_hit(self, mock_get):
        dummy_code = "graph TD; A-->B;"
        import hashlib
        code_hash = hashlib.md5(dummy_code.encode("utf-8")).hexdigest()
        cached_file = os.path.join(self.test_dir, f"{code_hash}.png")
        
        with open(cached_file, "wb") as f:
            f.write(b"fake image data")

        path = markdown2docx.fetch_mermaid_diagram(dummy_code, self.config)
        
        self.assertEqual(path, cached_file)
        mock_get.assert_not_called()

    @patch("markdown2docx.requests.get")
    def test_fetch_mermaid_diagram_cache_miss_success(self, mock_get):
        mock_response = MagicMock()
        mock_response.status_code = 200
        mock_response.content = b"mermaid png data"
        mock_get.return_value = mock_response

        dummy_code = "graph TD; A-->B;"
        import hashlib
        code_hash = hashlib.md5(dummy_code.encode("utf-8")).hexdigest()
        cached_file = os.path.join(self.test_dir, f"{code_hash}.png")

        path = markdown2docx.fetch_mermaid_diagram(dummy_code, self.config)

        mock_get.assert_called_once()
        self.assertIn("mermaid.ink/img/", mock_get.call_args[0][0])
        self.assertEqual(path, cached_file)
        with open(cached_file, "rb") as f:
            self.assertEqual(f.read(), b"mermaid png data")

    @patch("markdown2docx.requests.get")
    @patch("time.sleep", return_value=None)
    def test_fetch_mermaid_diagram_api_failure(self, mock_sleep, mock_get):
        mock_response = MagicMock()
        mock_response.status_code = 500
        mock_get.return_value = mock_response

        dummy_code = "graph TD; A-->B;"
        path = markdown2docx.fetch_mermaid_diagram(dummy_code, self.config)

        self.assertIsNone(path)

    # --- 8. Tests for layout building functions ---
    def test_add_note_box_layout(self):
        doc = Document()
        text = "This is a **note** box content."
        markdown2docx.add_note_box(doc, text, self.config)
        
        self.assertEqual(len(doc.tables), 1)
        table = doc.tables[0]
        self.assertEqual(len(table.rows), 1)
        self.assertEqual(len(table.columns), 1)
        
        cell = table.cell(0, 0)
        self.assertIn("This is a note box content.", cell.text)
        
        tcPr = cell._tc.get_or_add_tcPr()
        shd_elements = [child for child in tcPr if child.tag.endswith('shd')]
        self.assertTrue(len(shd_elements) > 0)
        fill_val = shd_elements[0].get(qn('w:fill'))
        self.assertEqual(fill_val, "FFF3CD")

    def test_add_code_block_standard_layout(self):
        doc = Document()
        code_text = "def hello():\n    return 42"
        markdown2docx.add_code_block(doc, code_text, lang="python", config=self.config)
        
        self.assertEqual(len(doc.tables), 1)
        table = doc.tables[0]
        cell = table.cell(0, 0)
        self.assertIn("def hello():", cell.text)
        
        tcPr = cell._tc.get_or_add_tcPr()
        shd_elements = [child for child in tcPr if child.tag.endswith('shd')]
        self.assertTrue(len(shd_elements) > 0)
        fill_val = shd_elements[0].get(qn('w:fill'))
        self.assertEqual(fill_val, "F8F9FA")

    @unittest.skipIf(not markdown2docx.PYGMENTS_AVAILABLE, "Pygments library not available")
    def test_add_code_block_highlighted_layout(self):
        self.config.highlight_code = True
        doc = Document()
        code_text = "def hello():\n    return 42"
        markdown2docx.add_code_block(doc, code_text, lang="python", config=self.config)
        
        table = doc.tables[0]
        cell = table.cell(0, 0)
        
        tcPr = cell._tc.get_or_add_tcPr()
        shd_elements = [child for child in tcPr if child.tag.endswith('shd')]
        self.assertTrue(len(shd_elements) > 0)
        fill_val = shd_elements[0].get(qn('w:fill'))
        self.assertEqual(fill_val, "272822")
        
        run_colors = [run.font.color.rgb for run in cell.paragraphs[0].runs if run.font.color and run.font.color.rgb]
        self.assertTrue(len(run_colors) > 0)

    def test_add_table_to_doc_layout(self):
        doc = Document()
        table_lines = [
            "| Col A | Col B |",
            "| Row 1 A | Row 1 B |",
            "| Row 2 A | Row 2 B |"
        ]
        markdown2docx.add_table_to_doc(doc, table_lines, self.config)
        
        self.assertEqual(len(doc.tables), 1)
        table = doc.tables[0]
        self.assertEqual(len(table.rows), 3)
        self.assertEqual(len(table.columns), 2)
        
        cell_header = table.cell(0, 0)
        shd_h = [child for child in cell_header._tc.get_or_add_tcPr() if child.tag.endswith('shd')][0]
        self.assertEqual(shd_h.get(qn('w:fill')), "1F497D")
        
        cell_r1 = table.cell(1, 0)
        shd_r1 = [child for child in cell_r1._tc.get_or_add_tcPr() if child.tag.endswith('shd')][0]
        self.assertEqual(shd_r1.get(qn('w:fill')), "EEF4FB")

        cell_r2 = table.cell(2, 0)
        shd_r2 = [child for child in cell_r2._tc.get_or_add_tcPr() if child.tag.endswith('shd')][0]
        self.assertEqual(shd_r2.get(qn('w:fill')), "FFFFFF")

    # --- 9. Image scaling math unit tests ---
    def test_insert_scaled_image_narrow(self):
        # Create a narrow image (e.g. 192px wide = 2.0 inches at 96 DPI)
        img_path = os.path.join(self.test_dir, "narrow.png")
        img = Image.new("RGB", (192, 96), color="red")
        img.save(img_path)
        img.close()
        
        doc = Document()
        success = markdown2docx.insert_scaled_image(
            doc, img_path, "Narrow Image Caption", self.config, max_width_in=9.5, dpi=96.0
        )
        self.assertTrue(success)
        
        # Verify paragraph count
        self.assertEqual(len(doc.paragraphs), 2)  # 1 for image, 1 for caption
        
        # Check image scaling
        p_img = doc.paragraphs[0]
        self.assertEqual(len(p_img.runs), 1)
        # Verify shape width is unmodified (2 inches in EMUs: 1 inch = 914400 EMUs)
        # 2 inches = 1,828,800 EMUs
        shape = p_img.runs[0].part.inline_shapes[0]
        self.assertEqual(shape.width, int(2.0 * 914400))
        
        # Check caption text, font, italicization, and color
        p_cap = doc.paragraphs[1]
        self.assertEqual(p_cap.text, "Narrow Image Caption")
        self.assertEqual(p_cap.runs[0].font.name, "Calibri")
        self.assertEqual(p_cap.runs[0].font.size, Pt(8.5))
        self.assertTrue(p_cap.runs[0].font.italic)
        self.assertEqual(p_cap.runs[0].font.color.rgb, RGBColor(0x88, 0x88, 0x88))

    def test_insert_scaled_image_wide(self):
        # Create a wide image (e.g. 1152px wide = 12.0 inches at 96 DPI)
        # This exceeds max_width_in (9.5 inches)
        img_path = os.path.join(self.test_dir, "wide.png")
        # 12 inches wide x 6 inches tall (aspect ratio 2:1)
        img = Image.new("RGB", (1152, 576), color="blue")
        img.save(img_path)
        img.close()
        
        doc = Document()
        success = markdown2docx.insert_scaled_image(
            doc, img_path, "Wide Image Caption", self.config, max_width_in=9.5, dpi=96.0
        )
        self.assertTrue(success)
        
        p_img = doc.paragraphs[0]
        shape = p_img.runs[0].part.inline_shapes[0]
        # Width must be exactly capped at 9.5 inches (8,686,800 EMUs)
        self.assertEqual(shape.width, int(9.5 * 914400))
        # Height must be scaled by ratio (9.5 / 12.0) -> 6.0 * (9.5 / 12.0) = 4.75 inches
        # 4.75 inches = 4,343,400 EMUs
        self.assertEqual(shape.height, int(4.75 * 914400))

    # --- 10. End-to-End Integration Test for build_docx ---
    @patch("markdown2docx.requests.get")
    @patch("docx.document.Document.save")
    def test_build_docx_integration(self, mock_save, mock_get):
        mock_response = MagicMock()
        mock_response.status_code = 200
        mock_response.content = b'\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\rIDATx\x9cc`\x00\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82'
        mock_get.return_value = mock_response

        mock_md_content = """# Title of Document
### Subtitle of Document
**Author:** Unit Test
**Date:** May 31, 2026

---

## Section 1: Intro
Normal body text with **bold** and `inline code`.

- Bullet item 1
  - Indented item 1

1. Numbered item 1

> Note callout text here

| Header A | Header B |
|---|---|
| Value A1 | Value B1 |

```python
def test_func():
    return True
```

```mermaid
graph TD;
    Start --> Stop;
```

Here is an ASCII drawing:
```
+-------+
| Block |
+-------+
```
"""
        test_md_file = os.path.join(self.test_dir, "test_spec.md")
        with open(test_md_file, "w", encoding="utf-8") as f:
            f.write(mock_md_content)

        self.config.md_path = test_md_file
        self.config.highlight_code = True
        self.config.render_ascii = True

        markdown2docx.build_docx(self.config)

        mock_save.assert_called_once()
        saved_path = mock_save.call_args[0][0]
        self.assertTrue(saved_path.endswith("_Highlighted_Ascii.docx"))
        
        cache_files = os.listdir(self.test_dir)
        ascii_pngs = [f for f in cache_files if f.startswith("ascii_")]
        self.assertTrue(len(ascii_pngs) > 0)

if __name__ == "__main__":
    unittest.main()
