import os
import re
import base64
import hashlib
import requests
import dataclasses
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image, ImageDraw, ImageFont

try:
    from pygments import lex
    from pygments.lexers import get_lexer_by_name
    from pygments.token import Token
    PYGMENTS_AVAILABLE = True
except ImportError:
    PYGMENTS_AVAILABLE = False

@dataclasses.dataclass
class Config:
    md_path: str
    cache_dir: str
    sans_font: str = "Calibri"
    mono_font: str = "Consolas"
    highlight_code: bool = False
    render_ascii: bool = False

# Helper function to set cell background shading
def set_cell_background(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    # Remove existing shading if any
    for child in list(tcPr):
        if child.tag.endswith('shd'):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

# Helper function to set table-level margins (cell margins / padding)
def set_table_margins(table, top=100, bottom=100, left=150, right=150):
    tblPr = table._tbl.tblPr
    # Remove existing cell margins if any
    for child in list(tblPr):
        if child.tag.endswith('tblCellMar'):
            tblPr.remove(child)
    tblCellMar = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tblCellMar>'
    )
    tblPr.append(tblCellMar)

# Helper function to set table borders
def set_table_borders(table, color_hex="D3D3D3", sz="4"):
    tblPr = table._tbl.tblPr
    # Remove existing borders if any
    for child in list(tblPr):
        if child.tag.endswith('tblBorders'):
            tblPr.remove(child)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
    '</w:tblBorders>'
    )
    tblPr.append(borders)

# Helper function to add a bottom border rule to a paragraph
def add_p_bottom_border(paragraph, color_hex="1F497D", size="12"):
    pPr = paragraph._element.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        pBdr = OxmlElement('w:pBdr')
        pPr.append(pBdr)
    
    # Remove existing bottom border if any
    for child in list(pBdr):
        if child.tag.endswith('bottom'):
            pBdr.remove(child)
            
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), size)  # 12 = 1.5 pt
    bottom.set(qn('w:space'), '6')
    bottom.set(qn('w:color'), color_hex)
    pBdr.append(bottom)

# Fetch Mermaid Diagram and return cached image path
def fetch_mermaid_diagram(graph_code, config):
    import time
    code_hash = hashlib.md5(graph_code.encode('utf-8')).hexdigest()
    image_path = os.path.join(config.cache_dir, f"{code_hash}.png")
    
    if os.path.exists(image_path):
        print(f"Loaded diagram from cache: {code_hash}.png")
        return image_path
        
    print(f"Fetching diagram {code_hash} from API...")
    
    # Encode mermaid code as URL-safe Base64 for the mermaid.ink endpoint
    graph_bytes = graph_code.encode("utf-8")
    base64_string = base64.urlsafe_b64encode(graph_bytes).decode("ascii")
    url = f"https://mermaid.ink/img/{base64_string}"
    
    max_retries = 3
    for attempt in range(max_retries):
        try:
            response = requests.get(url, timeout=25)
            if response.status_code == 200:
                with open(image_path, "wb") as f:
                    f.write(response.content)
                print(f"Saved diagram to cache: {code_hash}.png")
                return image_path
            elif response.status_code in [502, 503, 504]:
                print(f"Server error ({response.status_code}) fetching diagram {code_hash}. Retrying in {attempt+2}s... (Attempt {attempt+1}/{max_retries})")
                time.sleep(attempt + 2)
                continue
            else:
                print(f"API Error ({response.status_code}) for diagram {code_hash}: {response.text[:200]}")
                return None
        except Exception as e:
            print(f"Exception during fetching diagram {code_hash}: {str(e)}. Retrying in {attempt+2}s... (Attempt {attempt+1}/{max_retries})")
            time.sleep(attempt + 2)
            
    print(f"Failed to fetch diagram {code_hash} after {max_retries} attempts.")
    return None

# Parse inline markdown styling (bold, italic, inline code)
def add_formatted_text(paragraph, text, config, default_font_size=10, default_color=None):
    # Regex to tokenize bold (**text**), italic (*text*), inline code (`text`), and normal text
    pattern = re.compile(r'(\*\*.*?\*\*|\*.*?\*|`.*?`|[^\*`]+)')
    tokens = pattern.findall(text)
    
    for token in tokens:
        if token.startswith('**') and token.endswith('**'):
            clean_text = token[2:-2]
            run = paragraph.add_run(clean_text)
            run.bold = True
        elif token.startswith('*') and token.endswith('*'):
            clean_text = token[1:-1]
            run = paragraph.add_run(clean_text)
            run.italic = True
        elif token.startswith('`') and token.endswith('`'):
            clean_text = token[1:-1]
            run = paragraph.add_run(clean_text)
            run.font.name = config.mono_font
            run.font.size = Pt(default_font_size - 1)
            run.font.color.rgb = RGBColor(0x9E, 0x2A, 0x2B) # brick red color for inline code
            continue
        else:
            run = paragraph.add_run(token)
            
        run.font.name = config.sans_font
        run.font.size = Pt(default_font_size)
        if default_color:
            run.font.color.rgb = default_color

# Helper to split Markdown table rows properly (handling escaped pipes \|)
def split_table_row(line):
    parts = []
    current = []
    escaped = False
    for char in line:
        if char == '\\':
            escaped = True
            current.append(char)
        elif char == '|' and not escaped:
            parts.append("".join(current))
            current = []
        else:
            escaped = False
            current.append(char)
    parts.append("".join(current))
    
    if parts and parts[0] == "":
        parts = parts[1:]
    if parts and parts[-1] == "":
        parts = parts[:-1]
        
    return [p.strip().replace(r'\|', '|') for p in parts]

# Parse Markdown lines into block-level elements
def parse_markdown_blocks(lines):
    blocks = []
    current_block_type = None
    current_block_lines = []
    
    in_code_block = False
    code_block_lang = ""
    
    def make_block(b_type, raw_lines):
        if b_type == "blockquote":
            text_lines = []
            for l in raw_lines:
                l_str = l.strip()
                if l_str.startswith(">"):
                    text_lines.append(l_str[1:].strip())
                else:
                    text_lines.append(l_str)
            return {"type": "blockquote", "text": " ".join(text_lines)}
        elif b_type == "table":
            return {"type": "table", "lines": [l.strip() for l in raw_lines]}
        elif b_type == "paragraph":
            return {"type": "paragraph", "text": " ".join([l.strip() for l in raw_lines])}
        else:
            return {"type": b_type or "paragraph", "text": "\n".join(raw_lines)}

    for line in lines:
        stripped = line.strip()
        
        # 1. Handle Code Blocks
        if line.startswith("```"):
            if in_code_block:
                blocks.append({
                    "type": "code",
                    "lang": code_block_lang,
                    "text": "\n".join(current_block_lines)
                })
                current_block_lines = []
                in_code_block = False
            else:
                if current_block_lines:
                    blocks.append(make_block(current_block_type, current_block_lines))
                    current_block_lines = []
                    current_block_type = None
                in_code_block = True
                code_block_lang = stripped[3:].strip().lower()
            continue
            
        if in_code_block:
            current_block_lines.append(line)
            continue
            
        # 2. Blockquotes (Note boxes)
        if stripped.startswith(">"):
            if current_block_type != "blockquote" and current_block_lines:
                blocks.append(make_block(current_block_type, current_block_lines))
                current_block_lines = []
            current_block_type = "blockquote"
            current_block_lines.append(line)
            continue
            
        # 3. Headings
        if stripped.startswith("#"):
            if current_block_lines:
                blocks.append(make_block(current_block_type, current_block_lines))
                current_block_lines = []
            
            level = 0
            for char in stripped:
                if char == '#':
                    level += 1
                else:
                    break
            heading_text = stripped[level:].strip()
            blocks.append({
                "type": "heading",
                "level": level,
                "text": heading_text
            })
            current_block_type = None
            continue
            
        # 4. Empty Lines
        if not stripped:
            if current_block_lines:
                blocks.append(make_block(current_block_type, current_block_lines))
                current_block_lines = []
                current_block_type = None
            continue
            
        # 5. Tables
        if stripped.startswith("|"):
            if re.match(r'^\|[\s\-\|:]+\|$', stripped):
                # Skip the Markdown separator line (|---|---|)
                continue
            if current_block_type != "table" and current_block_lines:
                blocks.append(make_block(current_block_type, current_block_lines))
                current_block_lines = []
            current_block_type = "table"
            current_block_lines.append(line)
            continue
            
        # 6. Lists
        is_bullet = stripped.startswith(("- ", "* ", "+ "))
        is_numbered = re.match(r'^\d+\.\s+', stripped) is not None
        
        if is_bullet or is_numbered:
            if current_block_lines:
                blocks.append(make_block(current_block_type, current_block_lines))
                current_block_lines = []
            
            leading_spaces = len(line) - len(line.lstrip())
            list_text = stripped[2:] if is_bullet else stripped[stripped.find('.')+1:].strip()
            
            blocks.append({
                "type": "list_item",
                "list_type": "bullet" if is_bullet else "numbered",
                "indent": leading_spaces // 2,
                "text": list_text
            })
            current_block_type = None
            continue
            
        # 7. Normal paragraphs
        if current_block_type != "paragraph" and current_block_lines:
            blocks.append(make_block(current_block_type, current_block_lines))
            current_block_lines = []
        current_block_type = "paragraph"
        current_block_lines.append(line)
        
    if current_block_lines:
        blocks.append(make_block(current_block_type, current_block_lines))
        
    return blocks

# Formatting function for single-cell Note Boxes (Callouts)
def add_note_box(doc, text, config):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = 1  # Center alignment
    
    cell = table.cell(0, 0)
    cell.width = Inches(9.5)  # Align with A3 margins (9.69" printable)
    
    # Yellow background shading (#FFF3CD)
    set_cell_background(cell, "FFF3CD")
    
    # 3pt Amber Left Border (#FFC107), clear top/bottom/right
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/>'
        f'  <w:bottom w:val="none"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="FFC107"/>'
        f'  <w:right w:val="none"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    
    # Pad cell interior
    set_table_margins(table, top=140, bottom=140, left=200, right=200)
    
    p = cell.paragraphs[0]
    p.style = 'Normal'
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    
    # Add note content
    add_formatted_text(p, text, config, default_font_size=10)

# Heuristic detection for ASCII/Unicode art diagrams
ASCII_BOX_PATTERN = re.compile(r'\+[-=]+\+') 

def is_ascii_diagram(text):
    # 1. Check for complete box structures or register layout frames (top-left & right corners)
    has_corners = (
        ("┌" in text or "╔" in text) and 
        ("┐" in text or "┘" in text or "╗" in text or "╝" in text)
    )
    if has_corners:
        return True
        
    # 2. Check for traditional ASCII box borders (e.g., +------+ or +======+)
    lines = text.splitlines()
    if any(ASCII_BOX_PATTERN.search(line) for line in lines):
        return True
        
    # 3. Check for high density of grid/drawing symbols, but exclude file trees.
    total_chars = sum(len(line) for line in lines)
    if total_chars == 0:
        return False
        
    spaces = sum(line.count(' ') for line in lines)
    
    # Symbols commonly used in diagrams
    drawing_symbols = sum(
        line.count('|') + line.count('-') + line.count('+') + line.count('=') +
        line.count('│') + line.count('┌') + line.count('┐') +
        line.count('└') + line.count('┘') + line.count('├') + line.count('┤') +
        line.count('┬') + line.count('┴') + line.count('┼')
        for line in lines
    )
    
    whitespace_ratio = spaces / total_chars
    symbol_ratio = drawing_symbols / total_chars
    
    if whitespace_ratio > 0.45 and symbol_ratio > 0.15:
        has_verticals_or_corners = any(
            char in text for char in ["│", "|", "┌", "┐", "┘", "┼", "┤", "┬", "┴", "+"]
        )
        if has_verticals_or_corners:
            return True
            
    return False

def render_ascii_to_image(text, output_path):
    lines = text.splitlines()
    if not lines:
        return False
        
    # Standardize tab width
    lines = [line.replace('\t', '    ') for line in lines]
    max_cols = max(len(line) for line in lines)
    num_rows = len(lines)
    
    # Load monospace font
    font_size = 14
    font = None
    for font_name in ["Menlo", "Courier New", "Monaco", "Courier", "DejaVu Sans Mono"]:
        try:
            font = ImageFont.truetype(font_name, font_size)
            break
        except IOError:
            continue
            
    if font is None:
        font = ImageFont.load_default()
        
    # Measure character size
    try:
        bbox = font.getbbox("A")
        char_width = font.getlength("A")
        char_height = bbox[3] - bbox[1]
        line_height = int(char_height * 1.35)
    except AttributeError:
        char_width, char_height = font.getsize("A")
        line_height = int(char_height * 1.35)
        
    padding = 20
    img_width = int(max_cols * char_width) + (2 * padding)
    img_height = int(num_rows * line_height) + (2 * padding)
    
    # Create image with light grey background (#F8F9FA)
    img = Image.new("RGB", (img_width, img_height), color="#F8F9FA")
    draw = ImageDraw.Draw(img)
    
    # Draw text line-by-line
    for r_idx, line in enumerate(lines):
        y_pos = padding + (r_idx * line_height)
        draw.text((padding, y_pos), line, font=font, fill="#333333")
        
    img.save(output_path, "PNG")
    return True

# Monokai syntax highlighting colors for Pygments tokens
if PYGMENTS_AVAILABLE:
    MONOKAI_COLORS = {
        Token.Comment: RGBColor(0x75, 0x71, 0x5E),
        Token.Comment.Multiline: RGBColor(0x75, 0x71, 0x5E),
        Token.Comment.Single: RGBColor(0x75, 0x71, 0x5E),
        Token.Comment.Special: RGBColor(0x75, 0x71, 0x5E),
        
        Token.Keyword: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Constant: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Declaration: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Namespace: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Pseudo: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Reserved: RGBColor(0xF9, 0x26, 0x72),
        Token.Keyword.Type: RGBColor(0x66, 0xD9, 0xEF),
        
        Token.Operator: RGBColor(0xF9, 0x26, 0x72),
        
        Token.Punctuation: RGBColor(0xF8, 0xF8, 0xF2),
        
        Token.Name: RGBColor(0xF8, 0xF8, 0xF2),
        Token.Name.Builtin: RGBColor(0x66, 0xD9, 0xEF),
        Token.Name.Builtin.Pseudo: RGBColor(0x66, 0xD9, 0xEF),
        Token.Name.Type: RGBColor(0x66, 0xD9, 0xEF),
        Token.Name.Class: RGBColor(0xA6, 0xE2, 0x2E),
        Token.Name.Function: RGBColor(0xA6, 0xE2, 0x2E),
        Token.Name.Namespace: RGBColor(0xF8, 0xF8, 0xF2),
        Token.Name.Exception: RGBColor(0xA6, 0xE2, 0x2E),
        Token.Name.Variable: RGBColor(0xF8, 0xF8, 0xF2),
        Token.Name.Constant: RGBColor(0xAE, 0x81, 0xFF),
        Token.Name.Label: RGBColor(0xF9, 0x26, 0x72),
        Token.Name.Attribute: RGBColor(0xA6, 0xE2, 0x2E),
        Token.Name.Tag: RGBColor(0xF9, 0x26, 0x72),
        
        Token.Literal.String: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Affix: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Char: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Doc: RGBColor(0x75, 0x71, 0x5E),
        Token.Literal.String.Double: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Escape: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.String.Heredoc: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Interpol: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Other: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Regex: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Single: RGBColor(0xE6, 0xDB, 0x74),
        Token.Literal.String.Symbol: RGBColor(0xAE, 0x81, 0xFF),
        
        Token.Literal.Number: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Bin: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Float: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Hex: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Integer: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Integer.Long: RGBColor(0xAE, 0x81, 0xFF),
        Token.Literal.Number.Oct: RGBColor(0xAE, 0x81, 0xFF),
        
        Token.Text: RGBColor(0xF8, 0xF8, 0xF2),
        Token.Text.Whitespace: RGBColor(0xF8, 0xF8, 0xF2),
    }

def get_monokai_color(token_type):
    if not PYGMENTS_AVAILABLE:
        return RGBColor(0xF8, 0xF8, 0xF2)
    t = token_type
    while t is not None:
        if t in MONOKAI_COLORS:
            return MONOKAI_COLORS[t]
        t = t.parent
    return RGBColor(0xF8, 0xF8, 0xF2)

def add_token_run(paragraph, text, token_type, config):
    run = paragraph.add_run(text)
    run.font.name = config.mono_font
    run.font.size = Pt(8.5)
    run.font.color.rgb = get_monokai_color(token_type)
    
    if PYGMENTS_AVAILABLE:
        t = token_type
        is_comment = False
        while t is not None:
            if t == Token.Comment or t == Token.Literal.String.Doc:
                is_comment = True
                break
            t = t.parent
        if is_comment:
            run.italic = True

# Formatting function for single-cell Code Blocks
def add_code_block(doc, code_text, lang=None, config=None):
    use_monokai = False
    lexer = None
    
    if config and config.highlight_code and lang and PYGMENTS_AVAILABLE:
        try:
            lexer = get_lexer_by_name(lang)
            use_monokai = True
        except Exception:
            pass
            
    table = doc.add_table(rows=1, cols=1)
    table.alignment = 1
    
    cell = table.cell(0, 0)
    cell.width = Inches(9.5)
    
    if use_monokai:
        # Dark Monokai background shading (#272822)
        set_cell_background(cell, "272822")
        
        # Dark border (#3E3D32)
        tcPr = cell._tc.get_or_add_tcPr()
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="3E3D32"/>'
            f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="3E3D32"/>'
            f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="3E3D32"/>'
            f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="3E3D32"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(borders)
    else:
        # Light grey background shading (#F8F9FA)
        set_cell_background(cell, "F8F9FA")
        
        # Light border (#E9ECEF)
        tcPr = cell._tc.get_or_add_tcPr()
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="E9ECEF"/>'
            f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="E9ECEF"/>'
            f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="E9ECEF"/>'
            f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="E9ECEF"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(borders)
        
    set_table_margins(table, top=100, bottom=100, left=150, right=150)
    
    p = cell.paragraphs[0]
    p.style = 'Normal'
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    
    cleaned_code = code_text.replace('\t', '    ')
    
    if use_monokai:
        tokens = list(lex(cleaned_code, lexer))
        for token_type, value in tokens:
            add_token_run(p, value, token_type, config)
    else:
        run = p.add_run(cleaned_code)
        run.font.name = config.mono_font if config else "Consolas"
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

# Formatting function for Tables
def add_table_to_doc(doc, table_lines, config):
    parsed_rows = []
    for line in table_lines:
        row_cells = split_table_row(line)
        parsed_rows.append(row_cells)
        
    if not parsed_rows:
        return
        
    num_cols = len(parsed_rows[0])
    num_rows = len(parsed_rows)
    
    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.alignment = 1
    table.autofit = True
    
    # Styled borders and padding
    set_table_borders(table, color_hex="D3D3D3", sz="4")
    set_table_margins(table, top=100, bottom=100, left=150, right=150)
    
    for r_idx, r_cells in enumerate(parsed_rows):
        row = table.rows[r_idx]
        
        while len(r_cells) < num_cols:
            r_cells.append("")
            
        is_header = (r_idx == 0)
        # Alternate backgrounds: Header #1F497D, Rows alternate between #EEF4FB and #FFFFFF
        bg_color = "1F497D" if is_header else ("EEF4FB" if r_idx % 2 == 1 else "FFFFFF")
        
        for c_idx in range(num_cols):
            cell = row.cells[c_idx]
            cell_text = r_cells[c_idx]
            
            set_cell_background(cell, bg_color)
            
            p = cell.paragraphs[0]
            p.style = 'Normal'
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            
            if is_header:
                add_formatted_text(p, cell_text, config, default_font_size=9, default_color=RGBColor(255, 255, 255))
            else:
                add_formatted_text(p, cell_text, config, default_font_size=9, default_color=RGBColor(0, 0, 0))

# Shared Helper to scale and insert image with proper caption
def insert_scaled_image(doc, img_path, caption_text, config, max_width_in=9.5, dpi=96.0):
    try:
        with Image.open(img_path) as img:
            w_px, h_px = img.size
        
        width_in = w_px / dpi
        height_in = h_px / dpi
        
        if width_in > max_width_in:
            ratio = max_width_in / width_in
            width_in = max_width_in
            height_in *= ratio
            
        p_img = doc.add_paragraph()
        p_img.alignment = 1 # Center
        p_img.paragraph_format.space_before = Pt(12)
        p_img.paragraph_format.space_after = Pt(4)
        p_img.add_run().add_picture(img_path, width=Inches(width_in))
        
        p_cap = doc.add_paragraph()
        p_cap.alignment = 1 # Center
        p_cap.paragraph_format.space_after = Pt(12)
        run_cap = p_cap.add_run(caption_text)
        run_cap.font.name = config.sans_font
        run_cap.font.size = Pt(8.5)
        run_cap.font.italic = True
        run_cap.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        return True
    except Exception as e:
        print(f"Error scaled inserting image: {str(e)}")
        return False

# Parse cover page metadata
def parse_metadata(lines):
    title = "Microarchitecture Specification"
    subtitle = "Integrated Technical Reference Manual"
    meta_info = []
    
    if lines and lines[0].startswith("# "):
        title = lines[0][2:].strip()
    if len(lines) > 1 and lines[1].startswith("### "):
        subtitle = lines[1][4:].strip()
        
    for l in lines[2:8]:
        l_strip = l.strip()
        if l_strip:
            clean_l = l_strip.replace("**", "").replace("`", "")
            meta_info.append(clean_l)
            
    body_start_idx = 8
    for idx, l in enumerate(lines[:15]):
        if l.strip() == "---":
            body_start_idx = idx + 1
            break
            
    return title, subtitle, meta_info, body_start_idx

# Render Cover Page Layout
def render_cover_page(doc, title, subtitle, meta_info, config):
    print("Generating cover page...")
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = Pt(140)
    title_p.paragraph_format.space_after = Pt(12)
    run_title = title_p.add_run(title)
    run_title.font.name = config.sans_font
    run_title.font.size = Pt(36)
    run_title.font.bold = True
    run_title.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    
    sub_p = doc.add_paragraph()
    sub_p.paragraph_format.space_after = Pt(40)
    run_sub = sub_p.add_run(subtitle)
    run_sub.font.name = config.sans_font
    run_sub.font.size = Pt(16)
    run_sub.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    
    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_after = Pt(250)
    meta_text = "\n".join(meta_info)
    run_meta = meta_p.add_run(meta_text)
    run_meta.font.name = config.sans_font
    run_meta.font.size = Pt(11)
    run_meta.font.italic = True
    run_meta.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    
    ver_p = doc.add_paragraph()
    run_ver = ver_p.add_run("Technical Specification Document  |  Date: May 23, 2026")
    run_ver.font.name = config.sans_font
    run_ver.font.size = Pt(12)
    run_ver.font.bold = True
    run_ver.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    
    doc.add_page_break()

# Render a single Markdown Block type to Document
def render_block(doc, block, config):
    b_type = block['type']
    
    if b_type == 'heading':
        level = block['level']
        text = block['text']
        
        p = doc.add_paragraph()
        p.paragraph_format.keep_with_next = True
        
        if level <= 2:
            p.style = doc.styles['Heading 1']
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(6)
            run = p.add_run(text)
            run.font.name = config.sans_font
            run.font.size = Pt(18)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
            add_p_bottom_border(p, "1F497D", "12")
        elif level == 3:
            p.style = doc.styles['Heading 2']
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(text)
            run.font.name = config.sans_font
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        elif level == 4:
            p.style = doc.styles['Heading 3']
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(text)
            run.font.name = config.sans_font
            run.font.size = Pt(12)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
        else:
            p.style = doc.styles['Heading 4']
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(text)
            run.font.name = config.sans_font
            run.font.size = Pt(11)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
            
    elif b_type == 'paragraph':
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        add_formatted_text(p, block['text'], config, default_font_size=10)
        
    elif b_type == 'list_item':
        list_type = block['list_type']
        indent_level = block['indent']
        text = block['text']
        
        style_name = 'List Bullet' if list_type == 'bullet' else 'List Number'
        
        if indent_level > 0:
            suffix = f' {indent_level + 1}'
            test_style = style_name + suffix
            try:
                doc.styles[test_style]
                style_name = test_style
            except KeyError:
                pass
                
        p = doc.add_paragraph(style=style_name)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        
        if indent_level > 0:
            p.paragraph_format.left_indent = Inches(0.25 * indent_level)
            
        add_formatted_text(p, text, config, default_font_size=10)
        
    elif b_type == 'blockquote':
        add_note_box(doc, block['text'], config)
        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        
    elif b_type == 'code':
        lang = block['lang']
        code_text = block['text']
        
        if lang == 'mermaid':
            code_hash = hashlib.md5(code_text.encode('utf-8')).hexdigest()
            img_path = fetch_mermaid_diagram(code_text, config)
            if img_path:
                success = insert_scaled_image(doc, img_path, f"[Mermaid Diagram — {code_hash[:8]}]", config)
                if not success:
                    add_note_box(doc, f"**Warning:** Failed to render Mermaid diagram image. Source:\n{code_text}", config)
            else:
                add_note_box(doc, f"**Warning:** Failed to fetch Mermaid diagram. Source:\n{code_text}", config)
        elif not lang and config.render_ascii and is_ascii_diagram(code_text):
            code_hash = hashlib.md5(code_text.encode('utf-8')).hexdigest()
            img_path = os.path.join(config.cache_dir, f"ascii_{code_hash}.png")
            
            if not os.path.exists(img_path):
                print(f"Rendering ASCII diagram {code_hash[:8]} to image...")
                render_ascii_to_image(code_text, img_path)
                
            if os.path.exists(img_path):
                success = insert_scaled_image(doc, img_path, f"[Text Diagram — {code_hash[:8]}]", config)
                if not success:
                    add_code_block(doc, code_text, lang, config)
                    doc.add_paragraph().paragraph_format.space_after = Pt(4)
            else:
                add_code_block(doc, code_text, lang, config)
                doc.add_paragraph().paragraph_format.space_after = Pt(4)
        else:
            add_code_block(doc, code_text, lang, config)
            doc.add_paragraph().paragraph_format.space_after = Pt(4)
            
    elif b_type == 'table':
        add_table_to_doc(doc, block['lines'], config)
        doc.add_paragraph().paragraph_format.space_after = Pt(4)

# Main build function
def build_docx(config):
    print(f"Reading markdown spec: {config.md_path}")
    with open(config.md_path, "r", encoding="utf-8") as f:
        md_content = f.read()
        
    lines = md_content.splitlines()
    
    title, subtitle, meta_info, body_start_idx = parse_metadata(lines)
    
    body_lines = lines[body_start_idx:]
    parsed_blocks = parse_markdown_blocks(body_lines)
    print(f"Parsed {len(parsed_blocks)} block-level elements from body.")
    
    # Initialize DOCX
    doc = Document()
    
    # Global paragraph styles (Normal)
    style = doc.styles['Normal']
    font = style.font
    font.name = config.sans_font
    font.size = Pt(10)
    font.color.rgb = RGBColor(0, 0, 0)
    
    # Setup Section Size (A3 portrait: 11.69" x 16.54", 1" margins)
    section = doc.sections[0]
    section.page_width = Inches(11.69)
    section.page_height = Inches(16.54)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    
    # Render Cover Page
    render_cover_page(doc, title, subtitle, meta_info, config)
    
    # Process Main Body Blocks
    print("Writing spec body contents to document...")
    for block in parsed_blocks:
        render_block(doc, block, config)
        
    # Determine output path based on config options
    sans_part = "" if config.sans_font == "Calibri" else f"_{config.sans_font.replace(' ', '')}"
    mono_part = "" if config.mono_font == "Consolas" else f"_{config.mono_font.replace(' ', '')}"
    highlight_part = "_Highlighted" if config.highlight_code else ""
    ascii_part = "_Ascii" if config.render_ascii else ""
    
    md_dir = os.path.dirname(config.md_path)
    md_base = os.path.splitext(os.path.basename(config.md_path))[0]
    out_docx_path = os.path.join(md_dir, f"{md_base}{sans_part}{mono_part}{highlight_part}{ascii_part}.docx")
    
    print(f"Saving compiled Word Document to: {out_docx_path}")
    doc.save(out_docx_path)
    print("DOCX generation complete!")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Convert processor microarchitecture specification markdown to Word docx.")
    parser.add_argument("markdown_file", nargs="?", default="specification.md", help="Path to the input markdown file.")
    parser.add_argument("--font", default="Calibri", help="Font family to replace Calibri with (e.g. 'Arial').")
    parser.add_argument("--mono-font", default="Consolas", help="Monospaced font family for code blocks (e.g. 'Roboto Mono').")
    parser.add_argument("--highlight", action="store_true", help="Enable syntax highlighting for code blocks using Pygments.")
    parser.add_argument("--render-ascii", action="store_true", help="Enable Pillow-based PNG rendering for ASCII diagrams.")
    parser.add_argument("--cache-dir", default=".mermaid_cache", help="Directory to store fetched or rendered diagrams.")
    args = parser.parse_args()
    
    config = Config(
        md_path=args.markdown_file,
        cache_dir=args.cache_dir,
        sans_font=args.font,
        mono_font=args.mono_font,
        highlight_code=args.highlight,
        render_ascii=args.render_ascii
    )
    
    os.makedirs(config.cache_dir, exist_ok=True)
    build_docx(config)
