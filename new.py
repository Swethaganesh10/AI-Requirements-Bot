

from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
import math
from openpyxl.utils import get_column_letter
import argparse
import sys
import shutil
import tempfile
import re
from docx.oxml.ns import qn
from typing import Optional, Dict, List, Any, Tuple
from PIL import Image as PILImage, ImageDraw, ImageFont
import io
try:
    RESAMPLE = PILImage.Resampling.LANCZOS  # Pillow ≥ 10
except AttributeError:
    RESAMPLE = PILImage.LANCZOS 
from PIL import ImageChops
from pathlib import Path
from openpyxl.styles import Alignment, PatternFill
import hashlib
import time
import pythoncom 
import re  

# IMPORTS FOR HYPERLINK SUPPORT
from openpyxl.worksheet.hyperlink import Hyperlink
import zipfile
import xml.etree.ElementTree as ET
import win32com.client as win32
from openpyxl.comments import Comment
from openpyxl.styles import Font

# XML Namespaces for Word document parsing
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "v": "urn:schemas-microsoft-com:vml",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "o": "urn:schemas-microsoft-com:office:office",
}


def vprint(verbose, *a, **kw):
    """Print only if verbose mode is enabled"""
    if verbose:
        print(*a, **kw)


class HyperlinkInfo:
    def __init__(self, text="", url="", tooltip="", location="", rel_id="", object_type=""):
        self.text = text
        self.url = url
        self.tooltip = tooltip
        self.location = location
        self.rel_id = rel_id
        self.object_type = object_type


def _lazy_imports():
    """Lazy import of heavy dependencies"""
    import yaml
    from docx import Document
    from openpyxl import load_workbook
    return yaml, Document, load_workbook


def _normalize(s: str) -> str:
    """Normalize string for comparison"""
    return (s or "").strip().lower()


def _collapse_blank_lines(s: Optional[str]) -> str:
    """Clean up text by removing excessive blank lines"""
    if not s:
        return ""
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub("\u00a0", " ", s)  # non-breaking spaces
    s = re.sub(r"[ \t]+\n", "\n", s)  # trailing spaces
    s = re.sub(r"\n{3,}", "\n\n", s)  # multiple newlines
    return s.strip()


def _lines_needed(text: str, col_width_units: float) -> int:
    """Estimate wrapped lines needed in Excel"""
    if not text:
        return 1
    chars_per_line = max(1, int((col_width_units or 8.43) * 1.05))
    lines = 0
    for para in str(text).split("\n"):
        if not para:
            lines += 1
        else:
            lines += max(1, math.ceil(len(para) / chars_per_line))
    return max(1, lines)


def _split_text_content(text: str, max_lines: int = 15) -> List[str]:
    """Split text content if it exceeds max_lines"""
    if not text:
        return [""]

    lines = text.split("\n")
    if len(lines) <= max_lines:
        return [text]

    # Split into chunks of max_lines
    chunks = []
    for i in range(0, len(lines), max_lines):
        chunk = "\n".join(lines[i : i + max_lines])
        chunks.append(chunk)
    return chunks


def _trim_whitespace(img: PILImage.Image, bg_color=(255, 255, 255), tol: int = 30, margin: int = 5) -> PILImage.Image:
    """Crop away near-white borders with moderate tolerance"""
    img = img.convert("RGB")
    bg = PILImage.new("RGB", img.size, bg_color)
    diff = ImageChops.difference(img, bg).convert("L")
    diff = diff.point(lambda x: 255 if x > tol else 0)

    bbox = diff.getbbox()
    if bbox:
        left, top, right, bottom = bbox
        return img.crop((
            max(0, left - margin),
            max(0, top - margin),
            min(img.width, right + margin),
            min(img.height, bottom + margin)
        ))
    return img


def _pixels_to_row_height(pixels: int) -> float:
    """Convert image pixel height to approximate Excel row height"""
    return pixels * 0.75  # Direct conversion: Excel points = pixels * 0.75


def _add_image_with_offset(ws, xl_img, col_idx: int, row_idx: int, current_offset: int = 0) -> int:
    """Insert image below text, stacking multiple images without overlap."""
    marker = AnchorMarker(
        col=col_idx - 1,
        colOff=pixels_to_EMU(10),
        row=row_idx - 1,
        rowOff=pixels_to_EMU(current_offset),
    )

    size = XDRPositiveSize2D(
        cx=pixels_to_EMU(xl_img.width), cy=pixels_to_EMU(xl_img.height)
    )

    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)

    return current_offset + xl_img.height + 20


def _image_hash(im: PILImage.Image) -> str:
    """Compute a hash of an image for deduplication"""
    return hashlib.md5(im.tobytes()).hexdigest()


def _dedup_images(img_paths: List[Path]) -> List[Path]:
    """Deduplicate images by content hash, not just path."""
    seen = set()
    unique = []
    for p in img_paths:
        try:
            with PILImage.open(p) as im:
                h = _image_hash(im)
                if h not in seen:
                    seen.add(h)
                    unique.append(p)
        except Exception:
            continue
    return unique


def _render_table_to_image_split(
    cells_text: List[List[str]],
    out_path: Path,
    max_rows_per_image: int = 5,
    max_w: int = 2400,
    cell_pad: int = 20,
    col_min_w: int = 350,
    row_h_min: int = 45,
) -> List[Path]:
    """Render a table as multiple images if it has more than max_rows_per_image rows"""
    if not cells_text or not cells_text[0]:
        return []

    image_paths = []
    total_rows = len(cells_text)
    header_row = cells_text[0] if cells_text else []

    if total_rows <= max_rows_per_image + 1:
        rendered = _render_single_table_image(cells_text, out_path, max_w, cell_pad, col_min_w, row_h_min)
        if rendered:
            image_paths.append(rendered)
    else:
        data_rows = cells_text[1:]
        for part_idx, start_idx in enumerate(range(0, len(data_rows), max_rows_per_image)):
            end_idx = min(start_idx + max_rows_per_image, len(data_rows))
            chunk = [header_row] + data_rows[start_idx:end_idx]
            out_file = out_path.parent / f"{out_path.stem}_part{part_idx + 1}{out_path.suffix}"
            rendered = _render_single_table_image(chunk, out_file, max_w, cell_pad, col_min_w, row_h_min)
            if rendered:
                image_paths.append(rendered)
                print(f"[INFO] Rendered table part {part_idx + 1} to: {rendered}")

    return image_paths


def _render_single_table_image(
    cells_text: List[List[str]],
    out_path: Path,
    max_w: int = 2400,
    cell_pad: int = 20,
    col_min_w: int = 350,
    row_h_min: int = 45,
) -> Optional[Path]:
    """Render a clear, professional table image"""
    if not cells_text or not cells_text[0]:
        return None

    try:
        rows = len(cells_text)
        cols = max(len(r) for r in cells_text)

        # Calculate dynamic column widths based on content
        col_widths = []
        for c in range(cols):
            max_content_width = 0
            for r in range(rows):
                if c < len(cells_text[r]):
                    content = cells_text[r][c]
                    content_width = len(max(content.split('\n'), key=len)) * 12
                    max_content_width = max(max_content_width, content_width)
            
            col_width = max(col_min_w, min(max_content_width + cell_pad * 2, 600))
            col_widths.append(col_width)
        
        img_w = sum(col_widths) + cols + 1

        # Font setup with fallback options
        font_size = 18
        header_font_size = 20
        try:
            font = ImageFont.truetype("arial.ttf", font_size)
            bold_font = ImageFont.truetype("arialbd.ttf", header_font_size)
        except:
            try:
                font = ImageFont.truetype("Helvetica.ttc", font_size)
                bold_font = ImageFont.truetype("Helvetica-Bold.ttc", header_font_size)
            except:
                font = ImageFont.load_default()
                bold_font = font

        # Calculate row heights based on content
        line_h = 28
        row_heights = []
        for r in range(rows):
            max_height = row_h_min
            for c in range(cols):
                if c < len(cells_text[r]):
                    text = cells_text[r][c]
                    actual_lines = text.count("\n") + 1
                    chars_per_line = max(1, (col_widths[c] - 2 * cell_pad) // 12)
                    wrapped_lines = sum(math.ceil(len(line) / chars_per_line) for line in text.split('\n'))
                    total_lines = max(actual_lines, wrapped_lines)
                    required_height = total_lines * line_h + cell_pad * 2
                    max_height = max(max_height, required_height)
            row_heights.append(max_height)

        img_h = sum(row_heights) + rows + 1

        # Create image with white background
        img = PILImage.new("RGB", (img_w, img_h), "white")
        draw = ImageDraw.Draw(img)

        # Professional color scheme
        colors = {
            'header_bg': "#1F4E78",
            'header_text': "#FFFFFF",
            'row_bg_odd': "#FFFFFF",
            'row_bg_even': "#F0F9FF",
            'border': "#64748B",
            'text': "#1E293B",
        }

        y = 0
        for r in range(rows):
            x = 0
            
            # Determine colors for this row
            if r == 0:
                bg_color = colors['header_bg']
                text_color = colors['header_text']
                current_font = bold_font
                border_width = 3
            else:
                bg_color = colors['row_bg_odd'] if (r - 1) % 2 == 0 else colors['row_bg_even']
                text_color = colors['text']
                current_font = font
                border_width = 1

            # Draw cells
            for c in range(cols):
                cell_w = col_widths[c]
                
                # Draw cell background
                draw.rectangle(
                    [x, y, x + cell_w, y + row_heights[r]],
                    fill=bg_color,
                    outline=colors['border'],
                    width=border_width
                )

                # Draw cell content
                if c < len(cells_text[r]):
                    text = cells_text[r][c]
                    
                    # Text wrapping
                    wrapped_lines = []
                    for paragraph in text.split('\n'):
                        if not paragraph:
                            wrapped_lines.append("")
                            continue
                        
                        words = paragraph.split(' ')
                        current_line = ""
                        chars_per_line = max(1, (cell_w - 2 * cell_pad) // 12)
                        
                        for word in words:
                            test_line = f"{current_line} {word}".strip()
                            if len(test_line) > chars_per_line:
                                if current_line:
                                    wrapped_lines.append(current_line)
                                current_line = word
                            else:
                                current_line = test_line
                        
                        if current_line:
                            wrapped_lines.append(current_line)
                    
                    # Draw wrapped text
                    text_y = y + cell_pad
                    max_y = y + row_heights[r] - cell_pad
                    
                    for line in wrapped_lines:
                        if text_y + line_h > max_y:
                            break
                        try:
                            draw.text((x + cell_pad, text_y), line, font=current_font, fill=text_color)
                        except:
                            draw.text((x + cell_pad, text_y), line, fill=text_color)
                        text_y += line_h

                x += cell_w
            y += row_heights[r]

        # Save with maximum quality
        img.save(out_path, format='PNG', quality=100, optimize=False)
        print(f"[INFO] Table rendered to: {out_path} (Size: {img_w}x{img_h})")
        return out_path
        
    except Exception as e:
        print(f"[ERROR] Failed to render table: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return None


def _extract_nested_tables_as_images(cell, image_out_dir: Path, base: str) -> List[Path]:
    """Extract nested tables from a cell and render as images"""
    saved = []
    tc = cell._tc
    W_TBL = qn("w:tbl")
    W_TR = qn("w:tr")
    W_TC = qn("w:tc")
    W_T = qn("w:t")
    tbl_idx = 0
    
    for tbl_elem in tc.iter(W_TBL):
        rows_text = []
        for tr in tbl_elem.iter(W_TR):
            row_cells = []
            for tcell in tr.iter(W_TC):
                texts = []
                for t_elem in tcell.iter(W_T):
                    if t_elem.text:
                        texts.append(t_elem.text)
                cell_text = " ".join(texts).strip()
                row_cells.append(cell_text)
            if row_cells and any(c for c in row_cells):
                rows_text.append(row_cells)
        
        if rows_text:
            out_file = image_out_dir / f"{base}_nested_tbl{tbl_idx}.png"
            rendered_images = _render_table_to_image_split(rows_text, out_file)
            saved.extend(rendered_images)
            tbl_idx += 1
    
    return saved


def _extract_cell_images_separate(cell, base_name: str, out_dir: Path) -> List[Path]:
    """Extract images as SEPARATE files, not combined"""
    out_dir.mkdir(parents=True, exist_ok=True)
    saved = []
    img_idx = 0

    # Extract all images from various formats
    for blip in cell._tc.findall(".//a:blip", namespaces=NS):
        rId = blip.get(qn("r:embed"))
        if rId:
            img_path = _save_single_image(cell, rId, base_name, out_dir, img_idx)
            if img_path:
                saved.append(img_path)
                img_idx += 1

    for imagedata in cell._tc.findall(".//v:imagedata", namespaces=NS):
        rId = imagedata.get(qn("r:id"))
        if rId:
            img_path = _save_single_image(cell, rId, base_name, out_dir, img_idx)
            if img_path:
                saved.append(img_path)
                img_idx += 1

    for pic in cell._tc.findall(".//pic:pic", namespaces=NS):
        blip = pic.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                img_path = _save_single_image(cell, rId, base_name, out_dir, img_idx)
                if img_path:
                    saved.append(img_path)
                    img_idx += 1

    for inline in cell._tc.findall(".//wp:inline", namespaces=NS):
        blip = inline.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                img_path = _save_single_image(cell, rId, base_name, out_dir, img_idx)
                if img_path:
                    saved.append(img_path)
                    img_idx += 1

    for anchor in cell._tc.findall(".//wp:anchor", namespaces=NS):
        blip = anchor.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                img_path = _save_single_image(cell, rId, base_name, out_dir, img_idx)
                if img_path:
                    saved.append(img_path)
                    img_idx += 1

    return saved


def _save_single_image(cell, rId, base_name, out_dir, img_idx):
    """Save a single image with better sizing - SHRINK icons, keep content images"""
    try:
        part = cell.part.related_parts.get(rId)
        if not part:
            return None

        ext_map = {
            "image/png": ".png",
            "image/jpeg": ".jpg",
            "image/gif": ".gif",
            "image/bmp": ".bmp",
            "image/x-emf": ".emf",
            "image/x-wmf": ".wmf",
        }
        content_type = getattr(part, "content_type", "").lower()
        ext = ext_map.get(content_type, ".png")

        out_path = out_dir / f"{base_name}_img{img_idx}{ext}"
        with open(out_path, "wb") as f:
            f.write(part.blob)

        # Convert EMF/WMF to PNG with proper sizing
        if ext in [".emf", ".wmf"]:
            png_path = out_dir / f"{base_name}_img{img_idx}.png"
            try:
                img = PILImage.open(out_path)
                width, height = img.size
                
                # DETECT IF IT'S AN ICON IMAGE
                # Icons are usually small and square-ish
                is_icon = (width < 200 and height < 200) or (abs(width - height) < 50 and width < 300)
                
                if is_icon:
                    # ICON: Make it small (40x40 max)
                    max_size = 40
                    scale = min(max_size / width, max_size / height)
                    new_width = int(width * scale)
                    new_height = int(height * scale)
                    print(f"[INFO] Detected icon image: {width}x{height} -> {new_width}x{new_height}")
                else:
                    # CONTENT IMAGE: Keep reasonable size
                    new_width = min(width * 2, 800)
                    new_height = int(height * (new_width / width))
                    print(f"[INFO] Content image: {width}x{height} -> {new_width}x{new_height}")
                
                img = img.resize((new_width, new_height), RESAMPLE)
                img.save(png_path, "PNG", dpi=(150, 150))
                print(f"[INFO] Extracted image: {png_path}")
                return png_path
            except:
                return out_path
        else:
            # For PNG/JPG, also check if it's an icon
            try:
                with PILImage.open(out_path) as img:
                    width, height = img.size
                    
                    # Detect icon
                    is_icon = (width < 200 and height < 200) or (abs(width - height) < 50 and width < 300)
                    
                    if is_icon:
                        # Resize icon to be small
                        max_size = 40
                        scale = min(max_size / width, max_size / height)
                        new_width = int(width * scale)
                        new_height = int(height * scale)
                        
                        resized = img.resize((new_width, new_height), RESAMPLE)
                        resized.save(out_path, "PNG")
                        print(f"[INFO] Extracted icon: {out_path} ({new_width}x{new_height})")
                    else:
                        print(f"[INFO] Extracted image: {out_path} ({width}x{height})")
            except:
                pass
            
            return out_path

    except Exception as e:
        print(f"[WARN] Failed to extract image: {e}")
        return None


def _extract_original_filename_from_ole_package(package_data: bytes) -> Optional[str]:
    """Extract the original filename from an OLE Package with AGGRESSIVE debugging"""
    try:
        print(f"\n[DEBUG] Analyzing OLE Package ({len(package_data)} bytes)")
        
        # Print first 500 bytes as hex and text to see structure
        preview = package_data[:500]
        print(f"[DEBUG] First 100 chars as text: {preview[:100].decode('latin-1', errors='ignore')}")
        
        # Method 1: Look for filename with various encodings
        for encoding in ['utf-8', 'utf-16-le', 'utf-16-be', 'latin-1']:
            try:
                text = package_data[:2000].decode(encoding, errors='ignore')
                
                # Look for common filename patterns
                patterns = [
                    r'([A-Za-z]{2}\s*HO[3Q].*?\.pdf)',  # State HO3 files
                    r'([A-Za-z]+.*?Letter.*?\.pdf)',     # Letter files
                    r'([A-Za-z0-9_\-\s]+\.(pdf|xlsx?|docx?))',  # Generic files
                    r'\\([^\\]+\.(pdf|xlsx?|docx?))',   # Path\filename
                ]
                
                for pattern in patterns:
                    matches = re.findall(pattern, text, re.IGNORECASE)
                    if matches:
                        for match in matches:
                            filename = match[0] if isinstance(match, tuple) else match
                            filename = filename.strip().strip('\x00')
                            
                            # Clean path separators
                            if '\\' in filename:
                                filename = filename.split('\\')[-1]
                            
                            # Validate
                            if filename and 5 < len(filename) < 200 and '.' in filename:
                                print(f"[FOUND!] Original filename ({encoding}): {filename}")
                                return filename
                        
            except:
                continue
        
        # Method 2: Look for length-prefixed strings
        import struct
        for offset in range(0, min(200, len(package_data) - 4), 2):
            try:
                length = struct.unpack('<I', package_data[offset:offset+4])[0]
                
                if 5 < length < 300:
                    start = offset + 4
                    end = start + length
                    
                    if end <= len(package_data):
                        # Try UTF-16 (Windows common format)
                        try:
                            filename = package_data[start:end].decode('utf-16-le', errors='ignore').strip('\x00')
                            if filename and '.' in filename and len(filename) < 200:
                                if '\\' in filename:
                                    filename = filename.split('\\')[-1]
                                if any(c.isalnum() for c in filename):
                                    print(f"[FOUND!] From UTF-16 at offset {offset}: {filename}")
                                    return filename
                        except:
                            pass
                        
                        # Try UTF-8
                        try:
                            filename = package_data[start:end].decode('utf-8', errors='ignore').strip('\x00')
                            if filename and '.' in filename and len(filename) < 200:
                                if '\\' in filename:
                                    filename = filename.split('\\')[-1]
                                if any(c.isalnum() for c in filename):
                                    print(f"[FOUND!] From UTF-8 at offset {offset}: {filename}")
                                    return filename
                        except:
                            pass
            except:
                continue
        
        print(f"[DEBUG] No original filename found in Package")
        return None
            
    except Exception as e:
        print(f"[DEBUG] Error extracting filename: {e}")
        return None


def _get_embedded_file_relationships(docx_path: Path) -> Dict[str, Dict]:
    """Extract embedded file relationships with AGGRESSIVE display text extraction"""
    relationships = {}
    
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            # Get relationships
            try:
                rels_xml = docx_zip.read('word/_rels/document.xml.rels')
                root = ET.fromstring(rels_xml)
                
                for rel in root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    rel_id = rel.get('Id')
                    target = rel.get('Target')
                    rel_type = rel.get('Type')
                    
                    if target and ('embedding' in target.lower() or 'oleObject' in target.lower()):
                        relationships[rel_id] = {
                            'target': target,
                            'type': rel_type,
                            'filename': target.split('/')[-1] if '/' in target else target,
                        }
                        print(f"[DEBUG] Found embedded file {rel_id}: {target}")
                            
            except Exception as e:
                print(f"[WARN] Error reading relationships: {e}")
            
            # Extract display text from document.xml - AGGRESSIVE!
            try:
                doc_xml = docx_zip.read('word/document.xml')
                doc_text = doc_xml.decode('utf-8', errors='ignore')
                
                # Find all OLE objects
                ole_blocks = re.findall(r'<w:object[^>]*>.*?</w:object>', doc_text, re.DOTALL)
                
                for block in ole_blocks:
                    # Find the relationship ID
                    ole_match = re.search(r'<o:OLEObject[^>]*r:id="([^"]+)"[^>]*>', block)
                    if not ole_match:
                        continue
                    
                    rel_id = ole_match.group(1)
                    display_text = None
                    
                    # Try o:title
                    title_match = re.search(r'o:title="([^"]+)"', block)
                    if title_match:
                        display_text = title_match.group(1)
                    
                    # Try alt
                    if not display_text:
                        alt_match = re.search(r'alt="([^"]+)"', block)
                        if alt_match:
                            display_text = alt_match.group(1)
                    
                    if display_text:
                        # Clean up
                        display_text = display_text.replace('&#xA;', ' ').replace('&amp;', '&').strip()
                        # Remove garbage prefixes
                        for prefix in ['Package', 'Embedded', 'EMBED', 'Object']:
                            if display_text.startswith(prefix):
                                display_text = display_text[len(prefix):].strip()
                        
                        if display_text and len(display_text) > 3:
                            relationships[rel_id]['display_text'] = display_text
                            print(f"[DEBUG] Display text for {rel_id}: '{display_text}'")
                                
            except Exception as e:
                print(f"[WARN] Error extracting display text: {e}")
    
    except Exception as e:
        print(f"[WARN] Error opening docx: {e}")
    
    return relationships


def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
    """Extract embedded files with ORIGINAL FILENAME extraction from OLE"""
    import olefile
    import struct
    
    extracted = {}
    output_dir.mkdir(parents=True, exist_ok=True)
    
    excel_count = 0
    pdf_count = 0
    word_count = 0
    seen_files = {}
    
    def extract_original_filename(ole_file_bytes):
        """Try to extract original filename from OLE Package"""
        try:
            ole = olefile.OleFileIO(io.BytesIO(ole_file_bytes))
            if ole.exists('Package'):
                package_data = ole.openstream('Package').read()
                
                # Try different offsets to find filename
                for offset in [6, 8, 10, 12, 16, 20]:
                    try:
                        if offset + 4 > len(package_data):
                            continue
                        
                        length = struct.unpack('<I', package_data[offset:offset+4])[0]
                        
                        if 3 < length < 260:
                            filename_bytes = package_data[offset+4:offset+4+length]
                            filename = filename_bytes.decode('utf-8', errors='ignore').strip('\x00')
                            
                            # Extract just filename from path
                            if '\\' in filename:
                                filename = filename.split('\\')[-1]
                            if '/' in filename:
                                filename = filename.split('/')[-1]
                            
                            # Validate
                            if filename and '.' in filename and len(filename) < 200:
                                print(f"[ORIGINAL] Found: {filename}")
                                ole.close()
                                return filename
                    except:
                        continue
                
                # Search for filename pattern in Package data
                text = package_data[:2000].decode('utf-8', errors='ignore')
                match = re.search(r'([A-Za-z0-9_\-\s]+\.(pdf|xlsx?|docx?))', text, re.IGNORECASE)
                if match:
                    filename = match.group(1).strip()
                    if len(filename) < 200:
                        print(f"[ORIGINAL] From pattern: {filename}")
                        ole.close()
                        return filename
            
            ole.close()
        except:
            pass
        return None
    
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            for rel_id, info in embedded_files.items():
                target = info['target']
                if target.startswith('../'):
                    target = target.replace('../', '')
                file_path = f'word/{target}'
                
                try:
                    file_bytes = docx_zip.read(file_path)
                    
                    # Check for duplicates
                    file_hash = hashlib.md5(file_bytes).hexdigest()
                    if file_hash in seen_files:
                        extracted[rel_id] = seen_files[file_hash]['path']
                        info['clean_filename'] = seen_files[file_hash]['name']
                        continue
                    
                    filename = None
                    file_type = None
                    actual_content = file_bytes
                    original_filename = None
                    
                    # Check if it's a direct PDF
                    if b'%PDF' in file_bytes[:1024]:
                        pdf_count += 1
                        file_type = 'pdf'
                        actual_content = file_bytes
                        filename = f"PDF_{pdf_count:02d}.pdf"
                        info['is_pdf'] = True
                        
                    # Check if it's ZIP (modern Office)
                    elif file_bytes[:4] == b'PK\x03\x04':
                        try:
                            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                                namelist = zf.namelist()
                                if 'xl/workbook.xml' in namelist:
                                    excel_count += 1
                                    file_type = 'excel'
                                    filename = f"Excel_{excel_count:02d}.xlsx"
                                    info['is_excel'] = True
                                elif 'word/document.xml' in namelist:
                                    word_count += 1
                                    file_type = 'word'
                                    filename = f"Word_{word_count:02d}.docx"
                                    info['is_word'] = True
                        except:
                            continue
                    
                    # OLE handling - EXTRACT ORIGINAL FILENAME!
                    elif file_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                        print(f"[DEBUG] Processing OLE {rel_id}")
                        
                        # TRY TO GET ORIGINAL FILENAME FIRST!
                        original_filename = extract_original_filename(file_bytes)
                        
                        pdf_found = False
                        pdf_locations = []
                        
                        # Find PDF
                        for i in range(len(file_bytes) - 4):
                            if file_bytes[i:i+4] == b'%PDF':
                                pdf_locations.append(i)
                        
                        if pdf_locations:
                            pdf_start = pdf_locations[0]
                            pdf_end = -1
                            for i in range(pdf_start, min(pdf_start + 10000000, len(file_bytes)) - 5):
                                if file_bytes[i:i+5] == b'%%EOF':
                                    pdf_end = i + 5
                                    break
                            
                            if pdf_end == -1:
                                pdf_end = min(pdf_start + 5000000, len(file_bytes))
                            
                            actual_content = file_bytes[pdf_start:pdf_end]
                            pdf_count += 1
                            file_type = 'pdf'
                            pdf_found = True
                            filename = original_filename or f"PDF_{pdf_count:02d}.pdf"
                            info['is_pdf'] = True
                        
                        # Try olefile
                        if not pdf_found:
                            try:
                                ole = olefile.OleFileIO(io.BytesIO(file_bytes))
                                
                                if ole.exists('Package'):
                                    package_data = ole.openstream('Package').read()
                                    if b'%PDF' in package_data:
                                        pdf_start = package_data.find(b'%PDF')
                                        pdf_end = package_data.find(b'%%EOF', pdf_start)
                                        if pdf_end != -1:
                                            actual_content = package_data[pdf_start:pdf_end + 5]
                                        else:
                                            actual_content = package_data[pdf_start:]
                                        pdf_count += 1
                                        file_type = 'pdf'
                                        filename = original_filename or f"PDF_{pdf_count:02d}.pdf"
                                        info['is_pdf'] = True
                                        pdf_found = True
                                
                                if not pdf_found:
                                    if ole.exists('Workbook'):
                                        excel_count += 1
                                        file_type = 'excel'
                                        filename = original_filename or f"Excel_{excel_count:02d}.xls"
                                        info['is_excel'] = True
                                        pdf_found = True
                                    elif ole.exists('WordDocument'):
                                        word_count += 1
                                        file_type = 'word'
                                        filename = original_filename or f"Word_{word_count:02d}.doc"
                                        info['is_word'] = True
                                        pdf_found = True
                                
                                ole.close()
                            except:
                                pass
                        
                        if not pdf_found:
                            print(f"[SKIP] No file in OLE")
                            continue
                    else:
                        continue
                    
                    # SAVE FILE
                    if filename and file_type:
                        # Clean filename
                        filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
                        filename = filename.strip('_')
                        
                        # Save
                        timestamp = time.strftime('%Y%m%d_%H%M%S')
                        unique_output = output_dir / timestamp
                        unique_output.mkdir(parents=True, exist_ok=True)
                        
                        save_path = unique_output / filename
                        
                        # Write
                        with open(save_path, 'wb') as f:
                            f.write(actual_content)
                        
                        # Store
                        extracted[rel_id] = save_path
                        info['clean_filename'] = save_path.name
                        info['file_type'] = file_type
                        info['actual_path'] = save_path
                        seen_files[file_hash] = {'path': save_path, 'name': save_path.name}
                        
                        print(f"[SAVED] {save_path.name}")
                        
                        # Verify PDFs
                        if file_type == 'pdf':
                            with open(save_path, 'rb') as f:
                                if f.read(5).startswith(b'%PDF'):
                                    print(f"[OK] Valid PDF")
                    
                except Exception as e:
                    print(f"[ERROR] {e}")
                    
    except Exception as e:
        print(f"[ERROR] {e}")
    
    print(f"\n[SUMMARY] Extracted {len(extracted)} files: {pdf_count} PDFs, {excel_count} Excel, {word_count} Word")
    
    return extracted


def _identify_file_type_from_content(file_bytes: bytes) -> Tuple[str, str]:
    """Identify file type and extension from file content"""
    
    # Check for PDF
    if file_bytes[:4] == b'%PDF' or b'%PDF' in file_bytes[:1024]:
        return 'pdf', '.pdf'
    
    # Check for ZIP-based formats (Office documents)
    if file_bytes[:4] == b'PK\x03\x04':
        try:
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                namelist = zf.namelist()
                
                # Excel files
                if 'xl/workbook.xml' in namelist or 'xl/worksheets/' in str(namelist):
                    return 'excel', '.xlsx'
                
                # Word files
                if 'word/document.xml' in namelist:
                    return 'word', '.docx'
                
                # PowerPoint files
                if 'ppt/presentation.xml' in namelist:
                    return 'powerpoint', '.pptx'
                    
        except:
            pass
    
    # Check for older Office formats
    if file_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':  # OLE format
        # Try to identify by content patterns
        content_sample = file_bytes[:4096]
        
        if b'Microsoft Excel' in content_sample or b'Worksheet' in content_sample:
            return 'excel', '.xls'
        elif b'Microsoft Word' in content_sample or b'Document' in content_sample:
            return 'word', '.doc'
        elif b'PowerPoint' in content_sample:
            return 'powerpoint', '.ppt'
    
    # Check for RTF
    if file_bytes[:6] == b'{\\rtf1':
        return 'rtf', '.rtf'
    
    # Check for plain text
    try:
        file_bytes[:1000].decode('utf-8')
        return 'text', '.txt'
    except:
        pass
    
    return 'unknown', '.bin'


def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
    """Extract embedded files - SAFE VERSION (no file deletion)"""
    import olefile
    
    extracted = {}
    
    # CREATE UNIQUE SUBFOLDER instead of deleting!
    timestamp = time.strftime('%Y%m%d_%H%M%S')
    unique_output = output_dir / timestamp
    unique_output.mkdir(parents=True, exist_ok=True)
    
    print(f"[INFO] Extracting files to: {unique_output.name}")
    
    excel_count = 0
    pdf_count = 0
    word_count = 0
    seen_files = {}
    
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            for rel_id, info in embedded_files.items():
                target = info['target']
                if target.startswith('../'):
                    target = target.replace('../', '')
                file_path = f'word/{target}'
                
                try:
                    file_bytes = docx_zip.read(file_path)
                    
                    # Check for duplicates
                    file_hash = hashlib.md5(file_bytes).hexdigest()
                    if file_hash in seen_files:
                        extracted[rel_id] = seen_files[file_hash]['path']
                        info['clean_filename'] = seen_files[file_hash]['name']
                        continue
                    
                    filename = None
                    file_type = None
                    actual_content = file_bytes
                    
                    # Check if it's a direct PDF
                    if b'%PDF' in file_bytes[:1024]:
                        pdf_count += 1
                        file_type = 'pdf'
                        actual_content = file_bytes
                        filename = f"EmbeddedPDF_{pdf_count:03d}.pdf"
                        info['is_pdf'] = True
                        
                    # Check if it's ZIP (modern Office)
                    elif file_bytes[:4] == b'PK\x03\x04':
                        try:
                            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                                namelist = zf.namelist()
                                if 'xl/workbook.xml' in namelist:
                                    excel_count += 1
                                    file_type = 'excel'
                                    filename = f"EmbeddedExcel_{excel_count:03d}.xlsx"
                                    info['is_excel'] = True
                                elif 'word/document.xml' in namelist:
                                    word_count += 1
                                    file_type = 'word'
                                    filename = f"EmbeddedWord_{word_count:03d}.docx"
                                    info['is_word'] = True
                        except:
                            continue
                    
                    # OLE handling
                    elif file_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                        print(f"[DEBUG] Processing OLE {rel_id}")
                        
                        pdf_found = False
                        pdf_locations = []
                        
                        # Find PDF signatures
                        for i in range(len(file_bytes) - 4):
                            if file_bytes[i:i+4] == b'%PDF':
                                pdf_locations.append(i)
                        
                        if pdf_locations:
                            pdf_start = pdf_locations[0]
                            pdf_end = -1
                            for i in range(pdf_start, min(pdf_start + 10000000, len(file_bytes)) - 5):
                                if file_bytes[i:i+5] == b'%%EOF':
                                    pdf_end = i + 5
                                    break
                            
                            if pdf_end == -1:
                                pdf_end = min(pdf_start + 5000000, len(file_bytes))
                            
                            actual_content = file_bytes[pdf_start:pdf_end]
                            pdf_count += 1
                            file_type = 'pdf'
                            pdf_found = True
                            filename = f"EmbeddedPDF_{pdf_count:03d}.pdf"
                            info['is_pdf'] = True
                        
                        # Try olefile
                        if not pdf_found:
                            try:
                                ole = olefile.OleFileIO(io.BytesIO(file_bytes))
                                
                                if ole.exists('Package'):
                                    package_data = ole.openstream('Package').read()
                                    if b'%PDF' in package_data:
                                        pdf_start = package_data.find(b'%PDF')
                                        pdf_end = package_data.find(b'%%EOF', pdf_start)
                                        if pdf_end != -1:
                                            actual_content = package_data[pdf_start:pdf_end + 5]
                                        else:
                                            actual_content = package_data[pdf_start:]
                                        pdf_count += 1
                                        file_type = 'pdf'
                                        filename = f"EmbeddedPDF_{pdf_count:03d}.pdf"
                                        info['is_pdf'] = True
                                        pdf_found = True
                                
                                if not pdf_found:
                                    if ole.exists('Workbook'):
                                        excel_count += 1
                                        file_type = 'excel'
                                        filename = f"EmbeddedExcel_{excel_count:03d}.xls"
                                        info['is_excel'] = True
                                        pdf_found = True
                                    elif ole.exists('WordDocument'):
                                        word_count += 1
                                        file_type = 'word'
                                        filename = f"EmbeddedWord_{word_count:03d}.doc"
                                        info['is_word'] = True
                                        pdf_found = True
                                
                                ole.close()
                            except:
                                pass
                        
                        if not pdf_found:
                            print(f"[SKIP] No file in OLE")
                            continue
                    else:
                        continue
                    
                    # SAVE FILE with display text if available
                    if filename and file_type:
                        # Try display text
                        if 'display_text' in info and info['display_text']:
                            dt = info['display_text'].strip()
                            if len(dt) > 3 and len(dt) < 80:
                                dt = re.sub(r'[<>:"/\\|?*\n\r\t]', '_', dt)
                                dt = re.sub(r'\s+', '_', dt)
                                dt = dt.strip('_')
                                if len(dt) > 3:
                                    ext = Path(filename).suffix
                                    filename = f"{dt}{ext}"
                                    print(f"[RENAME] {filename}")
                        
                        # Clean
                        filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
                        
                        # Save to UNIQUE folder (no conflicts!)
                        save_path = unique_output / filename
                        
                        # Write
                        with open(save_path, 'wb') as f:
                            f.write(actual_content)
                        
                        # Store
                        extracted[rel_id] = save_path
                        info['clean_filename'] = save_path.name
                        info['file_type'] = file_type
                        info['actual_path'] = save_path
                        seen_files[file_hash] = {'path': save_path, 'name': save_path.name}
                        
                        print(f"[SAVED] {save_path.name}")
                        
                        # Verify PDFs
                        if file_type == 'pdf':
                            with open(save_path, 'rb') as f:
                                if f.read(5).startswith(b'%PDF'):
                                    print(f"[OK] Valid PDF")
                    
                except Exception as e:
                    print(f"[ERROR] {e}")
                    
    except Exception as e:
        print(f"[ERROR] {e}")
    
    print(f"\n[SUMMARY] Extracted {len(extracted)} files: {pdf_count} PDFs, {excel_count} Excel, {word_count} Word")
    
    return extracted



# def _get_embedded_file_relationships(docx_path: Path) -> Dict[str, Dict]:
#     """Extract embedded file relationships from Word document"""
#     relationships = {}
    
#     try:
#         with zipfile.ZipFile(docx_path, 'r') as docx_zip:
#             try:
#                 rels_xml = docx_zip.read('word/_rels/document.xml.rels')
#                 root = ET.fromstring(rels_xml)
                
#                 for rel in root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
#                     rel_id = rel.get('Id')
#                     target = rel.get('Target')
#                     rel_type = rel.get('Type')
                    
#                     if target:
#                         # Check for network file links
#                         if target.startswith('file:///'):
#                             filename = target.split('/')[-1] if '/' in target else target.split('\\')[-1]
#                             filename = filename.replace('%20', ' ')
                            
#                             relationships[rel_id] = {
#                                 'target': target,
#                                 'type': rel_type,
#                                 'filename': filename,
#                                 'is_network_link': True,
#                                 'is_pdf': filename.lower().endswith('.pdf'),
#                                 'is_excel': filename.lower().endswith(('.xlsx', '.xls')),
#                                 'is_word': filename.lower().endswith(('.docx', '.doc'))
#                             }
#                             print(f"[DEBUG] Found network link {rel_id}: {filename}")
                        
#                         # Check for embedded files
#                         elif 'embedding' in target.lower() or 'package' in rel_type.lower() or 'oleObject' in target.lower():
#                             filename = target.split('/')[-1] if '/' in target else target
#                             relationships[rel_id] = {
#                                 'target': target,
#                                 'type': rel_type,
#                                 'filename': filename,
#                                 'is_network_link': False,
#                                 'is_excel': filename.lower().endswith(('.xlsx', '.xls')),
#                                 'is_word': filename.lower().endswith(('.docx', '.doc')),
#                                 'is_pdf': filename.lower().endswith('.pdf'),
#                                 'is_bin': filename.lower().endswith('.bin')
#                             }
#                             print(f"[DEBUG] Found embedded file {rel_id}: {filename}")
                            
#             except Exception as e:
#                 print(f"[WARN] Error reading embedded file relationships: {e}")
#     except Exception as e:
#         print(f"[WARN] Error opening docx file: {e}")
    
#     return relationships


# def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
#     """Extract embedded files from Word document keeping ORIGINAL filenames"""
#     extracted = {}
#     output_dir.mkdir(parents=True, exist_ok=True)
    
#     seen_files = {}  # Track files by content hash to avoid duplicates
    
#     try:
#         with zipfile.ZipFile(docx_path, 'r') as docx_zip:
#             for rel_id, info in embedded_files.items():
#                 # Handle network links differently
#                 if info.get('is_network_link'):
#                     # Store the network path directly
#                     network_path = info['target'].replace('file:///', '').replace('%20', ' ')
#                     extracted[rel_id] = Path(network_path)
#                     info['clean_filename'] = info.get('filename', 'File')
#                     continue
                
#                 target = info['target']
#                 if target.startswith('../'):
#                     target = target.replace('../', '')
#                 file_path = f'word/{target}'
                
#                 try:
#                     file_bytes = docx_zip.read(file_path)
                    
#                     # Create hash of file content to detect duplicates
#                     file_hash = hashlib.md5(file_bytes).hexdigest()
                    
#                     # Check if we've already seen this exact file
#                     if file_hash in seen_files:
#                         # Use the same extracted file for duplicate
#                         extracted[rel_id] = seen_files[file_hash]
#                         info['clean_filename'] = seen_files[file_hash].name
#                         print(f"[DEBUG] Duplicate file detected {rel_id}, reusing: {seen_files[file_hash].name}")
#                         continue
                    
#                     original_filename = info['filename']
                    
#                     # Try to extract the actual filename from Word's internal naming
#                     # Look for patterns like "Microsoft_Excel_Worksheet1.xlsx"
#                     if 'Microsoft_Excel_Worksheet' in original_filename:
#                         # Try to get the actual name from the OLE object
#                         # For now, keep a descriptive name
#                         match = re.search(r'(\d+)', original_filename)
#                         if match:
#                             num = match.group(1)
#                             filename = f"ExcelFile_{num}.xlsx"
#                         else:
#                             filename = "ExcelFile.xlsx"
#                     elif 'Microsoft_Word_Document' in original_filename:
#                         match = re.search(r'(\d+)', original_filename)
#                         if match:
#                             num = match.group(1)
#                             filename = f"WordFile_{num}.docx"
#                         else:
#                             filename = "WordFile.docx"
#                     elif info.get('is_bin') or 'oleObject' in original_filename:
#                         # Check file signature for proper extension
#                         if file_bytes[:4] == b'%PDF':
#                             # It's a PDF
#                             base_name = Path(original_filename).stem
#                             if base_name == 'oleObject' or base_name.startswith('oleObject'):
#                                 filename = f"PDFFile.pdf"
#                             else:
#                                 filename = f"{base_name}.pdf"
#                         elif file_bytes[:4] == b'PK\x03\x04':
#                             # ZIP-based format (likely Excel/Word)
#                             # Try to determine if it's Excel or Word
#                             try:
#                                 # Check for Excel-specific content
#                                 with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
#                                     if 'xl/workbook.xml' in zf.namelist():
#                                         filename = "ExcelFile.xlsx"
#                                     elif 'word/document.xml' in zf.namelist():
#                                         filename = "WordFile.docx"
#                                     else:
#                                         filename = "File.zip"
#                             except:
#                                 filename = "File.xlsx"
#                         else:
#                             filename = "File.bin"
#                     else:
#                         # Keep the original filename if it looks reasonable
#                         filename = original_filename
                    
#                     # Clean up the filename for filesystem
#                     filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
                    
#                     # Ensure unique filename
#                     save_path = output_dir / filename
#                     counter = 1
#                     while save_path.exists():
#                         name_parts = filename.rsplit('.', 1)
#                         if len(name_parts) == 2:
#                             save_path = output_dir / f"{name_parts[0]}_{counter}.{name_parts[1]}"
#                         else:
#                             save_path = output_dir / f"{filename}_{counter}"
#                         counter += 1
                    
#                     with open(save_path, 'wb') as f:
#                         f.write(file_bytes)
                    
#                     extracted[rel_id] = save_path
#                     info['clean_filename'] = save_path.name
#                     info['actual_path'] = save_path  # Store the actual path
#                     seen_files[file_hash] = save_path  # Store for duplicate detection
#                     print(f"[DEBUG] Extracted {rel_id}: {save_path.name} ({len(file_bytes)} bytes)")
                    
#                 except Exception as e:
#                     print(f"[WARN] Could not extract embedded file {file_path}: {e}")
#     except Exception as e:
#         print(f"[WARN] Error extracting embedded files: {e}")
    
#     return extracted


def _extract_cell_hyperlinks(cell, embedded_files: Dict) -> List[HyperlinkInfo]:
    """Extract hyperlinks from a Word cell with CLEAN display names"""
    hyperlinks = []
    
    try:
        tc = cell._tc
        
        # Look for embedded objects
        for obj_elem in tc.findall(".//w:object", NS):
            for ole_obj in obj_elem.findall(".//o:OLEObject", NS):
                rel_id = ole_obj.get(qn("r:id"))
                
                if rel_id and rel_id in embedded_files:
                    file_info = embedded_files[rel_id]
                    
                    link_info = HyperlinkInfo()
                    link_info.rel_id = rel_id
                    
                    # Get clean filename - PRIORITY ORDER:
                    # 1. Display text from XML (if reasonable length)
                    # 2. Clean filename from extraction
                    # 3. Original filename
                    
                    display_name = None
                    
                    # Check for display text from XML
                    if 'display_text' in file_info:
                        dt = file_info['display_text'].strip()
                        # Only use if it's a reasonable filename length
                        if dt and len(dt) < 100 and not dt.startswith('EMBED'):
                            display_name = dt
                    
                    # Fallback to extracted filename
                    if not display_name:
                        display_name = file_info.get('clean_filename', file_info.get('filename', 'Document'))
                    
                    # Clean up the display name
                    display_name = re.sub(r'[<>:"/\\|?*]', '_', display_name)
                    
                    # Determine type based on file info
                    clean_filename = file_info.get('clean_filename', '')
                    
                    if clean_filename.endswith(('.xlsx', '.xls')) or file_info.get('is_excel'):
                        link_info.object_type = "embedded_excel"
                    elif clean_filename.endswith('.pdf') or file_info.get('is_pdf'):
                        link_info.object_type = "embedded_pdf"
                    elif clean_filename.endswith(('.docx', '.doc')) or file_info.get('is_word'):
                        link_info.object_type = "embedded_word"
                    else:
                        link_info.object_type = "embedded_file"
                    
                    link_info.text = display_name
                    
                    # Store the actual path
                    if 'actual_path' in file_info:
                        link_info.url = str(file_info['actual_path'])
                    else:
                        link_info.url = clean_filename
                    
                    link_info.tooltip = f"Open: {display_name}"
                    hyperlinks.append(link_info)
                    print(f"[DEBUG] Hyperlink: {link_info.object_type} → {display_name[:50]}")
                    
    except Exception as e:
        print(f"[WARN] Failed to extract hyperlinks: {e}")
    
    # Sort hyperlinks: Excel first, then PDFs
    hyperlinks.sort(key=lambda x: (
        0 if 'excel' in x.object_type.lower() else 1,
        x.text
    ))
    
    return hyperlinks


def _cell_text_and_images(doc, cell, image_out_dir: Path, base: str, embedded_files: Dict = None) -> Tuple[str, List[Path], List[Path], List[HyperlinkInfo]]:
    """Extract text, images, and hyperlinks from cell"""
    tc = cell._tc
    W_P = qn("w:p")
    W_T = qn("w:t")
    W_BR = qn("w:br")
    W_NUMPR = qn("w:numPr")

    text_parts = []

    for child in tc:
        if child.tag == W_P:
            para_text = []
            is_bullet = False
            for elem in child.iter():
                if elem.tag == W_T and elem.text:
                    para_text.append(elem.text)
                elif elem.tag == W_BR:
                    para_text.append("\n")
                elif elem.tag == W_NUMPR:
                    is_bullet = True

            if para_text:
                text = "".join(para_text).strip()
                if is_bullet:
                    text = f"• {text}"
                text_parts.append(text)

        elif child.tag == qn("w:tbl"):
            continue

    text = "\n".join(text_parts).strip()
    embedded_images = _extract_cell_images_separate(cell, base, image_out_dir)
    table_images = _extract_nested_tables_as_images(cell, image_out_dir, base)
    hyperlinks = _extract_cell_hyperlinks(cell, embedded_files or {})

    return text, embedded_images, table_images, hyperlinks


def _extract_docx_rows(
    docx_path: Path,
    header_keywords: List[str],
    image_out_dir: Optional[Path] = None,
    forward_fill_columns: Optional[List[str]] = None,
    verbose: bool = False
) -> Tuple[List[List[str]], List[List[Dict]], List[List[str]], List[List[List[HyperlinkInfo]]]]:
    """Extract rows from Word document tables WITH hyperlinks"""
    _, Document, _ = _lazy_imports()
    doc = Document(str(docx_path))
    vprint(verbose, f"[DEBUG] Found {len(doc.tables)} tables in document")
    
    if not doc.tables:
        print(f"[WARNING] No tables found in document: {docx_path}")
        return [], [], [], []

    if image_out_dir is None:
        image_out_dir = docx_path.parent / "images"
    image_out_dir.mkdir(parents=True, exist_ok=True)

    embedded_files = _get_embedded_file_relationships(docx_path)
    vprint(verbose, f"[DEBUG] Found {len(embedded_files)} embedded files/links")

    rows_text = []
    rows_images = []
    row_headers = []
    rows_hyperlinks = []

    ff_norm = {_normalize(c) for c in (forward_fill_columns or [])}

    for table_idx, table in enumerate(doc.tables):
        vprint(verbose, f"[DEBUG] Processing table {table_idx} with {len(table.rows)} rows")
        should_process = False
        table_headers = []

        if table.rows:
            header_row = table.rows[0]
            for cell in header_row.cells:
                table_headers.append(cell.text.strip())
            
            vprint(verbose, f"[DEBUG] Table {table_idx} headers: {table_headers}")
            
            if header_keywords:
                header_norm = {_normalize(h) for h in table_headers}
                required_norm = {_normalize(k) for k in header_keywords}
                vprint(verbose, f"[DEBUG] Looking for keywords: {required_norm}")
                vprint(verbose, f"[DEBUG] Found headers (normalized): {header_norm}")
                
                if required_norm.issubset(header_norm):
                    should_process = True
                    vprint(verbose, f"[DEBUG] Table {table_idx} MATCHES required keywords")
                else:
                    missing = required_norm - header_norm
                    vprint(verbose, f"[DEBUG] Table {table_idx} missing keywords: {missing}")
            else:
                should_process = True
                vprint(verbose, f"[DEBUG] No header keywords specified, processing all tables")

        if should_process and len(table.rows) > 1:
            vprint(verbose, f"[DEBUG] Processing {len(table.rows)-1} data rows from table {table_idx}")
            prev_row_vals = {}
            
            for row_idx in range(1, len(table.rows)):
                row = table.rows[row_idx]
                row_text = []
                row_imgs = []
                row_links = []

                for col_idx, cell in enumerate(row.cells):
                    base = f"t{table_idx}_r{row_idx}_c{col_idx}"
                    
                    text, embedded_imgs, table_imgs, hyperlinks = _cell_text_and_images(
                        doc, cell, image_out_dir, base, embedded_files
                    )

                    col_name = table_headers[col_idx] if col_idx < len(table_headers) else f"col{col_idx}"
                    norm_col = _normalize(col_name)

                    # Forward-fill if configured
                    if not text.strip() and norm_col in ff_norm:
                        if col_name in prev_row_vals:
                            text = prev_row_vals[col_name]
                            vprint(verbose, f"[FFILL] Row {row_idx}, col '{col_name}' -> filled with '{text}'")

                    if text.strip():
                        prev_row_vals[col_name] = text.strip()

                    row_text.append(text)
                    row_imgs.append({"embedded": embedded_imgs, "tables": table_imgs})
                    row_links.append(hyperlinks)

                rows_text.append(row_text)
                rows_images.append(row_imgs)
                row_headers.append(table_headers)
                rows_hyperlinks.append(row_links)
        elif should_process:
            vprint(verbose, f"[DEBUG] Table {table_idx} has no data rows (only header)")

    vprint(verbose, f"[DEBUG] Total rows extracted: {len(rows_text)}")
    return rows_text, rows_images, row_headers, rows_hyperlinks


def _detect_excel_header_row(ws, required_headers: List[str], scan_rows: int = 50) -> int:
    """Find header row in Excel"""
    required = {_normalize(h) for h in required_headers if h}
    if not required:
        return 1
    
    for r in range(1, min(ws.max_row + 1, scan_rows)):
        row_vals = []
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val:
                row_vals.append(str(val).strip())
        present = {_normalize(v) for v in row_vals if v}
        if required.issubset(present):
            return r
    return 1


def _convert_doc_to_docx_if_needed(path: Path, enable: bool, scratch_dir: Optional[Path] = None) -> Path:
    """Convert legacy .doc files to .docx using Word COM automation"""
    if path.suffix.lower() != ".doc" or not enable:
        return path

    try:
        import win32com.client
        import pythoncom
        import win32api
    except:
        print(f"[WARN] pywin32 not available; cannot convert .doc: {path}", file=sys.stderr)
        return path

    target_dir = scratch_dir or Path(tempfile.gettempdir())
    target_dir.mkdir(parents=True, exist_ok=True)
    
    # Create unique filename to avoid conflicts
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    unique_id = hashlib.md5(str(path).encode()).hexdigest()[:8]
    out_file = target_dir / f"{path.stem}_{timestamp}_{unique_id}.docx"
    
    # Clean up any existing file
    if out_file.exists():
        try:
            out_file.unlink()
            print(f"[INFO] Removed existing file: {out_file}")
        except:
            # Create alternative name
            counter = 1
            while out_file.exists():
                out_file = target_dir / f"{path.stem}_{timestamp}_{unique_id}_{counter}.docx"
                counter += 1

    pythoncom.CoInitialize()
    word = None
    doc = None
    
    try:
        # Kill any zombie Word processes first (optional, use with caution)
        try:
            import subprocess
            # Check if Word is running
            result = subprocess.run(['tasklist'], capture_output=True, text=True)
            if 'WINWORD.EXE' in result.stdout:
                print("[INFO] Found existing Word process, attempting graceful close...")
                # Don't force kill, just note it exists
        except:
            pass
        
        # Create Word application
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        word.AutomationSecurity = 1  # msoAutomationSecurityLow
        
        for attempt in range(3):
            try:
                print(f"[INFO] Attempt {attempt+1} to convert {path.name}")
                
                # Ensure the input file exists and is accessible
                if not path.exists():
                    print(f"[ERROR] Input file does not exist: {path}")
                    return path
                
                # Get absolute path
                input_path = str(path.resolve())
                output_path = str(out_file.resolve())
                
                # Open the document
                doc = word.Documents.Open(
                    input_path,
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    PasswordDocument='',
                    PasswordTemplate='',
                    Revert=False,
                    WritePasswordDocument='',
                    WritePasswordTemplate='',
                    Format=0,  # wdOpenFormatAuto
                    Visible=False
                )
                
                # Wait a moment for document to fully load
                time.sleep(1)
                
                # Try different save methods
                try:
                    # Method 1: SaveAs2 (newer method)
                    doc.SaveAs2(
                        output_path, 
                        FileFormat=16,  # wdFormatDocumentDefault (docx)
                        LockComments=False,
                        Password='',
                        AddToRecentFiles=False,
                        WritePassword='',
                        ReadOnlyRecommended=False,
                        EmbedTrueTypeFonts=False,
                        SaveNativePictureFormat=False,
                        SaveFormsData=False,
                        SaveAsAOCELetter=False,
                        CompatibilityMode=15  # Word 2013 mode
                    )
                except Exception as e1:
                    print(f"[WARN] SaveAs2 failed: {e1}, trying SaveAs...")
                    
                    # Method 2: SaveAs (older method)
                    try:
                        doc.SaveAs(
                            output_path,
                            FileFormat=16  # wdFormatDocumentDefault
                        )
                    except Exception as e2:
                        print(f"[WARN] SaveAs also failed: {e2}, trying alternative format...")
                        
                        # Method 3: Try with XML format first, then convert
                        temp_xml = output_path.replace('.docx', '_temp.xml')
                        doc.SaveAs2(
                            temp_xml,
                            FileFormat=11  # wdFormatXML
                        )
                        doc.Close(False)
                        doc = word.Documents.Open(temp_xml)
                        doc.SaveAs2(output_path, FileFormat=16)
                        try:
                            Path(temp_xml).unlink()
                        except:
                            pass
                
                print(f"[SUCCESS] Converted {path.name} → {out_file.name}")
                
                # Close document
                doc.Close(False)
                doc = None
                
                # Verify the output file was created
                if out_file.exists() and out_file.stat().st_size > 0:
                    return out_file
                else:
                    print(f"[ERROR] Output file not created or is empty")
                    if attempt < 2:
                        time.sleep(2)
                        continue
                    
            except Exception as e:
                print(f"[WARN] Attempt {attempt+1} failed: {str(e)[:100]}")
                
                # Clean up document
                if doc:
                    try:
                        doc.Close(False)
                    except:
                        pass
                    doc = None
                
                # Try alternative name for next attempt
                if attempt < 2:
                    out_file = target_dir / f"{path.stem}_{timestamp}_{unique_id}_v{attempt+2}.docx"
                    print(f"[INFO] Will retry with: {out_file.name}")
                    time.sleep(2)
        
        # All attempts failed - as last resort, try direct copy and rename
        print(f"[WARN] All conversion attempts failed for {path.name}")
        print("[INFO] Attempting workaround: copy and rename...")
        
        try:
            # Sometimes .doc files are actually .docx with wrong extension
            test_docx = target_dir / f"{path.stem}_test.docx"
            shutil.copy2(path, test_docx)
            
            # Try to open it as docx to verify
            from docx import Document
            try:
                test_doc = Document(str(test_docx))
                print(f"[SUCCESS] File is actually a .docx, using renamed copy")
                return test_docx
            except:
                test_docx.unlink()
                print(f"[ERROR] File is truly a .doc format, cannot convert")
        except Exception as e:
            print(f"[ERROR] Workaround also failed: {e}")
        
        return path
        
    except Exception as e:
        print(f"[ERROR] Failed to initialize Word: {e}")
        return path
        
    finally:
        # Cleanup
        if doc:
            try:
                doc.Close(False)
            except:
                pass
        
        if word:
            try:
                # Close all documents
                for doc in word.Documents:
                    try:
                        doc.Close(False)
                    except:
                        pass
                word.Quit()
            except:
                pass
        
        try:
            pythoncom.CoUninitialize()
        except:
            pass


def _add_images_to_notes_separate(ws, images: List[Path], col_idx: int, row_idx: int, start_offset: int = 30) -> int:
    """Add multiple images as SEPARATE items in Notes column"""
    current_offset = start_offset
    max_height = 0
    
    for img_path in images:
        try:
            xl_img = XLImage(str(img_path))
            
            # Load and resize image for clarity
            with PILImage.open(img_path) as pil_img:
                # Trim whitespace first
                pil_img = _trim_whitespace(pil_img, tol=30, margin=5)
                w, h = pil_img.size
                
                # Larger size for better readability
                max_w, max_h = 500, 400
                scale = min(max_w / w, max_h / h, 1.5)
                new_w = int(w * scale)
                new_h = int(h * scale)
                
                xl_img.width, xl_img.height = new_w, new_h
            
            # Position image with spacing
            marker = AnchorMarker(
                col=col_idx - 1,
                colOff=pixels_to_EMU(10),
                row=row_idx - 1,
                rowOff=pixels_to_EMU(current_offset),
            )
            
            size = XDRPositiveSize2D(
                cx=pixels_to_EMU(xl_img.width),
                cy=pixels_to_EMU(xl_img.height)
            )
            
            xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
            ws.add_image(xl_img)
            
            # Update offset for next image with spacing
            current_offset += xl_img.height + 30
            max_height = max(max_height, current_offset)
            
        except Exception as e:
            print(f"[ERROR] Failed to add image {img_path}: {e}")
    
    return max_height


def _process_single_docx(
    docx_path: Path, template: Path, sheet: str, mapping: Path, out: Path, 
    replace: bool, verbose: bool = False
) -> int:
    """Process a single Word document and write to Excel with OPTIMIZED formatting"""
    
    yaml, _, load_workbook = _lazy_imports()

    # Load mapping configuration
    with open(mapping, "r") as f:
        cfg = yaml.safe_load(f)
    
    excel_specs = cfg.get("excel_columns", [])
    if not excel_specs:
        raise ValueError("No excel_columns defined in mapping")
    
    header_keywords = cfg.get("word_table_header_keywords", [])
    concat_sep = cfg.get("concat_separator", "\n\n")
    forward_fill_columns = cfg.get("forward_fill_columns_in_word", [])

    # Extract Word document data
    image_out_dir = out.parent / "images"
    rows_text, rows_images, row_headers, rows_hyperlinks = _extract_docx_rows(
        docx_path, header_keywords, image_out_dir, forward_fill_columns, verbose
    )

    if not rows_text:
        return 0
    
    embedded_files = _get_embedded_file_relationships(docx_path)

    # Extract embedded files
    extracted_embedded_files = _extract_embedded_files(
       docx_path, out.parent / "embedded_files", embedded_files
    )

    # Load Excel template
    wb = load_workbook(str(template))
    if sheet not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet}' not found")
    ws = wb[sheet]

    # Find headers in Excel
    target_headers = [spec["name"] for spec in excel_specs if "name" in spec]
    header_row = _detect_excel_header_row(ws, target_headers)
    header_map = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(header_row, c).value
        if name:
            header_map[_normalize(str(name).strip())] = c

    # Determine starting row
    if replace:
        if ws.max_row > header_row:
            ws.delete_rows(header_row + 1, ws.max_row - header_row)
        start_row = header_row + 1
    else:
        start_row = ws.max_row + 1

    # OPTIMIZED Column widths from reference code
    column_widths = {
        "BR / FR #": 25,
        "Test Set / Description": 60,
        "Requirement": 120,
        "Notes": 50,
    }

    # Row colors
    gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    rows_written = 0

    # Process each row
    for row_idx, (text_row, img_row, headers, hyperlink_row) in enumerate(
        zip(rows_text, rows_images, row_headers, rows_hyperlinks)
    ):
        word_col_map = {_normalize(h): i for i, h in enumerate(headers)}
        text_splits = {}
        hyperlink_splits = {}
        max_splits = 1

        # Build text splits for each Excel column
        for spec in excel_specs:
            excel_col_name = spec["name"]
            excel_col_idx = header_map.get(_normalize(excel_col_name))
            if not excel_col_idx:
                continue

            value = None
            cell_hyperlinks = []
            from_cols = spec.get("from")

            if from_cols:
                if isinstance(from_cols, list):
                    parts = []
                    all_links = []
                    for col_name in from_cols:
                        word_idx = word_col_map.get(_normalize(col_name))
                        if word_idx is not None and word_idx < len(text_row):
                            parts.append(text_row[word_idx])
                            if word_idx < len(hyperlink_row):
                                all_links.extend(hyperlink_row[word_idx])
                    value = concat_sep.join(p for p in parts if p)
                    cell_hyperlinks = all_links
                else:
                    # Single column mapping - ensure correct mapping
                    word_idx = word_col_map.get(_normalize(from_cols))
                    if word_idx is not None and word_idx < len(text_row):
                        value = text_row[word_idx]
                        if word_idx < len(hyperlink_row):
                            cell_hyperlinks = hyperlink_row[word_idx]
                    # Debug to verify mapping
                    if verbose and excel_col_name in ["Test Set / Description", "Requirement"]:
                        vprint(verbose, f"[MAPPING] Excel '{excel_col_name}' <- Word '{from_cols}' (idx {word_idx})")

            if not value:
                value = spec.get("default", "")

            value = _collapse_blank_lines(value)
            splits = _split_text_content(value, max_lines=15)
            text_splits[excel_col_name] = splits
            hyperlink_splits[excel_col_name] = [cell_hyperlinks if i == 0 else [] for i in range(len(splits))]
            max_splits = max(max_splits, len(splits))

        # Get table images for Requirement column
        req_col_idx = header_map.get(_normalize("Requirement"))
        req_word_col = None
        for spec in excel_specs:
            if spec["name"] == "Requirement":
                from_col = spec.get("from")
                if from_col:
                    req_word_col = word_col_map.get(_normalize(from_col))

        table_images_to_add = []
        if req_col_idx and req_word_col is not None and req_word_col < len(img_row):
            table_images_to_add = img_row[req_word_col].get("tables", [])

        # Calculate total rows needed including proper image distribution
        all_embedded_imgs = []
        for col_imgs in img_row:
            all_embedded_imgs.extend(col_imgs.get("embedded", []))
        all_embedded_imgs = _dedup_images(all_embedded_imgs)
        
        images_per_row = 3  # Show 3 images per row
        image_rows_needed = math.ceil(len(all_embedded_imgs) / images_per_row) if all_embedded_imgs else 0
        
        # Total rows is the maximum of text splits, table images, or image rows needed
        total_rows_needed = max(max_splits, len(table_images_to_add), image_rows_needed, 1)
        
        print(f"[DEBUG] Row needs: text_splits={max_splits}, table_imgs={len(table_images_to_add)}, image_rows={image_rows_needed} -> total={total_rows_needed}")

        # Collect and organize all file items
        all_file_items = []
        excel_files = []
        pdf_files = []
        other_files = []
        
        # Collect ALL hyperlinks from ALL columns
        for col_i, links in enumerate(hyperlink_row):
            for hl in links:
                file_path = extracted_embedded_files.get(hl.rel_id)
                
                # Handle both embedded and network files
                if file_path or 'network' in hl.object_type:
                    file_info = embedded_files.get(hl.rel_id, {})
                    
                    # Get CLEAN filename - not huge text blob!
                    clean_name = None
                    
                    # Priority 1: Use display_text if short and meaningful
                    if 'display_text' in file_info:
                        dt = file_info['display_text'].strip()
                        if dt and len(dt) < 80 and not dt.startswith('EMBED'):
                            clean_name = dt
                    
                    # Priority 2: Use extracted clean_filename
                    if not clean_name:
                        clean_name = file_info.get('clean_filename', file_path.name if file_path else 'Document')
                    
                    # Clean up the name
                    clean_name = re.sub(r'[<>:"/\\|?*]', '_', clean_name)
                    
                    file_item = {
                        'file_path': file_path,
                        'file_name': clean_name,
                        'clean_filename': clean_name,
                        'rel_id': hl.rel_id,
                        'object_type': hl.object_type,
                        'url': hl.url
                    }
                    
                    # Sort by type
                    if 'excel' in hl.object_type.lower() or 'excel' in clean_name.lower():
                        excel_files.append(file_item)
                    elif 'pdf' in hl.object_type.lower() or 'pdf' in clean_name.lower():
                        pdf_files.append(file_item)
                    else:
                        other_files.append(file_item)
        
        # Sort each category by name
        excel_files.sort(key=lambda x: x['clean_filename'])
        pdf_files.sort(key=lambda x: x['clean_filename'])
        other_files.sort(key=lambda x: x['clean_filename'])
        
        # Combine in order: Excel files first, then PDFs, then others
        all_file_items = excel_files + pdf_files + other_files
        
        print(f"[DEBUG] Found {len(all_file_items)} files total: {len(excel_files)} Excel, {len(pdf_files)} PDFs, {len(other_files)} others")

        # Write rows
        for split_idx in range(total_rows_needed):
            excel_row = start_row + rows_written
            is_continuation = split_idx > 0
            tallest_img_px = 0
            
            # Write text values (PREVENT BR duplication completely)
            for spec in excel_specs:
                excel_col_name = spec["name"]
                excel_col_idx = header_map.get(_normalize(excel_col_name))
                if not excel_col_idx:
                    continue

                # Check if this is BR/FR column - handle all variations
                is_br_column = any(br in _normalize(excel_col_name) for br in ['br', 'fr', 'br/fr', 'br / fr', 'br #', 'fr #'])
                
                # ONLY write BR/FR value in the FIRST row (split_idx == 0)
                if is_br_column:
                    if split_idx == 0:
                        # Only write BR value in first row
                        splits = text_splits.get(excel_col_name, [""])
                        value = splits[0] if splits else ""
                        ws.cell(excel_row, excel_col_idx).value = value
                    else:
                        # Leave completely empty for all continuation rows
                        ws.cell(excel_row, excel_col_idx).value = ""
                    continue
                    
                # For all other columns, write the appropriate split
                splits = text_splits.get(excel_col_name, [""])
                
                if split_idx < len(splits):
                    value = splits[split_idx]
                else:
                    value = ""

                ws.cell(excel_row, excel_col_idx).value = value

            # Add table images to Requirement column
            table_img_height = 0
            if req_col_idx and split_idx < len(table_images_to_add):
                req_text = text_splits.get("Requirement", [""])[split_idx] if split_idx < len(text_splits.get("Requirement", [])) else ""
                text_lines = _lines_needed(req_text, column_widths.get("Requirement", 100))
                text_offset = max(text_lines * 15 + 20, 35)
                
                try:
                    img_path = table_images_to_add[split_idx]
                    xl_img = XLImage(str(img_path))
                    with PILImage.open(img_path) as pil_img:
                        pil_img = _trim_whitespace(pil_img, tol=20, margin=5)
                        w, h = pil_img.size
                        max_w, max_h = 750, 900
                        scale = min(max_w / w, max_h / h, 1.5)
                        resized = pil_img.resize((int(w * scale), int(h * scale)), RESAMPLE)
                        xl_img.width, xl_img.height = resized.size
                        
                    # Position image BELOW text
                    marker = AnchorMarker(
                        col=req_col_idx - 1,
                        colOff=pixels_to_EMU(10),
                        row=excel_row - 1,
                        rowOff=pixels_to_EMU(text_offset),
                    )
                    
                    size = XDRPositiveSize2D(
                        cx=pixels_to_EMU(xl_img.width),
                        cy=pixels_to_EMU(xl_img.height)
                    )
                    
                    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
                    ws.add_image(xl_img)
                    
                    table_img_height = text_offset + xl_img.height + 15
                    tallest_img_px = max(tallest_img_px, table_img_height)
                    
                except Exception as e:
                    print(f"[ERROR] Failed to add table image: {e}")
                    table_img_height = text_offset

            # Notes column - Handle BOTH regular images AND file hyperlinks
            notes_col_idx = header_map.get(_normalize("Notes"))
            notes_height = 0
            
            if notes_col_idx:
                # ========================================
                # PART 1: Add regular embedded images (KEEP CURRENT SIZE)
                # ========================================
                if split_idx == 0:  # Only collect once
                    all_embedded_imgs = []
                    for col_imgs in img_row:
                        all_embedded_imgs.extend(col_imgs.get("embedded", []))
                    all_embedded_imgs = _dedup_images(all_embedded_imgs)
                    row_embedded_images = all_embedded_imgs
                else:
                    all_embedded_imgs = []
                    for col_imgs in img_row:
                        all_embedded_imgs.extend(col_imgs.get("embedded", []))
                    all_embedded_imgs = _dedup_images(all_embedded_imgs)
                    row_embedded_images = all_embedded_imgs
                
                # Distribute regular images - 3 images per row (KEEP CURRENT SIZE - 350x250)
                images_per_row = 3
                
                if row_embedded_images:
                    start_idx = split_idx * images_per_row
                    end_idx = min(start_idx + images_per_row, len(row_embedded_images))
                    
                    if start_idx < len(row_embedded_images):
                        current_row_images = row_embedded_images[start_idx:end_idx]
                        
                        # Add each regular image - KEEP CURRENT SIZING
                        current_offset = 30
                        for img_path in current_row_images:
                            try:
                                xl_img = XLImage(str(img_path))
                                
                                with PILImage.open(img_path) as pil_img:
                                    pil_img = _trim_whitespace(pil_img, tol=30, margin=5)
                                    w, h = pil_img.size
                                    
                                    # KEEP CURRENT SIZE for regular images
                                    max_w, max_h = 350, 250
                                    scale = min(max_w / w, max_h / h, 1.2)
                                    new_w = int(w * scale)
                                    new_h = int(h * scale)
                                    
                                    xl_img.width, xl_img.height = new_w, new_h
                                
                                # Position this specific image
                                marker = AnchorMarker(
                                    col=notes_col_idx - 1,
                                    colOff=pixels_to_EMU(10),
                                    row=excel_row - 1,
                                    rowOff=pixels_to_EMU(current_offset),
                                )
                                
                                size = XDRPositiveSize2D(
                                    cx=pixels_to_EMU(xl_img.width),
                                    cy=pixels_to_EMU(xl_img.height)
                                )
                                
                                xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
                                ws.add_image(xl_img)
                                
                                # Update offset for next image
                                current_offset += xl_img.height + 24
                                notes_height = max(notes_height, current_offset)
                                
                            except Exception as e:
                                print(f"[ERROR] Failed to add image: {e}")
                        
                        tallest_img_px = max(tallest_img_px, notes_height)
                
                # ========================================
                # PART 2: Add file hyperlinks with icons (NEW - SMALLER ICONS!)
                # ========================================
                if all_file_items:
                    has_continuations = total_rows_needed > 1
                    
                    # Calculate where to start file links (after images)
                    file_offset = max(notes_height, 30)
                    
                    if not has_continuations:
                        # No continuations - all files go as separate rows
                        if split_idx == 0:
                            for i, file_item in enumerate(all_file_items):
                                target_row = excel_row + i
                                
                                if target_row > excel_row and target_row > ws.max_row:
                                    ws.cell(target_row, 1).value = None
                                
                                # CLEAN filename only!
                                clean_name = file_item.get('clean_filename', file_item['file_name'])
                                
                                # Truncate very long names
                                if len(clean_name) > 50:
                                    name_parts = clean_name.rsplit('.', 1)
                                    if len(name_parts) == 2:
                                        clean_name = name_parts[0][:45] + '...' + name_parts[1]
                                    else:
                                        clean_name = clean_name[:50] + '...'
                                
                                display_name = clean_name if i == 0 else f"  {clean_name}"
                                
                                # Create hyperlink
                                file_path = file_item.get('file_path')
                                if file_path and file_path.exists():
                                    file_url = str(file_path.absolute()).replace('\\', '/')
                                    ws.cell(target_row, notes_col_idx).value = f'=HYPERLINK("file:///{file_url}","{display_name}")'
                                    ws.cell(target_row, notes_col_idx).font = Font(size=9, color="0563C1", underline="single")
                                else:
                                    ws.cell(target_row, notes_col_idx).value = display_name
                                    ws.cell(target_row, notes_col_idx).font = Font(size=9)
                                
                                # Apply formatting
                                row_color = gray_fill if (rows_written + i) % 2 == 0 else white_fill
                                ws.cell(target_row, notes_col_idx).fill = row_color
                                ws.cell(target_row, notes_col_idx).alignment = Alignment(wrap_text=True, vertical="top", indent=(1 if i > 0 else 0))
                                
                                if i > 0:
                                    ws.row_dimensions[target_row].height = 18  # Smaller for file rows
                                    for col_idx in header_map.values():
                                        if col_idx != notes_col_idx:
                                            ws.cell(target_row, col_idx).fill = row_color
                                    rows_written += 1
                    else:
                        # Has continuations - distribute files across continuation rows
                        if split_idx < len(all_file_items):
                            file_item = all_file_items[split_idx]
                            clean_name = file_item.get('clean_filename', file_item['file_name'])
                            
                            # Truncate long names
                            if len(clean_name) > 50:
                                name_parts = clean_name.rsplit('.', 1)
                                if len(name_parts) == 2:
                                    clean_name = name_parts[0][:45] + '...' + name_parts[1]
                                else:
                                    clean_name = clean_name[:50] + '...'
                            
                            # Add file as TEXT below images (using offset)
                            file_path = file_item.get('file_path')
                            if file_path and file_path.exists():
                                file_url = str(file_path.absolute()).replace('\\', '/')
                                
                                # Get current cell value (might have images already)
                                current_val = ws.cell(excel_row, notes_col_idx).value or ""
                                
                                # Append hyperlink formula
                                ws.cell(excel_row, notes_col_idx).value = f'=HYPERLINK("file:///{file_url}","{clean_name}")'
                                ws.cell(excel_row, notes_col_idx).font = Font(size=9, color="0563C1", underline="single")
                            else:
                                ws.cell(excel_row, notes_col_idx).value = clean_name
                                ws.cell(excel_row, notes_col_idx).font = Font(size=9)
                        
                        # Add remaining files as extra rows
                        if split_idx == total_rows_needed - 1 and len(all_file_items) > total_rows_needed:
                            remaining_files = all_file_items[total_rows_needed:]
                            print(f"[INFO] Adding {len(remaining_files)} extra rows for overflow files")
                            
                            for i, file_item in enumerate(remaining_files):
                                extra_row = excel_row + i + 1
                                
                                if extra_row > ws.max_row:
                                    ws.cell(extra_row, 1).value = None
                                
                                clean_name = file_item.get('clean_filename', file_item['file_name'])
                                
                                # Truncate long names
                                if len(clean_name) > 50:
                                    name_parts = clean_name.rsplit('.', 1)
                                    if len(name_parts) == 2:
                                        clean_name = name_parts[0][:45] + '...' + name_parts[1]
                                    else:
                                        clean_name = clean_name[:50] + '...'
                                
                                display_name = f"  {clean_name}"
                                
                                file_path = file_item.get('file_path')
                                if file_path and file_path.exists():
                                    file_url = str(file_path.absolute()).replace('\\', '/')
                                    ws.cell(extra_row, notes_col_idx).value = f'=HYPERLINK("file:///{file_url}","{display_name}")'
                                    ws.cell(extra_row, notes_col_idx).font = Font(size=9, color="0563C1", underline="single")
                                else:
                                    ws.cell(extra_row, notes_col_idx).value = display_name
                                    ws.cell(extra_row, notes_col_idx).font = Font(size=9)
                                
                                # Apply formatting
                                row_color = gray_fill if (rows_written + i + 1) % 2 == 0 else white_fill
                                for col_idx in header_map.values():
                                    ws.cell(extra_row, col_idx).fill = row_color
                                ws.cell(extra_row, notes_col_idx).alignment = Alignment(wrap_text=True, vertical="top", indent=1)
                                ws.row_dimensions[extra_row].height = 18  # Smaller for file link rows
                                
                                print(f"[DEBUG] Added overflow file in row {extra_row}: {clean_name}")
                                rows_written += 1

            # Apply row color
            row_color_index = rows_written % 2
            fill_color = gray_fill if row_color_index == 0 else white_fill
            for col_idx in header_map.values():
                ws.cell(excel_row, col_idx).fill = fill_color

            # Row height adjustment
            text_height = 25
            
            # Calculate text-based height
            for spec in excel_specs:
                col_name = spec["name"]
                col_idx = header_map.get(_normalize(col_name))
                if col_idx and split_idx < len(text_splits.get(col_name, [])):
                    text_val = text_splits[col_name][split_idx]
                    if text_val:
                        col_width = column_widths.get(col_name, 50)
                        needed_lines = _lines_needed(text_val, col_width)
                        text_height = max(text_height, needed_lines * 15 + 10)

            # Consider all image heights
            if table_img_height > 0:
                img_height = _pixels_to_row_height(table_img_height)
                final_height = max(text_height, img_height)
            elif notes_height > 0:
                img_height = _pixels_to_row_height(notes_height)
                final_height = max(text_height, img_height)
            else:
                final_height = text_height
            
            # Set final row height with proper constraints
            ws.row_dimensions[excel_row].height = min(max(final_height, 30), 600)

            rows_written += 1

    # Apply column formatting
    wrap_align = Alignment(wrap_text=True, vertical="top")
    for col_name, width in column_widths.items():
        col_idx = header_map.get(_normalize(col_name))
        if col_idx:
            ws.column_dimensions[get_column_letter(col_idx)].width = width
            for row in range(start_row, start_row + rows_written):
                ws.cell(row, col_idx).alignment = wrap_align

    # Save workbook
    wb.save(str(out))
    print(f"[SUCCESS] Processed {docx_path}: {rows_written} rows written to {out}")
    return rows_written


def main():
    parser = argparse.ArgumentParser(description="Extract Word tables to Excel with images and hyperlinks")
    parser.add_argument("--input-dir", type=Path, required=True, help="Directory with Word files")
    parser.add_argument("--template", type=Path, required=True, help="Excel template file")
    parser.add_argument("--sheet", type=str, required=True, help="Target sheet name")
    parser.add_argument("--mapping", type=Path, required=True, help="YAML mapping file")
    parser.add_argument("--out", type=Path, required=True, help="Output Excel file")
    parser.add_argument("--replace", action="store_true", help="Replace existing data")
    parser.add_argument("--split", action="store_true", help="Create separate output per document")
    parser.add_argument("--verbose", action="store_true", help="Enable verbose debug output")
    parser.add_argument("--convert-doc", action="store_true", help="Convert .doc to .docx using Word COM")
    parser.add_argument("--scratch-dir", type=Path, help="Local folder for .doc conversion")
    
    args = parser.parse_args()
    
    if not args.input_dir.is_dir():
        print(f"[ERROR] Not a directory: {args.input_dir}", file=sys.stderr)
        sys.exit(1)
    
    # Find Word documents
    word_files = [
        f for f in args.input_dir.iterdir()
        if f.suffix.lower() in (".docx", ".doc") and not f.name.startswith("~$")
    ]
    
    if not word_files:
        print(f"[WARN] No Word documents found in {args.input_dir}", file=sys.stderr)
        return
    
    print(f"[INFO] Found {len(word_files)} Word document(s) to process")
    
    total_rows = 0
    
    if args.split:
        # Process each document into separate Excel files
        for doc_file in word_files:
            doc_file = _convert_doc_to_docx_if_needed(doc_file, args.convert_doc, args.scratch_dir)
            if doc_file.suffix.lower() == ".doc":
                continue
            
            output_file = args.out.parent / f"{args.out.stem}_{doc_file.stem}{args.out.suffix}"
            shutil.copy2(args.template, output_file)
            
            rows = _process_single_docx(
                doc_file, output_file, args.sheet, args.mapping, output_file,
                replace=True, verbose=args.verbose
            )
            total_rows += rows
    else:
        # Process all documents into single Excel file
        shutil.copy2(args.template, args.out)
        
        for i, doc_file in enumerate(word_files):
            doc_file = _convert_doc_to_docx_if_needed(doc_file, args.convert_doc, args.scratch_dir)
            if doc_file.suffix.lower() == ".doc":
                continue
            
            rows = _process_single_docx(
                doc_file, args.out, args.sheet, args.mapping, args.out,
                replace=(args.replace and i == 0), verbose=args.verbose
            )
            total_rows += rows
    
    print(f"[DONE] Total rows processed: {total_rows}")


if __name__ == "__main__":
    main()