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
import subprocess
try:
    RESAMPLE = PILImage.Resampling.LANCZOS  # Pillow ≥ 10
except AttributeError:
    RESAMPLE = PILImage.LANCZOS 
from PIL import ImageChops
from pathlib import Path
from openpyxl.styles import Alignment, PatternFill  # Added PatternFill for row colors
from docx.oxml.ns import qn
import hashlib
from docx.text.paragraph import Paragraph
import time

# NEW IMPORTS FOR HYPERLINK SUPPORT
from openpyxl.worksheet.hyperlink import Hyperlink
import zipfile
import xml.etree.ElementTree as ET
import win32com.client as win32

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
    if verbose:
        print(*a, **kw)


# NEW CLASS FOR HYPERLINK INFORMATION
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


def _make_images_clickable_with_com(excel_file: Path, sheet_name: str, image_links: Dict[Tuple[int, int], List[Tuple[str, str]]]):
    """
    Use Excel COM automation to attach hyperlinks directly to inserted images.
    Args:
        excel_file (Path): Excel file path.
        sheet_name (str): Target sheet.
        image_links (dict): {(row, col): [(image_path, link_target), ...]}
    """
    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False  # change to True for debugging
    wb = excel.Workbooks.Open(str(excel_file.resolve()))
    ws = wb.Sheets(sheet_name)

    for (row, col), imgs in image_links.items():
        cell = ws.Cells(row, col)
        left, top = cell.Left, cell.Top
        for img_path, link_target in imgs:
            try:
                # Insert image
                pic = ws.Pictures().Insert(str(Path(img_path).resolve()))
                pic.Left = left
                pic.Top = top
                pic.ShapeRange.LockAspectRatio = True
                pic.Width = 40
                pic.Height = 40

                # Add hyperlink to the picture
                ws.Hyperlinks.Add(Anchor=pic, Address=str(Path(link_target).resolve()))

                print(f"[COM] Clickable image: {img_path} -> {link_target} at ({row}, {col})")
                top += 50  # stack vertically
            except Exception as e:
                print(f"[COM] Failed for {img_path}: {e}")

    wb.Save()
    wb.Close(SaveChanges=True)
    excel.Quit()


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


def _trim_whitespace(img: PILImage.Image, bg_color=(255, 255, 255), tol: int = 30, margin: int = 3) -> PILImage.Image:
    """
    Aggressively crop away near-white borders with tolerance and margin.
    - tol: higher = more aggressive trimming
    - margin: small padding left after trimming
    """
    img = img.convert("RGB")
    bg = PILImage.new("RGB", img.size, bg_color)
    diff = ImageChops.difference(img, bg).convert("L")

    # Boost contrast of diff to catch faint whites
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


def _pixels_to_row_height(pixels: int) -> float:
    """Convert image pixel height to approximate Excel row height."""
    return pixels / 0.75 / 1.4  # ~12 px per pt, Excel row height ≈ pt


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


# NEW FUNCTION: Extract embedded file relationships
def _get_embedded_file_relationships(docx_path: Path) -> Dict[str, Dict]:
    """Extract embedded file relationships from Word document"""
    relationships = {}
    
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            try:
                rels_xml = docx_zip.read('word/_rels/document.xml.rels')
                root = ET.fromstring(rels_xml)
                
                for rel in root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    rel_id = rel.get('Id')
                    target = rel.get('Target')
                    rel_type = rel.get('Type')
                    
                    # Look for embedded files (packages)
                    if target and ('embedding' in target.lower() or 'package' in rel_type.lower()):
                        relationships[rel_id] = {
                            'target': target,
                            'type': rel_type,
                            'filename': target.split('/')[-1] if '/' in target else target,
                            'is_excel': target.lower().endswith('.xlsx') or target.lower().endswith('.xls')
                        }
                        print(f"[INFO] Found embedded file: {rel_id} -> {target}")
                        
            except Exception as e:
                print(f"[WARN] Error reading embedded file relationships: {e}")
                
    except Exception as e:
        print(f"[WARN] Error opening docx file for relationships: {e}")
    
    return relationships


def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
    """
    Extract embedded files from Word docx to output_dir.
    Returns a mapping: rel_id -> saved file path.
    """
    extracted = {}
    output_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(docx_path, 'r') as docx_zip:
        for rel_id, info in embedded_files.items():
            target = info['target']
            if target.startswith('../'):
                target = target.replace('../', '')
            file_path = f'word/{target}'
            try:
                file_bytes = docx_zip.read(file_path)
                save_path = output_dir / info['filename']
                with open(save_path, 'wb') as f:
                    f.write(file_bytes)
                extracted[rel_id] = save_path
            except Exception as e:
                print(f"[WARN] Could not extract embedded file {file_path}: {e}")
    return extracted


# NEW FUNCTION: Extract hyperlinks from cell
def _extract_cell_hyperlinks(cell, embedded_files: Dict) -> List[HyperlinkInfo]:
    """Extract hyperlinks from a Word document cell, including embedded files"""
    hyperlinks = []
    
    try:
        tc = cell._tc
        
        # 1. Look for traditional hyperlinks
        for hyperlink_elem in tc.findall(".//w:hyperlink", NS):
            link_info = HyperlinkInfo()
            link_info.object_type = "hyperlink"
            
            # Get relationship ID
            rel_id = hyperlink_elem.get(qn("r:id"))
            if rel_id:
                link_info.rel_id = rel_id
            
            # Get anchor (internal reference)
            anchor = hyperlink_elem.get(qn("w:anchor"))
            if anchor:
                link_info.url = f"#{anchor}"
            
            # Get tooltip
            tooltip = hyperlink_elem.get(qn("w:tooltip"))
            if tooltip:
                link_info.tooltip = tooltip
            
            # Extract text
            text_elements = hyperlink_elem.findall(".//w:t", NS)
            text_parts = [t.text for t in text_elements if t.text]
            link_info.text = "".join(text_parts)
            
            if link_info.text or link_info.url:
                hyperlinks.append(link_info)
        
        # 2. Look for embedded objects (like Excel files)
        for obj_elem in tc.findall(".//w:object", NS):
            for ole_obj in obj_elem.findall(".//o:OLEObject", NS):
                rel_id = ole_obj.get(qn("r:id"))
                if rel_id and rel_id in embedded_files:
                    file_info = embedded_files[rel_id]
                    
                    link_info = HyperlinkInfo()
                    link_info.object_type = "embedded_file"
                    link_info.rel_id = rel_id
                    link_info.text = file_info['filename']
                    link_info.url = f"embedded://{file_info['filename']}"
                    link_info.tooltip = f"Embedded file: {file_info['filename']}"
                    
                    hyperlinks.append(link_info)
                    print(f"[INFO] Found embedded file reference: {file_info['filename']}")
        
        # 3. Look for drawings that might reference embedded files
        for drawing in tc.findall(".//w:drawing", NS):
            for inline in drawing.findall(".//wp:inline", NS):
                for docpr in inline.findall(".//wp:docPr", NS):
                    name = docpr.get('name', '')
                    if any(ext in name.lower() for ext in ['.xlsx', '.xls', '.docx', '.pdf']):
                        link_info = HyperlinkInfo()
                        link_info.object_type = "embedded_drawing"
                        link_info.text = name
                        link_info.url = f"embedded://{name}"
                        link_info.tooltip = f"Embedded file reference: {name}"
                        hyperlinks.append(link_info)
                        print(f"[INFO] Found drawing with file reference: {name}")
        
    except Exception as e:
        print(f"[WARN] Failed to extract hyperlinks from cell: {e}")
    
    return hyperlinks


# NEW FUNCTION: Add hyperlinks to Excel cells
def _add_hyperlinks_to_excel_cell(ws, row: int, col: int, text: str, hyperlinks: List[HyperlinkInfo], embedded_files: Dict, extracted_embedded_files: Dict):
    cell = ws.cell(row, col)
    cell.value = text

    if not hyperlinks:
        return

    try:
        primary_link = None
        link_comments = []
        for hl in hyperlinks:
            if hl.object_type == "embedded_file":
                # Try to hyperlink to the extracted file if possible
                file_path = extracted_embedded_files.get(hl.rel_id)
                if file_path:
                    cell.hyperlink = f"file:///{file_path.absolute()}"
                    cell.style = "Hyperlink"
                    from openpyxl.comments import Comment
                    comment_text = f"📎 Embedded File: {hl.text}\nDouble-click or Ctrl+Click to open the file."
                    cell.comment = Comment(comment_text, "System")
                    print(f"[INFO] Added hyperlink to embedded file: {file_path}")
                else:
                    link_comments.append(f"📎 {hl.text}: {hl.tooltip}")
            elif hl.object_type == "hyperlink" and hl.url:
                if hl.url.startswith('http'):
                    primary_link = hl
                elif hl.url.startswith('#'):
                    link_comments.append(f"🔗 {hl.text}: Internal reference ({hl.url})")
            elif hl.object_type == "embedded_drawing":
                link_comments.append(f"🖼️ {hl.text}: {hl.tooltip}")

        if primary_link and primary_link.url.startswith('http'):
            cell.hyperlink = primary_link.url
            cell.style = "Hyperlink"

        if link_comments:
            from openpyxl.comments import Comment
            cell.comment = Comment("Additional links:\n" + "\n".join(link_comments), "System")
    except Exception as e:
        print(f"[ERROR] Failed to add hyperlinks to Excel cell ({row}, {col}): {e}")


def _render_table_to_image_split(
    cells_text: List[List[str]],
    out_path: Path,
    max_rows_per_image: int = 5,
    max_w: int = 1200,
    cell_pad: int = 8,
    col_min_w: int = 200,
    row_h_min: int = 25,
) -> List[Path]:
    """Render a table as multiple images if it has more than max_rows_per_image rows"""
    if not cells_text or not cells_text[0]:
        return []

    image_paths = []
    total_rows = len(cells_text)
    header_row = cells_text[0] if cells_text else []

    if total_rows <= max_rows_per_image + 1:
        rendered = _render_single_table_image(cells_text, out_path)
        if rendered:
            image_paths.append(rendered)
    else:
        data_rows = cells_text[1:]

        for part_idx, start_idx in enumerate(
            range(0, len(data_rows), max_rows_per_image)
        ):
            end_idx = min(start_idx + max_rows_per_image, len(data_rows))
            chunk = [header_row] + data_rows[start_idx:end_idx]
            out_file = (
                out_path.parent / f"{out_path.stem}_part{part_idx + 1}{out_path.suffix}"
            )
            rendered = _render_single_table_image(chunk, out_file)
            if rendered:
                image_paths.append(rendered)
                print(f"[INFO] Rendered table part {part_idx + 1} to: {rendered}")

    return image_paths


def _render_single_table_image(
    cells_text: List[List[str]],
    out_path: Path,
    max_w: int = 1200,
    cell_pad: int = 8,
    col_min_w: int = 200,
    row_h_min: int = 25,
) -> Optional[Path]:
    """Render a single table as an image"""
    if not cells_text or not cells_text[0]:
        return None

    try:
        rows = len(cells_text)
        cols = max(len(r) for r in cells_text)

        col_w = max(col_min_w, max_w // max(1, cols))
        img_w = col_w * cols + 1

        try:
            from PIL import ImageFont

            font = ImageFont.truetype("arial.ttf", 11)
        except:
            from PIL import ImageFont

            font = ImageFont.load_default()

        line_h = 20
        row_heights: List[int] = []
        for r in range(rows):
            max_height: int = row_h_min
            for c in range(cols):
                if c < len(cells_text[r]):
                    text = cells_text[r][c]
                    lines = text.count("\n") + 1
                    text_len_lines = len(text) // 40
                    total_lines = max(lines, text_len_lines)
                    max_height = max(max_height, total_lines * line_h + 10)
            row_heights.append(max_height)

        img_h = sum(row_heights) + 1

        img = PILImage.new("RGB", (img_w, img_h), "white")
        draw = ImageDraw.Draw(img)

        y = 0
        for r in range(rows):
            x = 0
            if r == 0:
                fill_color = "#E0E0E0"
            else:
                fill_color = "white" if r % 2 == 1 else "#F5F5F5"

            for c in range(cols):
                draw.rectangle(
                    [x, y, x + col_w, y + row_heights[r]],
                    outline="black",
                    fill=fill_color,
                    width=1,
                )

                if c < len(cells_text[r]):
                    text = cells_text[r][c]
                    wrapped_text = []
                    words = text.split()
                    current_line = ""
                    for word in words:
                        test_line = current_line + " " + word if current_line else word
                        if len(test_line) > 40:
                            if current_line:
                                wrapped_text.append(current_line)
                            current_line = word
                        else:
                            current_line = test_line
                    if current_line:
                        wrapped_text.append(current_line)

                    text_y = y + cell_pad
                    for line in wrapped_text[:5]:
                        draw.text((x + cell_pad, text_y), line, font=font, fill="black")
                        text_y += line_h
                        if text_y > y + row_heights[r] - cell_pad:
                            break

                x += col_w
            y += row_heights[r]

        img.save(out_path, quality=95)
        return out_path
    except Exception as e:
        print(f"[ERROR] Failed to render table: {e}", file=sys.stderr)
        return None


def _extract_nested_tables_as_images(
    cell, image_out_dir: Path, base: str
) -> List[Path]:
    """Extract nested tables from a cell and render as split images if needed"""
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
                row_cells.append(" ".join(texts).strip())
            if row_cells and any(c for c in row_cells):
                rows_text.append(row_cells)
        if rows_text:
            out_file = image_out_dir / f"{base}_nested_tbl{tbl_idx}.png"
            rendered_images = _render_table_to_image_split(
                rows_text, out_file, max_rows_per_image=5
            )
            saved.extend(rendered_images)
            tbl_idx += 1
    return saved


def _extract_cell_images(cell, base_name: str, out_dir: Path) -> List[Path]:
    """Extract all images (modern, legacy, inline, anchored) from a Word cell"""
    out_dir.mkdir(parents=True, exist_ok=True)

    saved = []
    img_idx = 0

    # 1️⃣ Modern images (drawingML)
    for blip in cell._tc.findall(".//a:blip", namespaces=NS):
        rId = blip.get(qn("r:embed"))
        if rId:
            saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
            img_idx += 1

    # 2️⃣ Legacy VML images
    for imagedata in cell._tc.findall(".//v:imagedata", namespaces=NS):
        rId = imagedata.get(qn("r:id"))
        if rId:
            saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
            img_idx += 1

    # 3️⃣ Pictures inside <pic:pic>
    for pic in cell._tc.findall(".//pic:pic", namespaces=NS):
        blip = pic.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
                img_idx += 1

    # 4️⃣ Inline drawings (<wp:inline>)
    for inline in cell._tc.findall(".//wp:inline", namespaces=NS):
        blip = inline.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
                img_idx += 1

    # 5️⃣ Anchored drawings (<wp:anchor>)
    for anchor in cell._tc.findall(".//wp:anchor", namespaces=NS):
        blip = anchor.find(".//a:blip", namespaces=NS)
        if blip is not None:
            rId = blip.get(qn("r:embed"))
            if rId:
                saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
                img_idx += 1

    return saved


def _save_related_image(cell, rId, base_name, out_dir, img_idx):
    """Helper to extract and normalize an image from related parts"""
    saved = []
    try:
        # ✅ FIX: use cell.part instead of cell._tc.part
        part = cell.part.related_parts.get(rId)
        if not part:
            return []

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

        # Convert EMF/WMF → PNG for Excel compatibility
        if ext in [".emf", ".wmf"]:
            png_path = out_dir / f"{base_name}_img{img_idx}.png"
            try:
                img = PILImage.open(out_path)
                img.save(png_path, "PNG")
                saved.append(png_path)
                print(f"[INFO] Converted {ext} to {png_path}")
            except Exception:
                print(f"[WARN] Could not convert {ext}, keeping original {out_path}")
                saved.append(out_path)
        else:
            saved.append(out_path)

        print(f"[INFO] Extracted image: {out_path}")

    except Exception as e:
        print(f"[WARN] Failed to extract image: {e}", file=sys.stderr)

    return saved


_seen_image_hashes = set()


def _image_hash(im: PILImage.Image) -> str:
    """Compute a hash of an image for deduplication"""
    return hashlib.md5(im.tobytes()).hexdigest()


# MODIFIED FUNCTION: Enhanced cell text and images extraction with hyperlinks
def _cell_text_and_images(
    doc, cell, image_out_dir: Path, base: str, embedded_files: Dict = None
) -> Tuple[str, List[Path], List[Path], List[HyperlinkInfo]]:
    """Extract text, bullet points, embedded images, nested tables, AND hyperlinks"""
    tc = cell._tc
    W_P = qn("w:p")
    W_T = qn("w:t")
    W_BR = qn("w:br")
    W_NUMPR = qn("w:numPr")  # numbering properties

    text_parts = []

    for child in tc:
        if child.tag == W_P:  # Paragraph
            para_text = []
            is_bullet = False
            for elem in child.iter():
                if elem.tag == W_T and elem.text:
                    para_text.append(elem.text)
                elif elem.tag == W_BR:
                    para_text.append("\n")
                elif elem.tag == W_NUMPR:  # bullet/numbered list
                    is_bullet = True

            if para_text:
                text = "".join(para_text).strip()
                if is_bullet:
                    text = f"• {text}"  # prefix bullet
                text_parts.append(text)

        elif child.tag == qn("w:tbl"):  # Skip nested table here
            continue

    # Join paragraphs with newlines
    text = "\n".join(text_parts).strip()

    # Extract images + nested tables
    embedded_images = _extract_cell_images(cell, base, image_out_dir)
    table_images = _extract_nested_tables_as_images(cell, image_out_dir, base)
    
    # Extract hyperlinks (NEW)
    hyperlinks = _extract_cell_hyperlinks(cell, embedded_files or {})

    return text, embedded_images, table_images, hyperlinks


# MODIFIED FUNCTION: Enhanced docx rows extraction with hyperlinks
def _extract_docx_rows(
    docx_path: Path,
    header_keywords: List[str],
    image_out_dir: Optional[Path] = None,
    forward_fill_columns: Optional[List[str]] = None,
    verbose: bool = False
) -> Tuple[List[List[str]], List[List[Dict]], List[List[str]], List[List[List["HyperlinkInfo"]]]]:

    """Extract rows from Word document tables WITH hyperlinks"""
    _, Document, _ = _lazy_imports()
    doc = Document(str(docx_path))
    vprint(f"[DEBUG] Found {len(doc.tables)} tables in document")
    if not doc.tables:
        return [], [], [], []

    if image_out_dir is None:
        image_out_dir = docx_path.parent / "images"
    image_out_dir.mkdir(parents=True, exist_ok=True)

    # Get embedded file relationships (NEW)
    embedded_files = _get_embedded_file_relationships(docx_path)
    vprint(f"[DEBUG] Found {len(embedded_files)} embedded files")

    rows_text = []
    rows_images = []
    row_headers = []
    rows_hyperlinks = []  # NEW: hyperlinks for each row

    # Normalize forward-fill list once
    ff_norm = {_normalize(c) for c in (forward_fill_columns or [])}

    for table_idx, table in enumerate(doc.tables):
        vprint(f"[DEBUG] Processing table {table_idx} with {len(table.rows)} rows")
        should_process = False
        table_headers = []

        # Extract headers
        if table.rows:
            header_row = table.rows[0]
            for cell in header_row.cells:
                table_headers.append(cell.text.strip())
            if header_keywords:
                header_norm = {_normalize(h) for h in table_headers}
                required_norm = {_normalize(k) for k in header_keywords}
                if required_norm.issubset(header_norm):
                    should_process = True
            else:
                should_process = True

        if should_process and len(table.rows) > 1:
            prev_row_vals = {}  # store last seen values for forward-fill
            for row_idx in range(1, len(table.rows)):
                row = table.rows[row_idx]
                row_text = []
                row_imgs = []
                row_links = []  # NEW: hyperlinks for this row

                for col_idx, cell in enumerate(row.cells):
                    base = f"t{table_idx}_r{row_idx}_c{col_idx}"
                    
                    # Use enhanced extraction WITH hyperlinks
                    text, embedded_imgs, table_imgs, hyperlinks = _cell_text_and_images(
                        doc, cell, image_out_dir, base, embedded_files
                    )

                    col_name = (
                        table_headers[col_idx]
                        if col_idx < len(table_headers)
                        else f"col{col_idx}"
                    )
                    norm_col = _normalize(col_name)

                    # --- Forward-fill if configured ---
                    if not text.strip() and norm_col in ff_norm:
                        if col_name in prev_row_vals:
                            text = prev_row_vals[col_name]
                            print(
                                f"[FFILL] Row {row_idx}, col '{col_name}' "
                                f"-> filled with '{text}'"
                            )

                    # Remember for next row
                    if text.strip():
                        prev_row_vals[col_name] = text.strip()

                    row_text.append(text)
                    row_imgs.append({"embedded": embedded_imgs, "tables": table_imgs})
                    row_links.append(hyperlinks)  # Store hyperlinks for this cell

                rows_text.append(row_text)
                rows_images.append(row_imgs)
                row_headers.append(table_headers)
                rows_hyperlinks.append(row_links)  # Store hyperlinks for this row

    return rows_text, rows_images, row_headers, rows_hyperlinks


def _detect_excel_header_row(
    ws, required_headers: List[str], scan_rows: int = 50
) -> int:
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


def _convert_doc_to_docx_if_needed(
    path: Path, enable: bool, scratch_dir: Optional[Path] = None
) -> Path:
    """Convert legacy .doc files to .docx using Word COM automation on Windows."""

    if path.suffix.lower() != ".doc":
        return path  # Already .docx or other

    if not enable:
        return path

    try:
        import win32com.client
    except Exception:
        print(f"[WARN] pywin32 not available; cannot convert .doc: {path}", file=sys.stderr)
        return path

    target_dir = scratch_dir or Path(tempfile.gettempdir())
    target_dir.mkdir(parents=True, exist_ok=True)
    out_file = target_dir / f"{path.stem}.docx"

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = True  # 🟢 show Word in case a dialog appears
    doc = None
    try:
        # Retry up to 3 times in case Word rejects the call
        for attempt in range(3):
            try:
                doc = word.Documents.Open(str(path.resolve()), ConfirmConversions=False, ReadOnly=False)
                try:
                    doc.SaveAs2(str(out_file), FileFormat=16)
                except Exception:
                    doc.SaveAs(str(out_file), FileFormat=16)
                print(f"[INFO] Converted {path} → {out_file}")
                return out_file
            except Exception as e:
                print(f"[WARN] Attempt {attempt+1} failed for {path}: {e}")
                time.sleep(2)
            finally:
                if doc:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
                    doc = None
        print(f"[ERROR] Giving up on {path}, could not convert after 3 tries.")
        return path
    finally:
        word.Quit()
        

# MODIFIED FUNCTION: Enhanced single docx processing with hyperlinks
def _process_single_docx(
    docx_path: Path, template: Path, sheet: str, mapping: Path, out: Path, replace: bool, verbose: bool = False
) -> int:
    """Process a single Word document and write to Excel, with embedded images in Notes as clickable icons only."""

    yaml, _, load_workbook = _lazy_imports()

    # Load mapping
    with open(mapping, "r") as f:
        cfg = yaml.safe_load(f)
    excel_specs = cfg.get("excel_columns", [])
    if not excel_specs:
        raise ValueError("No excel_columns defined in mapping")
    header_keywords = cfg.get("word_table_header_keywords", [])
    concat_sep = cfg.get("concat_separator", "\n\n")

    # Extract Word rows WITH hyperlinks
    image_out_dir = out.parent / "images"
    forward_fill_columns = cfg.get("forward_fill_columns_in_word", [])

    rows_text, rows_images, row_headers, rows_hyperlinks = _extract_docx_rows(
        docx_path, header_keywords, image_out_dir, forward_fill_columns, verbose=verbose
    )

    if not rows_text:
        return 0

    # Embedded file links for hyperlinks
    embedded_files = _get_embedded_file_relationships(docx_path)
    extracted_embedded_files = _extract_embedded_files(docx_path, out.parent / "embedded_files", embedded_files)

    # Load Excel template
    wb = load_workbook(str(template))
    if sheet not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet}' not found")
    ws = wb[sheet]

    # Detect headers
    target_headers = [spec["name"] for spec in excel_specs if "name" in spec]
    header_row = _detect_excel_header_row(ws, target_headers)
    header_map = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(header_row, c).value
        if name:
            header_map[_normalize(str(name).strip())] = c

    # If replace, clear old rows
    if replace:
        if ws.max_row > header_row:
            ws.delete_rows(header_row + 1, ws.max_row - header_row)
        start_row = header_row + 1
    else:
        start_row = ws.max_row + 1

    # Column widths/colors
    column_widths = {
        "BR / FR #": 20,
        "Test Set / Description": 55,
        "Requirement": 100,
        "Notes": 40,
    }
    gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    rows_written = 0

    for row_idx, (text_row, img_row, headers, hyperlink_row) in enumerate(
        zip(rows_text, rows_images, row_headers, rows_hyperlinks)
    ):
        word_col_map = {_normalize(h): i for i, h in enumerate(headers)}
        text_splits = {}
        hyperlink_splits = {}
        max_splits = 1

        # Build text splits per Excel column WITH hyperlink tracking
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
                    word_idx = word_col_map.get(_normalize(from_cols))
                    if word_idx is not None and word_idx < len(text_row):
                        value = text_row[word_idx]
                        if word_idx < len(hyperlink_row):
                            cell_hyperlinks = hyperlink_row[word_idx]

            if not value:
                value = spec.get("default", "")

            value = _collapse_blank_lines(value)
            splits = _split_text_content(value, max_lines=15)
            text_splits[excel_col_name] = splits

            hyperlink_splits[excel_col_name] = [cell_hyperlinks if i == 0 else [] for i in range(len(splits))]
            max_splits = max(max_splits, len(splits))

        # Handle requirement table images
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

        total_rows_needed = max(max_splits, len(table_images_to_add))
        if total_rows_needed == 0:
            total_rows_needed = 1

        for split_idx in range(total_rows_needed):
            excel_row = start_row + rows_written
            is_continuation = split_idx > 0

            # Write text values (Requirement text stays clean) - cleaner version for the text values to be displayed in here 
            for spec in excel_specs:
                excel_col_name = spec["name"]
                excel_col_idx = header_map.get(_normalize(excel_col_name))
                if not excel_col_idx:
                    continue

                splits = text_splits.get(excel_col_name, [""])
                hyperlink_split = hyperlink_splits.get(excel_col_name, [[]])

                if split_idx < len(splits):
                    value = splits[split_idx]
                else:
                    value = ""

                if is_continuation and excel_col_name == "Test Set / Description":
                    if value:
                        value = f"(continued...)\n{value}"

                ws.cell(excel_row, excel_col_idx).value = value

            # --- Table images (Requirement column, as before) ---
            tallest_img_px = 0
            if req_col_idx and split_idx < len(table_images_to_add):
                try:
                    img_path = table_images_to_add[split_idx]
                    xl_img = XLImage(str(img_path))
                    with PILImage.open(img_path) as pil_img:
                        pil_img = _trim_whitespace(pil_img, tol=60, margin=2)
                        w, h = pil_img.size
                        max_w, max_h = 350, 400
                        scale = min(max_w / w, max_h / h, 1.0)
                        resized = pil_img.resize((int(w * scale), int(h * scale)), RESAMPLE)
                        xl_img.width, xl_img.height = resized.size
                        tallest_img_px = max(tallest_img_px, xl_img.height)
                    _add_image_with_offset(ws, xl_img, req_col_idx, excel_row, 0)
                except Exception as e:
                    print(f"[ERROR] Failed to add table image: {e}", file=sys.stderr)

            # --- Notes column: clickable icons only (NO text) ---
            if split_idx == 0:
                notes_col_idx = header_map.get(_normalize("Notes"))
                if notes_col_idx:
                    embedded_imgs_with_links = []
                    for col_i, col_imgs in enumerate(img_row):
                        links = hyperlink_row[col_i] if col_i < len(hyperlink_row) else []
                        for i, img_path in enumerate(col_imgs.get("embedded", [])):
                            file_hyperlink = None
                            for hl in links:
                                if hl.object_type == "embedded_file":
                                    file_path = extracted_embedded_files.get(hl.rel_id)
                                    if file_path and file_path.exists():
                                        file_hyperlink = f"file:///{file_path.absolute()}"
                                        break
                            embedded_imgs_with_links.append((img_path, file_hyperlink))

                    offset = 0
                    for img_path, file_link in embedded_imgs_with_links:
                        try:
                            with PILImage.open(img_path) as im:
                                trimmed = _trim_whitespace(im, tol=60, margin=2)
                                w, h = trimmed.size
                                max_w, max_h = 80, 80  # icon size
                                scale = min(max_w / w, max_h / h, 1.0)
                                resized = trimmed.resize((int(w * scale), int(h * scale)), RESAMPLE)
                                bio = io.BytesIO()
                                resized.save(bio, format='PNG')
                                bio.seek(0)
                                xl_img = XLImage(bio)
                                xl_img.width, xl_img.height = resized.size
                                if file_link:
                                    xl_img.hyperlink = file_link  # 🔑 hyperlink on image
                                offset = _add_image_with_offset(ws, xl_img, notes_col_idx, excel_row, offset)
                                tallest_img_px = max(tallest_img_px, xl_img.height)
                        except Exception as e:
                            print(f"[WARN] Could not add image {img_path}: {e}")

            # Alternate row colors
            row_color_index = rows_written % 2
            fill_color = gray_fill if row_color_index == 0 else white_fill
            for col_idx in header_map.values():
                ws.cell(excel_row, col_idx).fill = fill_color

            # Row height adjustment
            text_height = 20
            for spec in excel_specs:
                col_name = spec["name"]
                col_idx = header_map.get(_normalize(col_name))
                if col_idx and split_idx < len(text_splits.get(col_name, [])):
                    text_val = text_splits[col_name][split_idx]
                    if text_val:
                        col_width = ws.column_dimensions[get_column_letter(col_idx)].width or 10
                        needed_lines = _lines_needed(text_val, col_width)
                        text_height = max(text_height, needed_lines * 15)

            img_height = _pixels_to_row_height(tallest_img_px) if tallest_img_px else 0
            ws.row_dimensions[excel_row].height = min(max(text_height, img_height), 500)

            rows_written += 1

    # Final formatting
    wrap_align = Alignment(wrap_text=True, vertical="top")
    for col_name, width in column_widths.items():
        col_idx = header_map.get(_normalize(col_name))
        if col_idx:
            ws.column_dimensions[get_column_letter(col_idx)].width = width
            for row in range(start_row, start_row + rows_written):
                ws.cell(row, col_idx).alignment = wrap_align

    wb.save(str(out))
    print(f"[INFO] Successfully processed {docx_path}: {rows_written} rows written")
    return rows_written


def main():
    parser = argparse.ArgumentParser(description="Extract Word tables to Excel")
    parser.add_argument(
        "--input-dir", type=Path, required=True, help="Directory with Word files"
    )
    parser.add_argument(
        "--template", type=Path, required=True, help="Excel template file"
    )
    parser.add_argument("--sheet", type=str, required=True, help="Target sheet name")
    parser.add_argument("--mapping", type=Path, required=True, help="YAML mapping file")
    parser.add_argument("--out", type=Path, required=True, help="Output Excel file")
    parser.add_argument("--replace", action="store_true", help="Replace existing data")
    parser.add_argument(
        "--split", action="store_true", help="Create separate output per document"
    )
    parser.add_argument('--verbose', action='store_true', help='Enable verbose debug output')
    parser.add_argument(
        "--convert-doc",
        action="store_true",
        help="Convert .doc to .docx using Word COM",
    )
    parser.add_argument(
        "--scratch-dir", type=Path, help="Local folder for .doc conversion"
    )
    args = parser.parse_args()  # arg_parse location 
    if not args.input_dir.is_dir():
        print(f"[ERROR] Not a directory: {args.input_dir}", file=sys.stderr)
        sys.exit(1)
    word_files = [
        f
        for f in args.input_dir.iterdir()
        if f.suffix.lower() in (".docx", ".doc") and not f.name.startswith("~$")
    ]
    if not word_files:
        print(f"[WARN] No Word documents found in {args.input_dir}", file=sys.stderr)
        return
    total_rows = 0
    if args.split:
        for doc_file in word_files:
            doc_file = _convert_doc_to_docx_if_needed(
                doc_file, args.convert_doc, args.scratch_dir
            )
            if doc_file.suffix.lower() == ".doc":
                continue
            output_file = (
                args.out.parent / f"{args.out.stem}_{doc_file.stem}{args.out.suffix}"
            )
            shutil.copy2(args.template, output_file)
            rows = _process_single_docx(
                doc_file,
                output_file,
                args.sheet,
                args.mapping,
                output_file,
                replace=True,
                verbose=args.verbose
            )
            total_rows += rows
    else:
        shutil.copy2(args.template, args.out)
        for i, doc_file in enumerate(word_files):
            doc_file = _convert_doc_to_docx_if_needed(
                doc_file, args.convert_doc, args.scratch_dir
            )
            if doc_file.suffix.lower() == ".doc":
                continue
            rows = _process_single_docx(
                doc_file,
                args.out,
                args.sheet,
                args.mapping,
                args.out,
                replace=(args.replace and i == 0),
                verbose=args.verbose
            )
            total_rows += rows
    print(f"[DONE] Total rows processed: {total_rows}")

if __name__ == "__main__":
    main()
    
