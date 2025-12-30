# from openpyxl.drawing.image import Image as XLImage
# from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
# from openpyxl.drawing.xdr import XDRPositiveSize2D
# from openpyxl.utils.units import pixels_to_EMU
# import math
# from openpyxl.utils import get_column_letter
# import argparse
# import sys
# import shutil
# import tempfile
# import re
# from docx.oxml.ns import qn
# from typing import Optional, Dict, List, Any, Tuple
# from PIL import Image as PILImage, ImageDraw, ImageFont
# import io
# try:
#     RESAMPLE = PILImage.Resampling.LANCZOS  # Pillow ≥ 10
# except AttributeError:
#     RESAMPLE = PILImage.LANCZOS 
# from PIL import ImageChops
# from pathlib import Path
# from openpyxl.styles import Alignment, PatternFill
# import hashlib
# import time

# # IMPORTS FOR HYPERLINK SUPPORT
# from openpyxl.worksheet.hyperlink import Hyperlink
# import zipfile
# import xml.etree.ElementTree as ET
# import win32com.client as win32
# from openpyxl.comments import Comment

# # XML Namespaces for Word document parsing
# NS = {
#     "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
#     "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
#     "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
#     "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
#     "v": "urn:schemas-microsoft-com:vml",
#     "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
#     "o": "urn:schemas-microsoft-com:office:office",
# }


# def vprint(verbose, *a, **kw):
#     """Print only if verbose mode is enabled"""
#     if verbose:
#         print(*a, **kw)


# class HyperlinkInfo:
#     def __init__(self, text="", url="", tooltip="", location="", rel_id="", object_type=""):
#         self.text = text
#         self.url = url
#         self.tooltip = tooltip
#         self.location = location
#         self.rel_id = rel_id
#         self.object_type = object_type


# def _lazy_imports():
#     """Lazy import of heavy dependencies"""
#     import yaml
#     from docx import Document
#     from openpyxl import load_workbook
#     return yaml, Document, load_workbook


# def _normalize(s: str) -> str:
#     """Normalize string for comparison"""
#     return (s or "").strip().lower()


# def _collapse_blank_lines(s: Optional[str]) -> str:
#     """Clean up text by removing excessive blank lines"""
#     if not s:
#         return ""
#     s = s.replace("\r\n", "\n").replace("\r", "\n")
#     s = re.sub("\u00a0", " ", s)  # non-breaking spaces
#     s = re.sub(r"[ \t]+\n", "\n", s)  # trailing spaces
#     s = re.sub(r"\n{3,}", "\n\n", s)  # multiple newlines
#     return s.strip()


# def _lines_needed(text: str, col_width_units: float) -> int:
#     """Estimate wrapped lines needed in Excel"""
#     if not text:
#         return 1
#     chars_per_line = max(1, int((col_width_units or 8.43) * 1.05))
#     lines = 0
#     for para in str(text).split("\n"):
#         if not para:
#             lines += 1
#         else:
#             lines += max(1, math.ceil(len(para) / chars_per_line))
#     return max(1, lines)


# def _split_text_content(text: str, max_lines: int = 15) -> List[str]:
#     """Split text content if it exceeds max_lines"""
#     if not text:
#         return [""]

#     lines = text.split("\n")
#     if len(lines) <= max_lines:
#         return [text]

#     # Split into chunks of max_lines
#     chunks = []
#     for i in range(0, len(lines), max_lines):
#         chunk = "\n".join(lines[i : i + max_lines])
#         chunks.append(chunk)
#     return chunks


# def _trim_whitespace(img: PILImage.Image, bg_color=(255, 255, 255), tol: int = 30, margin: int = 3) -> PILImage.Image:
#     """Crop away near-white borders with tolerance and margin"""
#     img = img.convert("RGB")
#     bg = PILImage.new("RGB", img.size, bg_color)
#     diff = ImageChops.difference(img, bg).convert("L")
#     diff = diff.point(lambda x: 255 if x > tol else 0)

#     bbox = diff.getbbox()
#     if bbox:
#         left, top, right, bottom = bbox
#         return img.crop((
#             max(0, left - margin),
#             max(0, top - margin),
#             min(img.width, right + margin),
#             min(img.height, bottom + margin)
#         ))
#     return img


# def _pixels_to_row_height(pixels: int) -> float:
#     """Convert image pixel height to approximate Excel row height"""
#     return pixels * 0.75  # Excel points = pixels * 0.75


# def _render_table_to_image_split(
#     cells_text: List[List[str]],
#     out_path: Path,
#     max_rows_per_image: int = 20,  # Show more rows per image
#     max_w: int = 2400,  # Very wide for readability
#     cell_pad: int = 20,
#     col_min_w: int = 350,
#     row_h_min: int = 45,
# ) -> List[Path]:
#     """Render a table as multiple images if needed"""
#     if not cells_text or not cells_text[0]:
#         return []

#     image_paths = []
#     total_rows = len(cells_text)
#     header_row = cells_text[0] if cells_text else []

#     if total_rows <= max_rows_per_image + 1:
#         rendered = _render_single_table_image(cells_text, out_path, max_w, cell_pad, col_min_w, row_h_min)
#         if rendered:
#             image_paths.append(rendered)
#     else:
#         data_rows = cells_text[1:]
#         for part_idx, start_idx in enumerate(range(0, len(data_rows), max_rows_per_image)):
#             end_idx = min(start_idx + max_rows_per_image, len(data_rows))
#             chunk = [header_row] + data_rows[start_idx:end_idx]
#             out_file = out_path.parent / f"{out_path.stem}_part{part_idx + 1}{out_path.suffix}"
#             rendered = _render_single_table_image(chunk, out_file, max_w, cell_pad, col_min_w, row_h_min)
#             if rendered:
#                 image_paths.append(rendered)
#                 print(f"[INFO] Rendered table part {part_idx + 1} to: {rendered}")

#     return image_paths


# def _render_single_table_image(
#     cells_text: List[List[str]],
#     out_path: Path,
#     max_w: int = 2400,
#     cell_pad: int = 20,
#     col_min_w: int = 350,
#     row_h_min: int = 45,
# ) -> Optional[Path]:
#     """Render a clear, professional table image"""
#     if not cells_text or not cells_text[0]:
#         return None

#     try:
#         rows = len(cells_text)
#         cols = max(len(r) for r in cells_text)

#         # Calculate dynamic column widths based on content
#         col_widths = []
#         for c in range(cols):
#             max_content_width = 0
#             for r in range(rows):
#                 if c < len(cells_text[r]):
#                     content = cells_text[r][c]
#                     # Estimate width needed (10 pixels per character average)
#                     content_width = len(max(content.split('\n'), key=len)) * 12
#                     max_content_width = max(max_content_width, content_width)
            
#             col_width = max(col_min_w, min(max_content_width + cell_pad * 2, 600))
#             col_widths.append(col_width)
        
#         img_w = sum(col_widths) + cols + 1  # Add border widths

#         # Font setup with fallback options
#         font_size = 18
#         header_font_size = 20
#         try:
#             font = ImageFont.truetype("arial.ttf", font_size)
#             bold_font = ImageFont.truetype("arialbd.ttf", header_font_size)
#         except:
#             try:
#                 font = ImageFont.truetype("Helvetica.ttc", font_size)
#                 bold_font = ImageFont.truetype("Helvetica-Bold.ttc", header_font_size)
#             except:
#                 font = ImageFont.load_default()
#                 bold_font = font

#         # Calculate row heights based on content
#         line_h = 28
#         row_heights = []
#         for r in range(rows):
#             max_height = row_h_min
#             for c in range(cols):
#                 if c < len(cells_text[r]):
#                     text = cells_text[r][c]
#                     # Count actual lines and wrapped lines
#                     actual_lines = text.count("\n") + 1
#                     chars_per_line = max(1, (col_widths[c] - 2 * cell_pad) // 12)
#                     wrapped_lines = sum(math.ceil(len(line) / chars_per_line) for line in text.split('\n'))
#                     total_lines = max(actual_lines, wrapped_lines)
#                     required_height = total_lines * line_h + cell_pad * 2
#                     max_height = max(max_height, required_height)
#             row_heights.append(max_height)

#         img_h = sum(row_heights) + rows + 1  # Add border heights

#         # Create image with white background
#         img = PILImage.new("RGB", (img_w, img_h), "white")
#         draw = ImageDraw.Draw(img)

#         # Professional color scheme
#         colors = {
#             'header_bg': "#1E40AF",  # Deep blue
#             'header_text': "#FFFFFF",  # White
#             'row_bg_odd': "#FFFFFF",  # White
#             'row_bg_even': "#F0F9FF",  # Very light blue
#             'border': "#64748B",  # Slate gray
#             'text': "#1E293B",  # Dark slate
#         }

#         y = 0
#         for r in range(rows):
#             x = 0
            
#             # Determine colors for this row
#             if r == 0:
#                 bg_color = colors['header_bg']
#                 text_color = colors['header_text']
#                 current_font = bold_font
#                 border_width = 3
#             else:
#                 bg_color = colors['row_bg_odd'] if (r - 1) % 2 == 0 else colors['row_bg_even']
#                 text_color = colors['text']
#                 current_font = font
#                 border_width = 1

#             # Draw cells
#             for c in range(cols):
#                 cell_w = col_widths[c]
                
#                 # Draw cell background
#                 draw.rectangle(
#                     [x, y, x + cell_w, y + row_heights[r]],
#                     fill=bg_color,
#                     outline=colors['border'],
#                     width=border_width
#                 )

#                 # Draw cell content
#                 if c < len(cells_text[r]):
#                     text = cells_text[r][c]
                    
#                     # Text wrapping
#                     wrapped_lines = []
#                     for paragraph in text.split('\n'):
#                         if not paragraph:
#                             wrapped_lines.append("")
#                             continue
                        
#                         words = paragraph.split(' ')
#                         current_line = ""
#                         chars_per_line = max(1, (cell_w - 2 * cell_pad) // 12)
                        
#                         for word in words:
#                             test_line = f"{current_line} {word}".strip()
#                             if len(test_line) > chars_per_line:
#                                 if current_line:
#                                     wrapped_lines.append(current_line)
#                                 current_line = word
#                             else:
#                                 current_line = test_line
                        
#                         if current_line:
#                             wrapped_lines.append(current_line)
                    
#                     # Draw wrapped text
#                     text_y = y + cell_pad
#                     max_y = y + row_heights[r] - cell_pad
                    
#                     for line in wrapped_lines:
#                         if text_y + line_h > max_y:
#                             break
#                         try:
#                             draw.text((x + cell_pad, text_y), line, font=current_font, fill=text_color)
#                         except:
#                             # Fallback for font issues
#                             draw.text((x + cell_pad, text_y), line, fill=text_color)
#                         text_y += line_h

#                 x += cell_w
#             y += row_heights[r]

#         # Save with maximum quality
#         img.save(out_path, format='PNG', quality=100, optimize=False)
#         print(f"[INFO] Table rendered to: {out_path} (Size: {img_w}x{img_h})")
#         return out_path
        
#     except Exception as e:
#         print(f"[ERROR] Failed to render table: {e}", file=sys.stderr)
#         import traceback
#         traceback.print_exc()
#         return None


# def _extract_nested_tables_as_images(cell, image_out_dir: Path, base: str) -> List[Path]:
#     """Extract nested tables from a cell and render as images"""
#     saved = []
#     tc = cell._tc
#     W_TBL = qn("w:tbl")
#     W_TR = qn("w:tr")
#     W_TC = qn("w:tc")
#     W_T = qn("w:t")
#     tbl_idx = 0
    
#     for tbl_elem in tc.iter(W_TBL):
#         rows_text = []
#         for tr in tbl_elem.iter(W_TR):
#             row_cells = []
#             for tcell in tr.iter(W_TC):
#                 texts = []
#                 for t_elem in tcell.iter(W_T):
#                     if t_elem.text:
#                         texts.append(t_elem.text)
#                 cell_text = " ".join(texts).strip()
#                 row_cells.append(cell_text)
#             if row_cells and any(c for c in row_cells):
#                 rows_text.append(row_cells)
        
#         if rows_text:
#             out_file = image_out_dir / f"{base}_nested_tbl{tbl_idx}.png"
#             rendered_images = _render_table_to_image_split(rows_text, out_file)
#             saved.extend(rendered_images)
#             tbl_idx += 1
    
#     return saved


# def _extract_cell_images(cell, base_name: str, out_dir: Path) -> List[Path]:
#     """Extract all images from a Word cell"""
#     out_dir.mkdir(parents=True, exist_ok=True)
#     saved = []
#     img_idx = 0

#     # Extract all types of images
#     for blip in cell._tc.findall(".//a:blip", namespaces=NS):
#         rId = blip.get(qn("r:embed"))
#         if rId:
#             saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
#             img_idx += 1

#     for imagedata in cell._tc.findall(".//v:imagedata", namespaces=NS):
#         rId = imagedata.get(qn("r:id"))
#         if rId:
#             saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
#             img_idx += 1

#     return saved


# def _save_related_image(cell, rId, base_name, out_dir, img_idx):
#     """Extract and save image from Word document"""
#     saved = []
#     try:
#         part = cell.part.related_parts.get(rId)
#         if not part:
#             return []

#         ext_map = {
#             "image/png": ".png",
#             "image/jpeg": ".jpg",
#             "image/gif": ".gif",
#             "image/bmp": ".bmp",
#             "image/x-emf": ".emf",
#             "image/x-wmf": ".wmf",
#         }
#         content_type = getattr(part, "content_type", "").lower()
#         ext = ext_map.get(content_type, ".png")

#         out_path = out_dir / f"{base_name}_img{img_idx}{ext}"
#         with open(out_path, "wb") as f:
#             f.write(part.blob)

#         # Convert EMF/WMF to PNG for Excel compatibility
#         if ext in [".emf", ".wmf"]:
#             png_path = out_dir / f"{base_name}_img{img_idx}.png"
#             try:
#                 img = PILImage.open(out_path)
#                 img.save(png_path, "PNG")
#                 saved.append(png_path)
#             except:
#                 saved.append(out_path)
#         else:
#             saved.append(out_path)

#         print(f"[INFO] Extracted image: {out_path}")
#     except Exception as e:
#         print(f"[WARN] Failed to extract image: {e}", file=sys.stderr)

#     return saved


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
                    
#                     if target and ('embedding' in target.lower() or 'package' in rel_type.lower()):
#                         relationships[rel_id] = {
#                             'target': target,
#                             'type': rel_type,
#                             'filename': target.split('/')[-1] if '/' in target else target,
#                             'is_excel': target.lower().endswith(('.xlsx', '.xls'))
#                         }
#             except Exception as e:
#                 print(f"[WARN] Error reading embedded file relationships: {e}")
#     except Exception as e:
#         print(f"[WARN] Error opening docx file: {e}")
    
#     return relationships


# def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
#     """Extract embedded files from Word document"""
#     extracted = {}
#     output_dir.mkdir(parents=True, exist_ok=True)
    
#     try:
#         with zipfile.ZipFile(docx_path, 'r') as docx_zip:
#             for rel_id, info in embedded_files.items():
#                 target = info['target']
#                 if target.startswith('../'):
#                     target = target.replace('../', '')
#                 file_path = f'word/{target}'
#                 try:
#                     file_bytes = docx_zip.read(file_path)
#                     save_path = output_dir / info['filename']
#                     with open(save_path, 'wb') as f:
#                         f.write(file_bytes)
#                     extracted[rel_id] = save_path
#                 except Exception as e:
#                     print(f"[WARN] Could not extract embedded file {file_path}: {e}")
#     except Exception as e:
#         print(f"[WARN] Error extracting embedded files: {e}")
    
#     return extracted


# def _extract_cell_hyperlinks(cell, embedded_files: Dict) -> List[HyperlinkInfo]:
#     """Extract hyperlinks from a Word cell"""
#     hyperlinks = []
    
#     try:
#         tc = cell._tc
        
#         # Look for traditional hyperlinks
#         for hyperlink_elem in tc.findall(".//w:hyperlink", NS):
#             link_info = HyperlinkInfo()
#             link_info.object_type = "hyperlink"
            
#             rel_id = hyperlink_elem.get(qn("r:id"))
#             if rel_id:
#                 link_info.rel_id = rel_id
            
#             anchor = hyperlink_elem.get(qn("w:anchor"))
#             if anchor:
#                 link_info.url = f"#{anchor}"
            
#             tooltip = hyperlink_elem.get(qn("w:tooltip"))
#             if tooltip:
#                 link_info.tooltip = tooltip
            
#             text_elements = hyperlink_elem.findall(".//w:t", NS)
#             text_parts = [t.text for t in text_elements if t.text]
#             link_info.text = "".join(text_parts)
            
#             if link_info.text or link_info.url:
#                 hyperlinks.append(link_info)
        
#         # Look for embedded objects
#         for obj_elem in tc.findall(".//w:object", NS):
#             for ole_obj in obj_elem.findall(".//o:OLEObject", NS):
#                 rel_id = ole_obj.get(qn("r:id"))
#                 if rel_id and rel_id in embedded_files:
#                     file_info = embedded_files[rel_id]
                    
#                     link_info = HyperlinkInfo()
#                     link_info.object_type = "embedded_file"
#                     link_info.rel_id = rel_id
#                     link_info.text = file_info['filename']
#                     link_info.url = f"embedded://{file_info['filename']}"
#                     link_info.tooltip = f"Embedded file: {file_info['filename']}"
                    
#                     hyperlinks.append(link_info)
#     except Exception as e:
#         print(f"[WARN] Failed to extract hyperlinks: {e}")
    
#     return hyperlinks


# def _cell_text_and_images(doc, cell, image_out_dir: Path, base: str, embedded_files: Dict = None) -> Tuple[str, List[Path], List[Path], List[HyperlinkInfo]]:
#     """Extract text, images, and hyperlinks from cell"""
#     tc = cell._tc
#     W_P = qn("w:p")
#     W_T = qn("w:t")
#     W_BR = qn("w:br")
#     W_NUMPR = qn("w:numPr")

#     text_parts = []

#     for child in tc:
#         if child.tag == W_P:
#             para_text = []
#             is_bullet = False
#             for elem in child.iter():
#                 if elem.tag == W_T and elem.text:
#                     para_text.append(elem.text)
#                 elif elem.tag == W_BR:
#                     para_text.append("\n")
#                 elif elem.tag == W_NUMPR:
#                     is_bullet = True

#             if para_text:
#                 text = "".join(para_text).strip()
#                 if is_bullet:
#                     text = f"• {text}"
#                 text_parts.append(text)

#         elif child.tag == qn("w:tbl"):
#             continue

#     text = "\n".join(text_parts).strip()
#     embedded_images = _extract_cell_images(cell, base, image_out_dir)
#     table_images = _extract_nested_tables_as_images(cell, image_out_dir, base)
#     hyperlinks = _extract_cell_hyperlinks(cell, embedded_files or {})

#     return text, embedded_images, table_images, hyperlinks


# def _extract_docx_rows(
#     docx_path: Path,
#     header_keywords: List[str],
#     image_out_dir: Optional[Path] = None,
#     forward_fill_columns: Optional[List[str]] = None,
#     verbose: bool = False
# ) -> Tuple[List[List[str]], List[List[Dict]], List[List[str]], List[List[List[HyperlinkInfo]]]]:
#     """Extract rows from Word document tables WITH hyperlinks"""
#     _, Document, _ = _lazy_imports()
#     doc = Document(str(docx_path))
#     vprint(verbose, f"[DEBUG] Found {len(doc.tables)} tables in document")
    
#     if not doc.tables:
#         return [], [], [], []

#     if image_out_dir is None:
#         image_out_dir = docx_path.parent / "images"
#     image_out_dir.mkdir(parents=True, exist_ok=True)

#     embedded_files = _get_embedded_file_relationships(docx_path)
#     vprint(verbose, f"[DEBUG] Found {len(embedded_files)} embedded files")

#     rows_text = []
#     rows_images = []
#     row_headers = []
#     rows_hyperlinks = []

#     ff_norm = {_normalize(c) for c in (forward_fill_columns or [])}

#     for table_idx, table in enumerate(doc.tables):
#         vprint(verbose, f"[DEBUG] Processing table {table_idx} with {len(table.rows)} rows")
#         should_process = False
#         table_headers = []

#         if table.rows:
#             header_row = table.rows[0]
#             for cell in header_row.cells:
#                 table_headers.append(cell.text.strip())
            
#             if header_keywords:
#                 header_norm = {_normalize(h) for h in table_headers}
#                 required_norm = {_normalize(k) for k in header_keywords}
#                 if required_norm.issubset(header_norm):
#                     should_process = True
#             else:
#                 should_process = True

#         if should_process and len(table.rows) > 1:
#             prev_row_vals = {}
            
#             for row_idx in range(1, len(table.rows)):
#                 row = table.rows[row_idx]
#                 row_text = []
#                 row_imgs = []
#                 row_links = []

#                 for col_idx, cell in enumerate(row.cells):
#                     base = f"t{table_idx}_r{row_idx}_c{col_idx}"
                    
#                     text, embedded_imgs, table_imgs, hyperlinks = _cell_text_and_images(
#                         doc, cell, image_out_dir, base, embedded_files
#                     )

#                     col_name = table_headers[col_idx] if col_idx < len(table_headers) else f"col{col_idx}"
#                     norm_col = _normalize(col_name)

#                     # Forward-fill if configured
#                     if not text.strip() and norm_col in ff_norm:
#                         if col_name in prev_row_vals:
#                             text = prev_row_vals[col_name]
#                             vprint(verbose, f"[FFILL] Row {row_idx}, col '{col_name}' -> filled with '{text}'")

#                     if text.strip():
#                         prev_row_vals[col_name] = text.strip()

#                     row_text.append(text)
#                     row_imgs.append({"embedded": embedded_imgs, "tables": table_imgs})
#                     row_links.append(hyperlinks)

#                 rows_text.append(row_text)
#                 rows_images.append(row_imgs)
#                 row_headers.append(table_headers)
#                 rows_hyperlinks.append(row_links)

#     return rows_text, rows_images, row_headers, rows_hyperlinks


# def _detect_excel_header_row(ws, required_headers: List[str], scan_rows: int = 50) -> int:
#     """Find header row in Excel"""
#     required = {_normalize(h) for h in required_headers if h}
#     if not required:
#         return 1
    
#     for r in range(1, min(ws.max_row + 1, scan_rows)):
#         row_vals = []
#         for c in range(1, ws.max_column + 1):
#             val = ws.cell(r, c).value
#             if val:
#                 row_vals.append(str(val).strip())
#         present = {_normalize(v) for v in row_vals if v}
#         if required.issubset(present):
#             return r
#     return 1


# def _convert_doc_to_docx_if_needed(path: Path, enable: bool, scratch_dir: Optional[Path] = None) -> Path:
#     """Convert legacy .doc files to .docx using Word COM automation"""
#     if path.suffix.lower() != ".doc" or not enable:
#         return path

#     try:
#         import win32com.client
#     except:
#         print(f"[WARN] pywin32 not available; cannot convert .doc: {path}", file=sys.stderr)
#         return path

#     target_dir = scratch_dir or Path(tempfile.gettempdir())
#     target_dir.mkdir(parents=True, exist_ok=True)
#     out_file = target_dir / f"{path.stem}.docx"

#     word = win32com.client.Dispatch("Word.Application")
#     word.Visible = False
#     doc = None
    
#     try:
#         for attempt in range(3):
#             try:
#                 doc = word.Documents.Open(str(path.resolve()), ConfirmConversions=False, ReadOnly=False)
#                 doc.SaveAs2(str(out_file), FileFormat=16)
#                 print(f"[INFO] Converted {path} → {out_file}")
#                 return out_file
#             except Exception as e:
#                 print(f"[WARN] Attempt {attempt+1} failed for {path}: {e}")
#                 time.sleep(2)
#             finally:
#                 if doc:
#                     try:
#                         doc.Close(False)
#                     except:
#                         pass
#                     doc = None
#         return path
#     finally:
#         word.Quit()


# def _add_image_to_cell(ws, img_path: Path, col_idx: int, row_idx: int, 
#                        offset_y: int = 0, max_width: int = None, max_height: int = None,
#                        hyperlink: str = None) -> int:
#     """Add image to cell with optional hyperlink and return new Y offset"""
#     try:
#         xl_img = XLImage(str(img_path))
        
#         with PILImage.open(img_path) as pil_img:
#             # Trim whitespace
#             pil_img = _trim_whitespace(pil_img, tol=20, margin=5)
#             w, h = pil_img.size
            
#             # Apply max dimensions if specified
#             if max_width and max_height:
#                 scale = min(max_width / w, max_height / h, 1.0)
#             else:
#                 scale = 1.0
            
#             new_w, new_h = int(w * scale), int(h * scale)
            
#             if scale != 1.0:
#                 resized = pil_img.resize((new_w, new_h), RESAMPLE)
#                 bio = io.BytesIO()
#                 resized.save(bio, format='PNG')
#                 bio.seek(0)
#                 xl_img = XLImage(bio)
            
#             xl_img.width, xl_img.height = new_w, new_h
        
#         # Set hyperlink if provided
#         if hyperlink:
#             xl_img.hyperlink = hyperlink
        
#         # Position the image
#         marker = AnchorMarker(
#             col=col_idx - 1,
#             colOff=pixels_to_EMU(10),
#             row=row_idx - 1,
#             rowOff=pixels_to_EMU(offset_y),
#         )
        
#         size = XDRPositiveSize2D(
#             cx=pixels_to_EMU(xl_img.width),
#             cy=pixels_to_EMU(xl_img.height)
#         )
        
#         xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
#         ws.add_image(xl_img)
        
#         # Return new Y offset
#         return offset_y + xl_img.height + 15
        
#     except Exception as e:
#         print(f"[ERROR] Failed to add image: {e}")
#         return offset_y


# def _process_single_docx(
#     docx_path: Path, template: Path, sheet: str, mapping: Path, out: Path, 
#     replace: bool, verbose: bool = False
# ) -> int:
#     """Process a single Word document and write to Excel with proper formatting"""
    
#     yaml, _, load_workbook = _lazy_imports()

#     # Load mapping configuration
#     with open(mapping, "r") as f:
#         cfg = yaml.safe_load(f)
    
#     excel_specs = cfg.get("excel_columns", [])
#     if not excel_specs:
#         raise ValueError("No excel_columns defined in mapping")
    
#     header_keywords = cfg.get("word_table_header_keywords", [])
#     concat_sep = cfg.get("concat_separator", "\n\n")
#     forward_fill_columns = cfg.get("forward_fill_columns_in_word", [])

#     # Extract Word document data
#     image_out_dir = out.parent / "images"
#     rows_text, rows_images, row_headers, rows_hyperlinks = _extract_docx_rows(
#         docx_path, header_keywords, image_out_dir, forward_fill_columns, verbose
#     )

#     if not rows_text:
#         return 0

#     # Extract embedded files
#     embedded_files = _get_embedded_file_relationships(docx_path)
#     extracted_embedded_files = _extract_embedded_files(
#         docx_path, out.parent / "embedded_files", embedded_files
#     )

#     # Load Excel template
#     wb = load_workbook(str(template))
#     if sheet not in wb.sheetnames:
#         raise ValueError(f"Sheet '{sheet}' not found")
#     ws = wb[sheet]

#     # Find headers in Excel
#     target_headers = [spec["name"] for spec in excel_specs if "name" in spec]
#     header_row = _detect_excel_header_row(ws, target_headers)
#     header_map = {}
#     for c in range(1, ws.max_column + 1):
#         name = ws.cell(header_row, c).value
#         if name:
#             header_map[_normalize(str(name).strip())] = c

#     # Determine starting row
#     if replace:
#         if ws.max_row > header_row:
#             ws.delete_rows(header_row + 1, ws.max_row - header_row)
#         start_row = header_row + 1
#     else:
#         start_row = ws.max_row + 1

#     # Column widths configuration
#     column_widths = {
#         "BR / FR #": 25,
#         "Test Set / Description": 60,
#         "Requirement": 120,
#         "Notes": 50,
#     }

#     # Row colors
#     gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
#     white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

#     rows_written = 0

#     # Process each row
#     for row_idx, (text_row, img_row, headers, hyperlink_row) in enumerate(
#         zip(rows_text, rows_images, row_headers, rows_hyperlinks)
#     ):
#         word_col_map = {_normalize(h): i for i, h in enumerate(headers)}
#         text_splits = {}
#         hyperlink_splits = {}
#         max_splits = 1

#         # Build text splits for each Excel column
#         for spec in excel_specs:
#             excel_col_name = spec["name"]
#             excel_col_idx = header_map.get(_normalize(excel_col_name))
#             if not excel_col_idx:
#                 continue

#             value = None
#             cell_hyperlinks = []
#             from_cols = spec.get("from")

#             if from_cols:
#                 if isinstance(from_cols, list):
#                     parts = []
#                     all_links = []
#                     for col_name in from_cols:
#                         word_idx = word_col_map.get(_normalize(col_name))
#                         if word_idx is not None and word_idx < len(text_row):
#                             parts.append(text_row[word_idx])
#                             if word_idx < len(hyperlink_row):
#                                 all_links.extend(hyperlink_row[word_idx])
#                     value = concat_sep.join(p for p in parts if p)
#                     cell_hyperlinks = all_links
#                 else:
#                     word_idx = word_col_map.get(_normalize(from_cols))
#                     if word_idx is not None and word_idx < len(text_row):
#                         value = text_row[word_idx]
#                         if word_idx < len(hyperlink_row):
#                             cell_hyperlinks = hyperlink_row[word_idx]

#             if not value:
#                 value = spec.get("default", "")

#             value = _collapse_blank_lines(value)
#             splits = _split_text_content(value, max_lines=15)
#             text_splits[excel_col_name] = splits
#             hyperlink_splits[excel_col_name] = [cell_hyperlinks if i == 0 else [] for i in range(len(splits))]
#             max_splits = max(max_splits, len(splits))

#         # Get table images for Requirement column
#         req_col_idx = header_map.get(_normalize("Requirement"))
#         req_word_col = None
#         for spec in excel_specs:
#             if spec["name"] == "Requirement":
#                 from_col = spec.get("from")
#                 if from_col:
#                     req_word_col = word_col_map.get(_normalize(from_col))

#         table_images_to_add = []
#         if req_col_idx and req_word_col is not None and req_word_col < len(img_row):
#             table_images_to_add = img_row[req_word_col].get("tables", [])

#         # Calculate total rows needed
#         total_rows_needed = max(max_splits, len(table_images_to_add), 1)

#         # Write rows
#         for split_idx in range(total_rows_needed):
#             excel_row = start_row + rows_written
#             is_continuation = split_idx > 0
            
#             # Track heights for responsive row sizing
#             content_heights = {}

#             # Write text values
#             for spec in excel_specs:
#                 excel_col_name = spec["name"]
#                 excel_col_idx = header_map.get(_normalize(excel_col_name))
#                 if not excel_col_idx:
#                     continue

#                 splits = text_splits.get(excel_col_name, [""])
                
#                 if split_idx < len(splits):
#                     value = splits[split_idx]
#                 else:
#                     value = ""

#                 if is_continuation and excel_col_name == "Test Set / Description":
#                     if value:
#                         value = f"(continued...)\n{value}"

#                 ws.cell(excel_row, excel_col_idx).value = value
                
#                 # Track text height
#                 if value:
#                     col_width = column_widths.get(excel_col_name, 50)
#                     lines = _lines_needed(value, col_width)
#                     content_heights[excel_col_name] = lines * 15

#             # Add table images to Requirement column
#             table_img_height = 0
#             if req_col_idx and split_idx < len(table_images_to_add):
#                 # Calculate text height for offset
#                 req_text = text_splits.get("Requirement", [""])[split_idx] if split_idx < len(text_splits.get("Requirement", [])) else ""
#                 text_lines = _lines_needed(req_text, column_widths.get("Requirement", 100))
#                 text_offset = max(text_lines * 15 + 10, 30)
                
#                 # Add table image
#                 img_path = table_images_to_add[split_idx]
#                 new_offset = _add_image_to_cell(
#                     ws, img_path, req_col_idx, excel_row,
#                     offset_y=text_offset,
#                     max_width=900,  # Large table images
#                     max_height=1000
#                 )
#                 table_img_height = new_offset
#                 content_heights["Requirement_img"] = table_img_height

#             # Add embedded images and hyperlinks to Notes column
#             notes_height = 0
#             if split_idx == 0:
#                 notes_col_idx = header_map.get(_normalize("Notes"))
#                 if notes_col_idx:
#                     current_y = 0
#                     hyperlink_texts = []
                    
#                     # Process all embedded images for this row
#                     for col_i, col_imgs in enumerate(img_row):
#                         links = hyperlink_row[col_i] if col_i < len(hyperlink_row) else []
#                         embedded_imgs = col_imgs.get("embedded", [])
                        
#                         for img_idx, img_path in enumerate(embedded_imgs):
#                             # Find associated hyperlink
#                             file_link = None
#                             link_text = None
                            
#                             for hl in links:
#                                 if hl.object_type == "embedded_file":
#                                     file_path = extracted_embedded_files.get(hl.rel_id)
#                                     if file_path and file_path.exists():
#                                         file_link = f"file:///{file_path.absolute()}"
#                                         link_text = f"📎 {hl.text or file_path.name}"
#                                         break
#                                 elif hl.object_type == "hyperlink":
#                                     link_text = f"🔗 {hl.text or 'Link'}"
                            
#                             # Add image with hyperlink
#                             new_y = _add_image_to_cell(
#                                 ws, img_path, notes_col_idx, excel_row,
#                                 offset_y=current_y,
#                                 max_width=140,
#                                 max_height=140,
#                                 hyperlink=file_link
#                             )
                            
#                             # Add hyperlink text below this specific image
#                             if link_text:
#                                 hyperlink_texts.append(link_text)
                            
#                             current_y = new_y
                    
#                     notes_height = current_y
                    
#                     # Add all hyperlink texts to cell
#                     if hyperlink_texts:
#                         ws.cell(excel_row, notes_col_idx).value = "\n".join(hyperlink_texts)
#                         ws.cell(excel_row, notes_col_idx).alignment = Alignment(
#                             wrap_text=True,
#                             vertical="bottom",
#                             horizontal="left"
#                         )
                        
#                         # Add comment
#                         ws.cell(excel_row, notes_col_idx).comment = Comment(
#                             "Click images to open embedded files", "System"
#                         )
                        
#                         # Add text height to notes height
#                         notes_height += len(hyperlink_texts) * 15 + 10
                    
#                     content_heights["Notes"] = notes_height

#             # Apply row color
#             row_color_index = rows_written % 2
#             fill_color = gray_fill if row_color_index == 0 else white_fill
#             for col_idx in header_map.values():
#                 ws.cell(excel_row, col_idx).fill = fill_color

#             # Set responsive row height based on actual content
#             if content_heights:
#                 max_content_height = max(content_heights.values())
#                 row_height = max_content_height + 20  # Small padding
#             else:
#                 row_height = 30  # Minimum height
            
#             # Apply reasonable bounds
#             row_height = max(row_height, 25)
#             row_height = min(row_height, 1000)
            
#             ws.row_dimensions[excel_row].height = row_height

#             rows_written += 1

#     # Apply column formatting
#     wrap_align = Alignment(wrap_text=True, vertical="top")
#     for col_name, width in column_widths.items():
#         col_idx = header_map.get(_normalize(col_name))
#         if col_idx:
#             ws.column_dimensions[get_column_letter(col_idx)].width = width
#             for row in range(start_row, start_row + rows_written):
#                 ws.cell(row, col_idx).alignment = wrap_align

#     # Save workbook
#     wb.save(str(out))
#     print(f"[SUCCESS] Processed {docx_path}: {rows_written} rows written to {out}")
#     return rows_written


# def main():
#     parser = argparse.ArgumentParser(description="Extract Word tables to Excel with images and hyperlinks")
#     parser.add_argument("--input-dir", type=Path, required=True, help="Directory with Word files")
#     parser.add_argument("--template", type=Path, required=True, help="Excel template file")
#     parser.add_argument("--sheet", type=str, required=True, help="Target sheet name")
#     parser.add_argument("--mapping", type=Path, required=True, help="YAML mapping file")
#     parser.add_argument("--out", type=Path, required=True, help="Output Excel file")
#     parser.add_argument("--replace", action="store_true", help="Replace existing data")
#     parser.add_argument("--split", action="store_true", help="Create separate output per document")
#     parser.add_argument("--verbose", action="store_true", help="Enable verbose debug output")
#     parser.add_argument("--convert-doc", action="store_true", help="Convert .doc to .docx using Word COM")
#     parser.add_argument("--scratch-dir", type=Path, help="Local folder for .doc conversion")
    
#     args = parser.parse_args()
    
#     if not args.input_dir.is_dir():
#         print(f"[ERROR] Not a directory: {args.input_dir}", file=sys.stderr)
#         sys.exit(1)
    
#     # Find Word documents
#     word_files = [
#         f for f in args.input_dir.iterdir()
#         if f.suffix.lower() in (".docx", ".doc") and not f.name.startswith("~$")
#     ]
    
#     if not word_files:
#         print(f"[WARN] No Word documents found in {args.input_dir}", file=sys.stderr)
#         return
    
#     print(f"[INFO] Found {len(word_files)} Word document(s) to process")
    
#     total_rows = 0
    
#     if args.split:
#         # Process each document into separate Excel files
#         for doc_file in word_files:
#             doc_file = _convert_doc_to_docx_if_needed(doc_file, args.convert_doc, args.scratch_dir)
#             if doc_file.suffix.lower() == ".doc":
#                 continue
            
#             output_file = args.out.parent / f"{args.out.stem}_{doc_file.stem}{args.out.suffix}"
#             shutil.copy2(args.template, output_file)
            
#             rows = _process_single_docx(
#                 doc_file, output_file, args.sheet, args.mapping, output_file,
#                 replace=True, verbose=args.verbose
#             )
#             total_rows += rows
#     else:
#         # Process all documents into single Excel file
#         shutil.copy2(args.template, args.out)
        
#         for i, doc_file in enumerate(word_files):
#             doc_file = _convert_doc_to_docx_if_needed(doc_file, args.convert_doc, args.scratch_dir)
#             if doc_file.suffix.lower() == ".doc":
#                 continue
            
#             rows = _process_single_docx(
#                 doc_file, args.out, args.sheet, args.mapping, args.out,
#                 replace=(args.replace and i == 0), verbose=args.verbose
#             )
#             total_rows += rows
    
#     print(f"[DONE] Total rows processed: {total_rows}")


# if __name__ == "__main__":
#     main()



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

# IMPORTS FOR HYPERLINK SUPPORT
from openpyxl.worksheet.hyperlink import Hyperlink
import zipfile
import xml.etree.ElementTree as ET
import win32com.client as win32
from openpyxl.comments import Comment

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


def _trim_whitespace(img: PILImage.Image, bg_color=(255, 255, 255), tol: int = 30, margin: int = 3) -> PILImage.Image:
    """Crop away near-white borders with tolerance and margin"""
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
    return pixels * 0.75  # Excel points = pixels * 0.75


def _render_table_to_image_split(
    cells_text: List[List[str]],
    out_path: Path,
    max_rows_per_image: int = 20,  # Show more rows per image
    max_w: int = 2400,  # Very wide for readability
    cell_pad: int = 20,
    col_min_w: int = 350,
    row_h_min: int = 45,
) -> List[Path]:
    """Render a table as multiple images if needed"""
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
                    # Estimate width needed (10 pixels per character average)
                    content_width = len(max(content.split('\n'), key=len)) * 12
                    max_content_width = max(max_content_width, content_width)
            
            col_width = max(col_min_w, min(max_content_width + cell_pad * 2, 600))
            col_widths.append(col_width)
        
        img_w = sum(col_widths) + cols + 1  # Add border widths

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
                    # Count actual lines and wrapped lines
                    actual_lines = text.count("\n") + 1
                    chars_per_line = max(1, (col_widths[c] - 2 * cell_pad) // 12)
                    wrapped_lines = sum(math.ceil(len(line) / chars_per_line) for line in text.split('\n'))
                    total_lines = max(actual_lines, wrapped_lines)
                    required_height = total_lines * line_h + cell_pad * 2
                    max_height = max(max_height, required_height)
            row_heights.append(max_height)

        img_h = sum(row_heights) + rows + 1  # Add border heights

        # Create image with white background
        img = PILImage.new("RGB", (img_w, img_h), "white")
        draw = ImageDraw.Draw(img)

        # Professional color scheme
        colors = {
            'header_bg': "#1E40AF",  # Deep blue
            'header_text': "#FFFFFF",  # White
            'row_bg_odd': "#FFFFFF",  # White
            'row_bg_even': "#F0F9FF",  # Very light blue
            'border': "#64748B",  # Slate gray
            'text': "#1E293B",  # Dark slate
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
                            # Fallback for font issues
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


def _extract_cell_images(cell, base_name: str, out_dir: Path) -> List[Path]:
    """Extract all images from a Word cell"""
    out_dir.mkdir(parents=True, exist_ok=True)
    saved = []
    img_idx = 0

    # Extract all types of images
    for blip in cell._tc.findall(".//a:blip", namespaces=NS):
        rId = blip.get(qn("r:embed"))
        if rId:
            saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
            img_idx += 1

    for imagedata in cell._tc.findall(".//v:imagedata", namespaces=NS):
        rId = imagedata.get(qn("r:id"))
        if rId:
            saved.extend(_save_related_image(cell, rId, base_name, out_dir, img_idx))
            img_idx += 1

    return saved


def _save_related_image(cell, rId, base_name, out_dir, img_idx):
    """Extract and save image from Word document"""
    saved = []
    try:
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

        # Convert EMF/WMF to PNG for Excel compatibility
        if ext in [".emf", ".wmf"]:
            png_path = out_dir / f"{base_name}_img{img_idx}.png"
            try:
                img = PILImage.open(out_path)
                img.save(png_path, "PNG")
                saved.append(png_path)
            except:
                saved.append(out_path)
        else:
            saved.append(out_path)

        print(f"[INFO] Extracted image: {out_path}")
    except Exception as e:
        print(f"[WARN] Failed to extract image: {e}", file=sys.stderr)

    return saved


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
                    
                    if target and ('embedding' in target.lower() or 'package' in rel_type.lower()):
                        relationships[rel_id] = {
                            'target': target,
                            'type': rel_type,
                            'filename': target.split('/')[-1] if '/' in target else target,
                            'is_excel': target.lower().endswith(('.xlsx', '.xls'))
                        }
            except Exception as e:
                print(f"[WARN] Error reading embedded file relationships: {e}")
    except Exception as e:
        print(f"[WARN] Error opening docx file: {e}")
    
    return relationships


def _extract_embedded_files(docx_path: Path, output_dir: Path, embedded_files: Dict) -> Dict[str, Path]:
    """Extract embedded files from Word document"""
    extracted = {}
    output_dir.mkdir(parents=True, exist_ok=True)
    
    try:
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
    except Exception as e:
        print(f"[WARN] Error extracting embedded files: {e}")
    
    return extracted


def _extract_cell_hyperlinks(cell, embedded_files: Dict) -> List[HyperlinkInfo]:
    """Extract hyperlinks from a Word cell"""
    hyperlinks = []
    
    try:
        tc = cell._tc
        
        # Look for traditional hyperlinks
        for hyperlink_elem in tc.findall(".//w:hyperlink", NS):
            link_info = HyperlinkInfo()
            link_info.object_type = "hyperlink"
            
            rel_id = hyperlink_elem.get(qn("r:id"))
            if rel_id:
                link_info.rel_id = rel_id
            
            anchor = hyperlink_elem.get(qn("w:anchor"))
            if anchor:
                link_info.url = f"#{anchor}"
            
            tooltip = hyperlink_elem.get(qn("w:tooltip"))
            if tooltip:
                link_info.tooltip = tooltip
            
            text_elements = hyperlink_elem.findall(".//w:t", NS)
            text_parts = [t.text for t in text_elements if t.text]
            link_info.text = "".join(text_parts)
            
            if link_info.text or link_info.url:
                hyperlinks.append(link_info)
        
        # Look for embedded objects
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
    except Exception as e:
        print(f"[WARN] Failed to extract hyperlinks: {e}")
    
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
    embedded_images = _extract_cell_images(cell, base, image_out_dir)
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
        return [], [], [], []

    if image_out_dir is None:
        image_out_dir = docx_path.parent / "images"
    image_out_dir.mkdir(parents=True, exist_ok=True)

    embedded_files = _get_embedded_file_relationships(docx_path)
    vprint(verbose, f"[DEBUG] Found {len(embedded_files)} embedded files")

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
            
            if header_keywords:
                header_norm = {_normalize(h) for h in table_headers}
                required_norm = {_normalize(k) for k in header_keywords}
                if required_norm.issubset(header_norm):
                    should_process = True
            else:
                should_process = True

        if should_process and len(table.rows) > 1:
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
    except:
        print(f"[WARN] pywin32 not available; cannot convert .doc: {path}", file=sys.stderr)
        return path

    target_dir = scratch_dir or Path(tempfile.gettempdir())
    target_dir.mkdir(parents=True, exist_ok=True)
    out_file = target_dir / f"{path.stem}.docx"

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    doc = None
    
    try:
        for attempt in range(3):
            try:
                doc = word.Documents.Open(str(path.resolve()), ConfirmConversions=False, ReadOnly=False)
                doc.SaveAs2(str(out_file), FileFormat=16)
                print(f"[INFO] Converted {path} → {out_file}")
                return out_file
            except Exception as e:
                print(f"[WARN] Attempt {attempt+1} failed for {path}: {e}")
                time.sleep(2)
            finally:
                if doc:
                    try:
                        doc.Close(False)
                    except:
                        pass
                    doc = None
        return path
    finally:
        word.Quit()


def _add_image_to_cell(ws, img_path: Path, col_idx: int, row_idx: int, 
                       offset_y: int = 0, max_width: int = None, max_height: int = None,
                       hyperlink: str = None) -> int:
    """Add image to cell with optional hyperlink and return new Y offset"""
    try:
        xl_img = XLImage(str(img_path))
        
        with PILImage.open(img_path) as pil_img:
            # Trim whitespace
            pil_img = _trim_whitespace(pil_img, tol=20, margin=5)
            w, h = pil_img.size
            
            # Apply max dimensions if specified
            if max_width and max_height:
                scale = min(max_width / w, max_height / h, 1.0)
            else:
                scale = 1.0
            
            new_w, new_h = int(w * scale), int(h * scale)
            
            if scale != 1.0:
                resized = pil_img.resize((new_w, new_h), RESAMPLE)
                bio = io.BytesIO()
                resized.save(bio, format='PNG')
                bio.seek(0)
                xl_img = XLImage(bio)
            
            xl_img.width, xl_img.height = new_w, new_h
        
        # Set hyperlink if provided
        if hyperlink:
            xl_img.hyperlink = hyperlink
        
        # Position the image
        marker = AnchorMarker(
            col=col_idx - 1,
            colOff=pixels_to_EMU(10),
            row=row_idx - 1,
            rowOff=pixels_to_EMU(offset_y),
        )
        
        size = XDRPositiveSize2D(
            cx=pixels_to_EMU(xl_img.width),
            cy=pixels_to_EMU(xl_img.height)
        )
        
        xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
        ws.add_image(xl_img)
        
        # Return new Y offset
        return offset_y + xl_img.height + 15
        
    except Exception as e:
        print(f"[ERROR] Failed to add image: {e}")
        return offset_y


def _process_single_docx(
    docx_path: Path, template: Path, sheet: str, mapping: Path, out: Path, 
    replace: bool, verbose: bool = False
) -> int:
    """Process a single Word document and write to Excel with proper formatting"""
    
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

    # Extract embedded files
    embedded_files = _get_embedded_file_relationships(docx_path)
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

    # Column widths configuration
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

        # Calculate total rows needed
        total_rows_needed = max(max_splits, len(table_images_to_add), 1)

        # Write rows
        for split_idx in range(total_rows_needed):
            excel_row = start_row + rows_written
            is_continuation = split_idx > 0
            
            # Track heights for responsive row sizing
            content_heights = {}

            # Write text values
            for spec in excel_specs:
                excel_col_name = spec["name"]
                excel_col_idx = header_map.get(_normalize(excel_col_name))
                if not excel_col_idx:
                    continue

                splits = text_splits.get(excel_col_name, [""])
                
                if split_idx < len(splits):
                    value = splits[split_idx]
                else:
                    value = ""

                if is_continuation and excel_col_name == "Test Set / Description":
                    if value:
                        value = f"(continued...)\n{value}"

                ws.cell(excel_row, excel_col_idx).value = value
                
                # Track text height
                if value:
                    col_width = column_widths.get(excel_col_name, 50)
                    lines = _lines_needed(value, col_width)
                    content_heights[excel_col_name] = lines * 15

            # Add table images to Requirement column
            table_img_height = 0
            if req_col_idx and split_idx < len(table_images_to_add):
                # Calculate text height for offset
                req_text = text_splits.get("Requirement", [""])[split_idx] if split_idx < len(text_splits.get("Requirement", [])) else ""
                text_lines = _lines_needed(req_text, column_widths.get("Requirement", 100))
                text_offset = max(text_lines * 15 + 10, 30)
                
                # Add table image
                img_path = table_images_to_add[split_idx]
                new_offset = _add_image_to_cell(
                    ws, img_path, req_col_idx, excel_row,
                    offset_y=text_offset,
                    max_width=900,  # Large table images
                    max_height=1000
                )
                table_img_height = new_offset
                content_heights["Requirement_img"] = table_img_height

            # Add embedded images and hyperlinks to Notes column - SIMPLIFIED APPROACH
            notes_height = 0
            if split_idx == 0:
                notes_col_idx = header_map.get(_normalize("Notes"))
                if notes_col_idx:
                    # Collect all embedded files for this row
                    embedded_items = []
                    
                    for col_i, col_imgs in enumerate(img_row):
                        links = hyperlink_row[col_i] if col_i < len(hyperlink_row) else []
                        embedded_imgs = col_imgs.get("embedded", [])
                        
                        # Match images with embedded files
                        for img_path in embedded_imgs:
                            for hl in links:
                                if hl.object_type == "embedded_file":
                                    file_path = extracted_embedded_files.get(hl.rel_id)
                                    if file_path and file_path.exists():
                                        embedded_items.append({
                                            'image': img_path,
                                            'file_path': file_path,
                                            'file_name': hl.text or file_path.name
                                        })
                                        break
                    
                    # Add icons and create hyperlink text
                    if embedded_items:
                        # Add small icons vertically stacked
                        y_offset = 5
                        for item in embedded_items[:3]:  # Limit to 3 icons to save space
                            try:
                                with PILImage.open(item['image']) as pil_img:
                                    pil_img = _trim_whitespace(pil_img, tol=30, margin=2)
                                    
                                    # Very small icon size
                                    icon_size = 30
                                    w, h = pil_img.size
                                    scale = min(icon_size / w, icon_size / h, 1.0)
                                    new_w, new_h = int(w * scale), int(h * scale)
                                    
                                    resized = pil_img.resize((new_w, new_h), RESAMPLE)
                                    bio = io.BytesIO()
                                    resized.save(bio, format='PNG')
                                    bio.seek(0)
                                    
                                    xl_img = XLImage(bio)
                                    xl_img.width, xl_img.height = new_w, new_h
                                    
                                    # Position icon
                                    marker = AnchorMarker(
                                        col=notes_col_idx - 1,
                                        colOff=pixels_to_EMU(5),
                                        row=excel_row - 1,
                                        rowOff=pixels_to_EMU(y_offset),
                                    )
                                    size = XDRPositiveSize2D(
                                        cx=pixels_to_EMU(xl_img.width),
                                        cy=pixels_to_EMU(xl_img.height)
                                    )
                                    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
                                    ws.add_image(xl_img)
                                    
                                    y_offset += new_h + 2
                            except Exception as e:
                                print(f"[WARN] Could not add icon: {e}")
                        
                        # Create clickable hyperlink using Excel formula
                        # This makes the text actually clickable
                        if embedded_items[0]['file_path'].exists():
                            file_url = str(embedded_items[0]['file_path'].absolute()).replace('\\', '/')
                            display_text = embedded_items[0]['file_name']
                            
                            # Use HYPERLINK formula for clickable text
                            hyperlink_formula = f'=HYPERLINK("file:///{file_url}","{display_text}")'
                            ws.cell(excel_row, notes_col_idx).value = hyperlink_formula
                            
                            # If multiple files, add them in comment
                            if len(embedded_items) > 1:
                                other_files = [item['file_name'] for item in embedded_items[1:]]
                                comment_text = "Additional files:\n" + "\n".join(other_files)
                                ws.cell(excel_row, notes_col_idx).comment = Comment(comment_text, "System")
                        
                        # Calculate height based on icons
                        notes_height = y_offset + 20
                    
                    content_heights["Notes"] = notes_height

            # Apply row color
            row_color_index = rows_written % 2
            fill_color = gray_fill if row_color_index == 0 else white_fill
            for col_idx in header_map.values():
                ws.cell(excel_row, col_idx).fill = fill_color

            # Set responsive row height based on actual content - FIXED
            actual_height = 30  # Base minimum height
            
            # Calculate height based on text content
            for spec in excel_specs:
                col_name = spec["name"]
                col_idx = header_map.get(_normalize(col_name))
                if col_idx and split_idx < len(text_splits.get(col_name, [])):
                    text_val = text_splits[col_name][split_idx]
                    if text_val:
                        col_width = column_widths.get(col_name, 50)
                        lines = _lines_needed(text_val, col_width)
                        text_height = lines * 15 + 5  # Reduced padding
                        actual_height = max(actual_height, text_height)
            
            # Add table image height if present
            if table_img_height > 0:
                # Table images need their space plus text above
                req_text_height = content_heights.get("Requirement", 0)
                total_req_height = req_text_height + (table_img_height - req_text_height) * 0.75
                actual_height = max(actual_height, total_req_height)
            
            # Add notes height if present (images + text)
            if notes_height > 0:
                # Convert pixel height to row height units more accurately
                notes_row_height = notes_height * 0.75  # Better conversion factor
                actual_height = max(actual_height, notes_row_height)
            
            # Set final height with tight bounds
            final_height = min(max(actual_height, 25), 600)  # Reduced max from 1000
            
            ws.row_dimensions[excel_row].height = final_height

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