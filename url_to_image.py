#!/usr/bin/env python3
"""
URL to Image Converter for DOCX files

This script scans a .docx file for image URLs, downloads the images,
and replaces the URL text with the actual embedded images.

Usage:
    python url_to_image.py input.docx output.docx [--pattern REGEX]

Requirements:
    pip install requests Pillow

Example:
    python url_to_image.py document.docx document_with_images.docx
    python url_to_image.py document.docx output.docx --pattern "https://clay-screenshot.*\.png"
"""

import argparse
import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import requests
from PIL import Image
from io import BytesIO
from urllib.parse import urlparse

# XML namespaces used in OOXML
NAMESPACES = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'ct': 'http://schemas.openxmlformats.org/package/2006/content-types',
}

# Register namespaces to preserve prefixes
for prefix, uri in NAMESPACES.items():
    ET.register_namespace(prefix, uri)

# Additional namespaces that may appear
ET.register_namespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
ET.register_namespace('w14', 'http://schemas.microsoft.com/office/word/2010/wordml')
ET.register_namespace('w15', 'http://schemas.microsoft.com/office/word/2012/wordml')
ET.register_namespace('wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape')
ET.register_namespace('wpg', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')
ET.register_namespace('wpc', 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas')
ET.register_namespace('wp14', 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing')

# Default URL pattern (matches common image URLs)
DEFAULT_URL_PATTERN = r'https?://[^\s<>"]+\.(?:png|jpg|jpeg|gif|bmp|webp)'


def extract_docx(docx_path: str, extract_dir: str) -> None:
    """Extract a .docx file to a directory."""
    with zipfile.ZipFile(docx_path, 'r') as zf:
        zf.extractall(extract_dir)


def create_docx(source_dir: str, output_path: str) -> None:
    """Create a .docx file from a directory."""
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(source_dir):
            for file in files:
                file_path = os.path.join(root, file)
                arc_name = os.path.relpath(file_path, source_dir)
                zf.write(file_path, arc_name)


def download_image(url: str, timeout: int = 30) -> tuple[bytes, str]:
    """
    Download an image from a URL.
    Returns (image_data, extension).
    """
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    }
    
    response = requests.get(url, headers=headers, timeout=timeout)
    response.raise_for_status()
    
    # Determine image type
    content_type = response.headers.get('Content-Type', '')
    
    # Try to get extension from content type
    ext_map = {
        'image/png': 'png',
        'image/jpeg': 'jpeg',
        'image/jpg': 'jpg',
        'image/gif': 'gif',
        'image/bmp': 'bmp',
        'image/webp': 'webp',
    }
    
    ext = ext_map.get(content_type.split(';')[0].strip())
    
    if not ext:
        # Try from URL
        parsed = urlparse(url)
        path_ext = Path(parsed.path).suffix.lower().lstrip('.')
        if path_ext in ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp']:
            ext = path_ext
        else:
            # Default to png
            ext = 'png'
    
    return response.content, ext


def get_image_dimensions(image_data: bytes) -> tuple[int, int]:
    """Get image dimensions in pixels."""
    img = Image.open(BytesIO(image_data))
    return img.size  # (width, height)


def pixels_to_emus(pixels: int, dpi: int = 96) -> int:
    """Convert pixels to EMUs (English Metric Units). 914400 EMUs = 1 inch."""
    inches = pixels / dpi
    return int(inches * 914400)


def get_next_rid(rels_path: str) -> tuple[int, ET.Element]:
    """Get the next available relationship ID and the rels tree."""
    tree = ET.parse(rels_path)
    root = tree.getroot()
    
    max_rid = 0
    for rel in root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
        rid = rel.get('Id', '')
        if rid.startswith('rId'):
            try:
                num = int(rid[3:])
                max_rid = max(max_rid, num)
            except ValueError:
                pass
    
    return max_rid + 1, tree


def add_image_relationship(rels_path: str, image_filename: str) -> str:
    """Add an image relationship and return the rId."""
    next_rid, tree = get_next_rid(rels_path)
    root = tree.getroot()
    
    rid = f'rId{next_rid}'
    
    rel = ET.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
    rel.set('Id', rid)
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    rel.set('Target', f'media/{image_filename}')
    
    tree.write(rels_path, xml_declaration=True, encoding='UTF-8')
    
    return rid


def ensure_content_type(content_types_path: str, extension: str) -> None:
    """Ensure the content type for an image extension is registered."""
    tree = ET.parse(content_types_path)
    root = tree.getroot()
    
    content_type_map = {
        'png': 'image/png',
        'jpg': 'image/jpeg',
        'jpeg': 'image/jpeg',
        'gif': 'image/gif',
        'bmp': 'image/bmp',
        'webp': 'image/webp',
    }
    
    ct = content_type_map.get(extension.lower(), f'image/{extension}')
    
    # Check if extension already registered
    for default in root.findall('.//{http://schemas.openxmlformats.org/package/2006/content-types}Default'):
        if default.get('Extension', '').lower() == extension.lower():
            return
    
    # Add new default
    default = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Default')
    default.set('Extension', extension)
    default.set('ContentType', ct)
    root.insert(0, default)
    
    tree.write(content_types_path, xml_declaration=True, encoding='UTF-8')


def create_image_xml(rid: str, width_emu: int, height_emu: int, image_name: str, img_id: int) -> ET.Element:
    """Create the XML element for an inline image."""
    
    # Create drawing element
    drawing = ET.Element(f'{{{NAMESPACES["w"]}}}drawing')
    
    # Inline element
    inline = ET.SubElement(drawing, f'{{{NAMESPACES["wp"]}}}inline')
    inline.set('distT', '0')
    inline.set('distB', '0')
    inline.set('distL', '0')
    inline.set('distR', '0')
    
    # Extent
    extent = ET.SubElement(inline, f'{{{NAMESPACES["wp"]}}}extent')
    extent.set('cx', str(width_emu))
    extent.set('cy', str(height_emu))
    
    # Effect extent
    effect_extent = ET.SubElement(inline, f'{{{NAMESPACES["wp"]}}}effectExtent')
    effect_extent.set('l', '0')
    effect_extent.set('t', '0')
    effect_extent.set('r', '0')
    effect_extent.set('b', '0')
    
    # Doc properties
    doc_pr = ET.SubElement(inline, f'{{{NAMESPACES["wp"]}}}docPr')
    doc_pr.set('id', str(img_id))
    doc_pr.set('name', image_name)
    doc_pr.set('descr', image_name)
    
    # CNvGraphicFramePr
    cnv_graphic = ET.SubElement(inline, f'{{{NAMESPACES["wp"]}}}cNvGraphicFramePr')
    graphic_locks = ET.SubElement(cnv_graphic, f'{{{NAMESPACES["a"]}}}graphicFrameLocks')
    graphic_locks.set('noChangeAspect', '1')
    
    # Graphic
    graphic = ET.SubElement(inline, f'{{{NAMESPACES["a"]}}}graphic')
    graphic_data = ET.SubElement(graphic, f'{{{NAMESPACES["a"]}}}graphicData')
    graphic_data.set('uri', 'http://schemas.openxmlformats.org/drawingml/2006/picture')
    
    # Picture
    pic = ET.SubElement(graphic_data, f'{{{NAMESPACES["pic"]}}}pic')
    
    # nvPicPr
    nv_pic_pr = ET.SubElement(pic, f'{{{NAMESPACES["pic"]}}}nvPicPr')
    c_nv_pr = ET.SubElement(nv_pic_pr, f'{{{NAMESPACES["pic"]}}}cNvPr')
    c_nv_pr.set('id', str(img_id))
    c_nv_pr.set('name', image_name)
    c_nv_pic_pr = ET.SubElement(nv_pic_pr, f'{{{NAMESPACES["pic"]}}}cNvPicPr')
    
    # blipFill
    blip_fill = ET.SubElement(pic, f'{{{NAMESPACES["pic"]}}}blipFill')
    blip = ET.SubElement(blip_fill, f'{{{NAMESPACES["a"]}}}blip')
    blip.set(f'{{{NAMESPACES["r"]}}}embed', rid)
    stretch = ET.SubElement(blip_fill, f'{{{NAMESPACES["a"]}}}stretch')
    fill_rect = ET.SubElement(stretch, f'{{{NAMESPACES["a"]}}}fillRect')
    
    # spPr
    sp_pr = ET.SubElement(pic, f'{{{NAMESPACES["pic"]}}}spPr')
    xfrm = ET.SubElement(sp_pr, f'{{{NAMESPACES["a"]}}}xfrm')
    off = ET.SubElement(xfrm, f'{{{NAMESPACES["a"]}}}off')
    off.set('x', '0')
    off.set('y', '0')
    ext = ET.SubElement(xfrm, f'{{{NAMESPACES["a"]}}}ext')
    ext.set('cx', str(width_emu))
    ext.set('cy', str(height_emu))
    
    prst_geom = ET.SubElement(sp_pr, f'{{{NAMESPACES["a"]}}}prstGeom')
    prst_geom.set('prst', 'rect')
    av_lst = ET.SubElement(prst_geom, f'{{{NAMESPACES["a"]}}}avLst')
    
    return drawing


def find_and_replace_urls(
    extract_dir: str,
    url_pattern: str,
    max_width: int = 600,
    verbose: bool = True
) -> int:
    """
    Find URLs in document.xml and replace them with images.
    Returns the number of replacements made.
    """
    document_path = os.path.join(extract_dir, 'word', 'document.xml')
    rels_path = os.path.join(extract_dir, 'word', '_rels', 'document.xml.rels')
    content_types_path = os.path.join(extract_dir, '[Content_Types].xml')
    media_dir = os.path.join(extract_dir, 'word', 'media')
    
    # Ensure media directory exists
    os.makedirs(media_dir, exist_ok=True)
    
    # Parse document
    tree = ET.parse(document_path)
    root = tree.getroot()
    
    # Compile URL pattern
    pattern = re.compile(url_pattern, re.IGNORECASE)
    
    # Find all text elements
    replacements = 0
    img_counter = 1
    
    # We need to find paragraphs containing URLs and replace the text runs
    for paragraph in root.iter(f'{{{NAMESPACES["w"]}}}p'):
        # Collect all text in this paragraph to find URLs
        text_runs = []
        for run in paragraph.findall(f'.//{{{NAMESPACES["w"]}}}r'):
            for text_elem in run.findall(f'{{{NAMESPACES["w"]}}}t'):
                if text_elem.text:
                    text_runs.append((run, text_elem, text_elem.text))
        
        # Combine text to find URLs
        full_text = ''.join(t[2] for t in text_runs)
        urls = pattern.findall(full_text)
        
        if not urls:
            continue
        
        for url in urls:
            if verbose:
                print(f"Found URL: {url}")
            
            try:
                # Download image
                image_data, ext = download_image(url)
                if verbose:
                    print(f"  Downloaded: {len(image_data)} bytes, type: {ext}")
                
                # Get dimensions
                width_px, height_px = get_image_dimensions(image_data)
                if verbose:
                    print(f"  Dimensions: {width_px}x{height_px}")
                
                # Scale if too wide
                if width_px > max_width:
                    scale = max_width / width_px
                    width_px = max_width
                    height_px = int(height_px * scale)
                    if verbose:
                        print(f"  Scaled to: {width_px}x{height_px}")
                
                # Convert to EMUs
                width_emu = pixels_to_emus(width_px)
                height_emu = pixels_to_emus(height_px)
                
                # Save image
                image_filename = f'image{img_counter}.{ext}'
                image_path = os.path.join(media_dir, image_filename)
                with open(image_path, 'wb') as f:
                    f.write(image_data)
                if verbose:
                    print(f"  Saved as: {image_filename}")
                
                # Add relationship
                rid = add_image_relationship(rels_path, image_filename)
                if verbose:
                    print(f"  Relationship ID: {rid}")
                
                # Ensure content type is registered
                ensure_content_type(content_types_path, ext)
                
                # Create image XML
                drawing = create_image_xml(rid, width_emu, height_emu, image_filename, img_counter)
                
                # Find and replace the URL text with the image
                # We need to find the run(s) containing this URL
                for run, text_elem, text in text_runs:
                    if url in text:
                        # Replace the text with just what's before and after the URL
                        before = text[:text.find(url)]
                        after = text[text.find(url) + len(url):]
                        
                        if before or after:
                            # There's other text, we need to be careful
                            text_elem.text = before + after
                            if not text_elem.text:
                                # Remove empty text element
                                run.remove(text_elem)
                        else:
                            # The whole text element is the URL, replace run content
                            # Remove the text element
                            run.remove(text_elem)
                        
                        # Add drawing to the run
                        run.append(drawing)
                        break
                
                img_counter += 1
                replacements += 1
                if verbose:
                    print(f"  Replaced successfully!")
                
            except Exception as e:
                print(f"  Error processing {url}: {e}")
                continue
    
    # Save modified document
    tree.write(document_path, xml_declaration=True, encoding='UTF-8')
    
    return replacements


def process_docx(
    input_path: str,
    output_path: str,
    url_pattern: str = DEFAULT_URL_PATTERN,
    max_width: int = 600,
    verbose: bool = True
) -> int:
    """
    Process a .docx file, replacing URLs with actual images.
    Returns the number of replacements made.
    """
    if verbose:
        print(f"Processing: {input_path}")
        print(f"URL pattern: {url_pattern}")
        print()
    
    with tempfile.TemporaryDirectory() as temp_dir:
        extract_dir = os.path.join(temp_dir, 'extracted')
        
        # Extract
        extract_docx(input_path, extract_dir)
        if verbose:
            print("Extracted document")
        
        # Find and replace URLs
        replacements = find_and_replace_urls(
            extract_dir, 
            url_pattern,
            max_width=max_width,
            verbose=verbose
        )
        
        if verbose:
            print(f"\nTotal replacements: {replacements}")
        
        # Create output
        create_docx(extract_dir, output_path)
        if verbose:
            print(f"Saved to: {output_path}")
    
    return replacements


def main():
    parser = argparse.ArgumentParser(
        description='Replace image URLs in a .docx file with actual embedded images.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s document.docx output.docx
  %(prog)s document.docx output.docx --pattern "https://.*\\.png"
  %(prog)s document.docx output.docx --max-width 800
  %(prog)s document.docx output.docx --quiet
        """
    )
    
    parser.add_argument('input', help='Input .docx file')
    parser.add_argument('output', help='Output .docx file')
    parser.add_argument(
        '--pattern', '-p',
        default=DEFAULT_URL_PATTERN,
        help=f'Regex pattern to match URLs (default: {DEFAULT_URL_PATTERN})'
    )
    parser.add_argument(
        '--max-width', '-w',
        type=int,
        default=600,
        help='Maximum image width in pixels (default: 600)'
    )
    parser.add_argument(
        '--quiet', '-q',
        action='store_true',
        help='Suppress output'
    )
    
    args = parser.parse_args()
    
    if not os.path.exists(args.input):
        print(f"Error: Input file not found: {args.input}")
        return 1
    
    try:
        replacements = process_docx(
            args.input,
            args.output,
            url_pattern=args.pattern,
            max_width=args.max_width,
            verbose=not args.quiet
        )
        
        if replacements == 0:
            print("No URLs found matching the pattern.")
            return 0
        
        return 0
        
    except Exception as e:
        print(f"Error: {e}")
        return 1


if __name__ == '__main__':
    exit(main())