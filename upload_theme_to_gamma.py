#!/usr/bin/env python3
r"""
Upload a theme file to Gamma.app

This script converts a .docx file to .pptx (if needed) and uploads it
to Gamma as a new theme using browser automation.

Usage:
    1. Start Chrome with remote debugging:
       /Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome \
           --remote-debugging-port=9222 \
           --user-data-dir=/tmp/chrome-debug-profile

    2. Log into gamma.app in that browser

    3. Run this script:
       python upload_theme_to_gamma.py input.docx
       python upload_theme_to_gamma.py input.pptx

Requirements:
    pip install python-pptx playwright
    playwright install chromium
"""

import argparse
import os
import sys
import tempfile
import zipfile
import shutil
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from playwright.sync_api import sync_playwright
import time


def convert_docx_to_pptx(docx_path: str, pptx_path: str) -> None:
    """
    Convert a .docx file to .pptx format.

    This is a basic conversion that extracts images and text from the docx
    and places them into a PowerPoint presentation.
    """
    from xml.etree import ElementTree as ET

    # OOXML namespaces
    namespaces = {
        'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    }

    # Create a new presentation
    prs = Presentation()
    prs.slide_width = Inches(13.333)  # 16:9 aspect ratio
    prs.slide_height = Inches(7.5)

    # Extract docx to temp directory
    with tempfile.TemporaryDirectory() as temp_dir:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            zf.extractall(temp_dir)

        # Parse relationships to find images
        rels_path = os.path.join(temp_dir, 'word', '_rels', 'document.xml.rels')
        image_rels = {}

        if os.path.exists(rels_path):
            rels_tree = ET.parse(rels_path)
            rels_root = rels_tree.getroot()
            for rel in rels_root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                rel_type = rel.get('Type', '')
                if 'image' in rel_type:
                    rid = rel.get('Id')
                    target = rel.get('Target')
                    if rid and target:
                        image_rels[rid] = os.path.join(temp_dir, 'word', target)

        # Parse document.xml
        doc_path = os.path.join(temp_dir, 'word', 'document.xml')
        tree = ET.parse(doc_path)
        root = tree.getroot()

        # Find all images referenced in the document
        images = []
        for blip in root.iter(f'{{{namespaces["a"]}}}blip'):
            embed = blip.get(f'{{{namespaces["r"]}}}embed')
            if embed and embed in image_rels:
                images.append(image_rels[embed])

        # Create slides with images
        blank_layout = prs.slide_layouts[6]  # Blank layout

        if images:
            for img_path in images:
                if os.path.exists(img_path):
                    slide = prs.slides.add_slide(blank_layout)
                    # Add image centered on slide
                    left = Inches(0.5)
                    top = Inches(0.5)
                    width = Inches(12.333)
                    slide.shapes.add_picture(img_path, left, top, width=width)
        else:
            # No images found, create a single blank slide
            prs.slides.add_slide(blank_layout)

    prs.save(pptx_path)
    print(f"Converted to: {pptx_path}")


def upload_to_gamma(pptx_path: str, theme_name: str = None, debug_port: int = 9222) -> bool:
    """
    Upload a .pptx file to Gamma as a new theme.

    Requires Chrome to be running with remote debugging enabled.
    """
    if theme_name is None:
        theme_name = Path(pptx_path).stem

    # Convert to absolute path
    pptx_path = os.path.abspath(pptx_path)

    print(f"Uploading theme: {theme_name}")
    print(f"File: {pptx_path}")
    print(f"Connecting to Chrome on port {debug_port}...")

    with sync_playwright() as pw:
        try:
            # Connect to existing Chrome instance
            browser = pw.chromium.connect_over_cdp(f"http://localhost:{debug_port}")
            print("Connected to Chrome")

            # Get the first context (existing browser session)
            contexts = browser.contexts
            if not contexts:
                print("Error: No browser contexts found. Make sure you have a tab open.")
                return False

            context = contexts[0]

            # Create a new page or use existing one on gamma.app
            page = None
            for pg in context.pages:
                if 'gamma.app' in pg.url:
                    page = pg
                    break

            if page is None:
                page = context.new_page()

            # Step 1: Navigate to gamma.app
            print("Navigating to gamma.app...")
            page.goto('https://gamma.app')
            page.wait_for_load_state('domcontentloaded')
            time.sleep(3)  # Give the SPA time to render

            # Step 2: Click "Library" in the left sidebar (it's an icon with text below)
            print("Clicking 'Library' in sidebar...")
            # The sidebar has icon buttons - Library is one of them
            # Try multiple selectors to find it
            library_selectors = [
                'aside >> text=Library',
                'div[role="navigation"] >> text=Library',
                'text=Library >> nth=0',
                ':text("Library")',
            ]
            library_btn = None
            for selector in library_selectors:
                try:
                    btn = page.locator(selector).first
                    if btn.is_visible(timeout=2000):
                        library_btn = btn
                        break
                except:
                    continue

            if library_btn is None:
                raise Exception("Could not find Library button in sidebar")

            library_btn.click()
            time.sleep(1)

            # Step 3: Click "Themes" in the Library section
            print("Clicking 'Themes'...")
            themes_btn = page.locator('text=Themes').first
            themes_btn.wait_for(state='visible', timeout=10000)
            themes_btn.click()
            time.sleep(1)

            # Step 4: Click "+ New theme" button
            print("Clicking 'New theme' button...")
            new_theme_btn = page.locator('button:has-text("New theme")').first
            new_theme_btn.wait_for(state='visible', timeout=10000)
            new_theme_btn.click()
            time.sleep(1)

            # Step 5: Click "Import file" card
            print("Clicking 'Import file' option...")
            import_file_card = page.locator('text=Import file').first
            import_file_card.wait_for(state='visible', timeout=10000)
            import_file_card.click()
            time.sleep(1)

            # Step 6: Upload the file
            print("Uploading file...")
            # The file input may be hidden, so we use set_input_files which handles this
            file_input = page.locator('input[type="file"]')
            file_input.set_input_files(pptx_path)

            # Step 7: Wait for file to be processed and click "Save and finish"
            print("Waiting for file to be processed (this may take a minute)...")
            save_finish_btn = page.locator('button:has-text("Save and finish")')
            # Wait up to 90 seconds for the button to appear (file processing can take time)
            save_finish_btn.wait_for(state='visible', timeout=90000)
            print("Clicking 'Save and finish'...")
            save_finish_btn.click()

            # Wait for save to complete
            time.sleep(3)

            print("Theme uploaded successfully!")
            return True

        except Exception as e:
            print(f"Error: {e}")
            print("\nTroubleshooting:")
            print("1. Make sure Chrome is running with: --remote-debugging-port=9222")
            print("2. Make sure you're logged into gamma.app")
            print("3. Try navigating to gamma.app/#themes manually first")
            return False


def main():
    parser = argparse.ArgumentParser(
        description='Upload a theme file to Gamma.app',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=r"""
Before running this script:
  1. Start Chrome with remote debugging:
     /Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome \
         --remote-debugging-port=9222 --user-data-dir=/tmp/chrome-debug-profile

  2. Log into gamma.app in that browser window

  3. Run this script with your file

Examples:
  %(prog)s document_with_images.docx
  %(prog)s presentation.pptx --name "My Custom Theme"
        """
    )

    parser.add_argument('input', help='Input file (.docx or .pptx)')
    parser.add_argument('--name', '-n', help='Theme name (default: filename)')
    parser.add_argument('--port', '-p', type=int, default=9222,
                        help='Chrome remote debugging port (default: 9222)')
    parser.add_argument('--convert-only', action='store_true',
                        help='Only convert docx to pptx, do not upload')

    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"Error: File not found: {args.input}")
        return 1

    input_path = args.input
    input_ext = Path(input_path).suffix.lower()

    # Handle conversion if needed
    if input_ext == '.docx':
        pptx_path = str(Path(input_path).with_suffix('.pptx'))
        print(f"Converting {input_path} to {pptx_path}...")
        convert_docx_to_pptx(input_path, pptx_path)
    elif input_ext == '.pptx':
        pptx_path = input_path
    else:
        print(f"Error: Unsupported file format: {input_ext}")
        print("Supported formats: .docx, .pptx")
        return 1

    if args.convert_only:
        print("Conversion complete. Skipping upload.")
        return 0

    # Upload to Gamma
    theme_name = args.name or Path(pptx_path).stem
    success = upload_to_gamma(pptx_path, theme_name, args.port)

    return 0 if success else 1


if __name__ == '__main__':
    exit(main())
