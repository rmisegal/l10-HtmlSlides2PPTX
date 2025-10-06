#!/usr/bin/env python3
"""
HTML to PowerPoint Converter
=============================
This script converts an HTML presentation into a PowerPoint presentation by:
1. Taking screenshots of each HTML slide using Selenium WebDriver
2. Creating a PowerPoint presentation with each screenshot as a slide

Author: Generated for HTML Presentation Conversion
Date: 2025
"""

import os
import sys
import json
import time
import argparse
from pathlib import Path
from typing import List, Dict
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from pptx import Presentation
from pptx.util import Inches
from PIL import Image


class HTMLToPowerPointConverter:
    """
    Converts HTML presentation slides to PowerPoint format.
    """
    
    def __init__(self, html_folder: str, output_folder: str, width: int = 1280, height: int = 720, full_page: bool = False, split_pages: bool = False):
        """
        Initialize the converter.
        
        Args:
            html_folder: Path to folder containing HTML files
            output_folder: Path to output folder for snapshots and PowerPoint
            width: Width of screenshots in pixels
            height: Height of screenshots in pixels
            full_page: If True, capture full page height and fit into one slide
            split_pages: If True, capture full page and split into multiple slides
        """
        self.html_folder = Path(html_folder).resolve()
        self.output_folder = Path(output_folder).resolve()
        self.snapshots_folder = self.output_folder / "snapshots"
        self.powerpoint_folder = self.output_folder / "powerpoint"
        self.width = width
        self.height = height
        self.full_page = full_page
        self.split_pages = split_pages
        self.driver = None
        
        # Create output directories
        self.snapshots_folder.mkdir(parents=True, exist_ok=True)
        self.powerpoint_folder.mkdir(parents=True, exist_ok=True)
        
        # Parse index.html to get slide order
        self.slides = self._parse_index_html()
        
    def _parse_index_html(self) -> List[Dict[str, str]]:
        """
        Parse index.html to extract slide order and titles.
        
        Returns:
            List of dictionaries with slide information
        """
        index_path = self.html_folder / "index.html"
        
        if not index_path.exists():
            print(f"Warning: index.html not found at {index_path}")
            print("Falling back to alphabetical HTML file listing...")
            return self._get_html_files_fallback()
        
        # Read and parse index.html
        with open(index_path, 'r', encoding='utf-8') as f:
            content = f.read()
        
        # Extract slides array from JavaScript
        slides = []
        try:
            # Find the slides array in the JavaScript code
            start_marker = "const slides = ["
            end_marker = "];"
            
            start_idx = content.find(start_marker)
            if start_idx == -1:
                print("Warning: Could not find slides array in index.html")
                return self._get_html_files_fallback()
            
            start_idx += len(start_marker)
            end_idx = content.find(end_marker, start_idx)
            
            if end_idx == -1:
                print("Warning: Could not find end of slides array")
                return self._get_html_files_fallback()
            
            slides_text = "[" + content[start_idx:end_idx] + "]"
            
            # Parse the JavaScript array (simple parsing)
            import re
            pattern = r'\{\s*id:\s*"([^"]+)",\s*title:\s*"([^"]+)"\s*\}'
            matches = re.findall(pattern, slides_text)
            
            for slide_id, title in matches:
                slides.append({
                    'id': slide_id,
                    'title': title,
                    'filename': f"{slide_id}.html"
                })
            
            print(f"Successfully parsed {len(slides)} slides from index.html")
            
        except Exception as e:
            print(f"Error parsing index.html: {e}")
            return self._get_html_files_fallback()
        
        return slides if slides else self._get_html_files_fallback()
    
    def _get_html_files_fallback(self) -> List[Dict[str, str]]:
        """
        Fallback method to get HTML files alphabetically.
        
        Returns:
            List of dictionaries with slide information
        """
        html_files = sorted([f for f in self.html_folder.glob("*.html") 
                           if f.name != "index.html"])
        
        slides = []
        for idx, html_file in enumerate(html_files, 1):
            slides.append({
                'id': html_file.stem,
                'title': f"Slide {idx}",
                'filename': html_file.name
            })
        
        print(f"Found {len(slides)} HTML files")
        return slides
    
    def _setup_driver(self):
        """
        Set up Chrome WebDriver with appropriate options.
        """
        chrome_options = Options()
        chrome_options.add_argument('--headless')
        chrome_options.add_argument('--no-sandbox')
        chrome_options.add_argument('--disable-dev-shm-usage')
        chrome_options.add_argument('--disable-gpu')
        chrome_options.add_argument(f'--window-size={self.width},{self.height}')
        chrome_options.add_argument('--force-device-scale-factor=1')
        
        # Initialize the driver
        self.driver = webdriver.Chrome(options=chrome_options)
        self.driver.set_window_size(self.width, self.height)
        
        print("Chrome WebDriver initialized successfully")
    
    def _capture_screenshot(self, html_file: str, output_path: str):
        """
        Capture a screenshot of an HTML file.
        
        Args:
            html_file: Path to HTML file
            output_path: Path to save screenshot (or base path for split mode)
        
        Returns:
            List of screenshot paths (multiple if split mode)
        """
        file_url = f"file://{html_file}"
        
        try:
            # Load the page
            self.driver.get(file_url)
            
            # Wait for page to load (wait for body element)
            WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            
            # Additional wait for any animations or dynamic content
            time.sleep(2)
            
            if self.full_page or self.split_pages:
                # Get the full page dimensions
                total_height = self.driver.execute_script(
                    "return Math.max(document.body.scrollHeight, document.body.offsetHeight, "
                    "document.documentElement.clientHeight, document.documentElement.scrollHeight, "
                    "document.documentElement.offsetHeight);"
                )
                
                total_width = self.driver.execute_script(
                    "return Math.max(document.body.scrollWidth, document.body.offsetWidth, "
                    "document.documentElement.clientWidth, document.documentElement.scrollWidth, "
                    "document.documentElement.offsetWidth);"
                )
                
                if self.split_pages:
                    # Split mode: capture in chunks and save multiple images
                    screenshots = []
                    num_parts = (total_height + self.height - 1) // self.height  # Ceiling division
                    
                    for part in range(num_parts):
                        # Scroll to the position
                        scroll_y = part * self.height
                        self.driver.execute_script(f"window.scrollTo(0, {scroll_y});")
                        time.sleep(0.5)
                        
                        # Generate output path for this part
                        base_path = Path(output_path)
                        if num_parts > 1:
                            part_path = base_path.parent / f"{base_path.stem}_part{part+1}{base_path.suffix}"
                        else:
                            part_path = output_path
                        
                        # Take screenshot
                        self.driver.save_screenshot(str(part_path))
                        screenshots.append(str(part_path))
                    
                    if num_parts > 1:
                        print(f"  ✓ Screenshot saved: {Path(output_path).stem} (split into {num_parts} parts, {total_width}x{total_height}px)")
                    else:
                        print(f"  ✓ Screenshot saved: {Path(output_path).name} ({total_width}x{total_height}px)")
                    
                    return screenshots
                    
                else:
                    # Full-page mode: capture entire page in one image
                    self.driver.set_window_size(total_width, total_height)
                    time.sleep(1)
                    
                    self.driver.save_screenshot(output_path)
                    
                    # Reset window size
                    self.driver.set_window_size(self.width, self.height)
                    
                    print(f"  ✓ Screenshot saved: {Path(output_path).name} ({total_width}x{total_height}px)")
                    return [output_path]
            else:
                # Standard fixed viewport mode
                self.driver.save_screenshot(output_path)
                print(f"  ✓ Screenshot saved: {Path(output_path).name}")
                return [output_path]
            
        except Exception as e:
            print(f"  ✗ Error capturing screenshot: {e}")
            raise
    
    def capture_all_slides(self):
        """
        Capture screenshots of all slides.
        """
        print(f"\n{'='*60}")
        print("STEP 1: Capturing Screenshots")
        print(f"{'='*60}\n")
        
        self._setup_driver()
        
        try:
            for idx, slide in enumerate(self.slides, 1):
                html_path = self.html_folder / slide['filename']
                
                if not html_path.exists():
                    print(f"  ✗ Warning: {slide['filename']} not found, skipping...")
                    continue
                
                output_path = self.snapshots_folder / f"slide_{idx:02d}_{slide['id']}.png"
                
                print(f"[{idx}/{len(self.slides)}] Capturing: {slide['title']}")
                screenshot_paths = self._capture_screenshot(str(html_path), str(output_path))
                
                # Store the screenshot paths in slide info (may be multiple if split)
                slide['screenshots'] = screenshot_paths
        
        finally:
            if self.driver:
                self.driver.quit()
                print("\nChrome WebDriver closed")
    
    def create_powerpoint(self, output_filename: str = "presentation.pptx"):
        """
        Create PowerPoint presentation from screenshots.
        
        Args:
            output_filename: Name of output PowerPoint file
        """
        print(f"\n{'='*60}")
        print("STEP 2: Creating PowerPoint Presentation")
        print(f"{'='*60}\n")
        
        # Create presentation
        prs = Presentation()
        
        # Set slide dimensions (16:9 aspect ratio)
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(5.625)
        
        # Add slides with screenshots
        slide_counter = 0
        for idx, slide in enumerate(self.slides, 1):
            if 'screenshots' not in slide:
                print(f"  ✗ Skipping slide {idx}: No screenshots available")
                continue
            
            screenshot_paths = slide['screenshots']
            
            # Handle multiple screenshots (for split mode)
            for part_idx, screenshot_path in enumerate(screenshot_paths, 1):
                if not Path(screenshot_path).exists():
                    print(f"  ✗ Skipping screenshot: {screenshot_path} not found")
                    continue
                
                # Add blank slide
                blank_slide_layout = prs.slide_layouts[6]  # Blank layout
                slide_obj = prs.slides.add_slide(blank_slide_layout)
                
                # Add image to fill the slide
                left = Inches(0)
                top = Inches(0)
                width = prs.slide_width
                height = prs.slide_height
                
                slide_obj.shapes.add_picture(
                    screenshot_path,
                    left, top,
                    width=width,
                    height=height
                )
                
                slide_counter += 1
                
                if len(screenshot_paths) > 1:
                    print(f"[{idx}/{len(self.slides)}] Added slide: {slide['title']} (part {part_idx}/{len(screenshot_paths)})")
                else:
                    print(f"[{idx}/{len(self.slides)}] Added slide: {slide['title']}")
        
        # Save presentation
        output_path = self.powerpoint_folder / output_filename
        prs.save(str(output_path))
        
        print(f"\n✓ PowerPoint presentation saved: {output_path}")
        print(f"  Total slides: {len(prs.slides)}")
        
        return str(output_path)


def main():
    """
    Main function to run the converter.
    """
    print("""
╔═══════════════════════════════════════════════════════════════╗
║                                                               ║
║         HTML to PowerPoint Converter                          ║
║         Version 1.0                                           ║
║                                                               ║
╚═══════════════════════════════════════════════════════════════╝
    """)
    
    # Parse command line arguments
    parser = argparse.ArgumentParser(
        description='Convert HTML presentation to PowerPoint with image snapshots',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Standard mode (fixed viewport 1280x720)
  python html_to_ppt.py html_files output
  
  # Full-page mode (capture entire page height, fit into one slide)
  python html_to_ppt.py html_files output --full-page
  
  # Split mode (capture full page, split into multiple slides)
  python html_to_ppt.py html_files output --split-pages
  
  # Custom dimensions
  python html_to_ppt.py html_files output --width 1920 --height 1080
        """
    )
    
    parser.add_argument('html_folder', 
                        help='Path to folder containing HTML presentation files')
    parser.add_argument('output_folder', 
                        help='Path to output folder for snapshots and PowerPoint')
    parser.add_argument('--full-page', '-f', 
                        action='store_true',
                        help='Capture full page height and fit into one slide')
    parser.add_argument('--split-pages', '-s',
                        action='store_true',
                        help='Capture full page height and split into multiple slides')
    parser.add_argument('--width', '-w', 
                        type=int, 
                        default=1280,
                        help='Screenshot width in pixels (default: 1280)')
    parser.add_argument('--height', '-ht', 
                        type=int, 
                        default=720,
                        help='Screenshot height in pixels (default: 720)')
    
    args = parser.parse_args()
    
    # Validate input folder
    if not os.path.exists(args.html_folder):
        print(f"Error: HTML folder not found: {args.html_folder}")
        sys.exit(1)
    
    # Validate conflicting options
    if args.full_page and args.split_pages:
        print("Error: Cannot use both --full-page and --split-pages at the same time")
        sys.exit(1)
    
    # Create converter instance
    converter = HTMLToPowerPointConverter(
        args.html_folder, 
        args.output_folder,
        width=args.width,
        height=args.height,
        full_page=args.full_page,
        split_pages=args.split_pages
    )
    
    print(f"\nConfiguration:")
    print(f"  HTML Folder    : {converter.html_folder}")
    print(f"  Output Folder  : {converter.output_folder}")
    print(f"  Screenshot Size: {converter.width}x{converter.height}")
    print(f"  Total Slides   : {len(converter.slides)}")
    
    # Capture screenshots
    try:
        converter.capture_all_slides()
    except Exception as e:
        print(f"\n✗ Error during screenshot capture: {e}")
        sys.exit(1)
    
    # Create PowerPoint
    try:
        ppt_path = converter.create_powerpoint("presentation.pptx")
    except Exception as e:
        print(f"\n✗ Error creating PowerPoint: {e}")
        sys.exit(1)
    
    # Summary
    print(f"\n{'='*60}")
    print("CONVERSION COMPLETE!")
    print(f"{'='*60}\n")
    print(f"✓ Snapshots saved to: {converter.snapshots_folder}")
    print(f"✓ PowerPoint saved to: {ppt_path}")
    print(f"\nTotal processing time: Complete")
    print("\nYou can now:")
    print("  1. View the snapshots in the 'snapshots' folder")
    print("  2. Open the PowerPoint presentation")
    print("  3. View the original HTML presentation in a browser\n")


if __name__ == "__main__":
    main()
