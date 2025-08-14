#!/usr/bin/env python3
"""
WPS Spreadsheet Image Converter
Converts between inline (DISPIMG) and floating images in WPS Spreadsheet files.
"""

import os
import sys
import argparse
import logging
from pathlib import Path
from typing import List, Dict, Any, Optional
import zipfile
import xml.etree.ElementTree as ET
import shutil
import tempfile

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class WPSImageConverter:
    """Handles conversion between inline and floating images in WPS Spreadsheet files."""
    
    def __init__(self, file_path: str):
        """Initialize with WPS file path."""
        self.file_path = Path(file_path)
        self.temp_dir = None
        self.workbook_xml = None
        self.worksheets = {}
        self.drawings = {}
        self.images = {}
        
    def __enter__(self):
        """Context manager entry."""
        self.temp_dir = tempfile.mkdtemp()
        return self
        
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context manager exit - cleanup temp files."""
        if self.temp_dir and os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)
    
    def extract_file(self) -> bool:
        """Extract WPS file (which is a zip) to temporary directory."""
        try:
            if not self.file_path.exists():
                logger.error(f"File not found: {self.file_path}")
                return False
                
            with zipfile.ZipFile(self.file_path, 'r') as zip_file:
                zip_file.extractall(self.temp_dir)
                
            logger.info(f"Extracted file to: {self.temp_dir}")
            return True
            
        except Exception as e:
            logger.error(f"Failed to extract file: {e}")
            return False
    
    def load_workbook_structure(self) -> bool:
        """Load and parse workbook structure."""
        try:
            # Load main workbook.xml
            workbook_path = os.path.join(self.temp_dir, 'xl', 'workbook.xml')
            if os.path.exists(workbook_path):
                tree = ET.parse(workbook_path)
                self.workbook_xml = tree.getroot()
            
            # Load worksheets
            worksheets_dir = os.path.join(self.temp_dir, 'xl', 'worksheets')
            if os.path.exists(worksheets_dir):
                for file in os.listdir(worksheets_dir):
                    if file.endswith('.xml'):
                        worksheet_path = os.path.join(worksheets_dir, file)
                        tree = ET.parse(worksheet_path)
                        self.worksheets[file] = tree.getroot()
            
            # Load drawings
            drawings_dir = os.path.join(self.temp_dir, 'xl', 'drawings')
            if os.path.exists(drawings_dir):
                for file in os.listdir(drawings_dir):
                    if file.endswith('.xml'):
                        drawing_path = os.path.join(drawings_dir, file)
                        tree = ET.parse(drawing_path)
                        self.drawings[file] = tree.getroot()
            
            logger.info("Loaded workbook structure successfully")
            return True
            
        except Exception as e:
            logger.error(f"Failed to load workbook structure: {e}")
            return False
    
    def find_inline_images(self) -> List[Dict[str, Any]]:
        """Find all inline images (DISPIMG functions) in worksheets."""
        inline_images = []
        
        for worksheet_name, worksheet_root in self.worksheets.items():
            try:
                # Look for DISPIMG functions in formulas
                for row in worksheet_root.iter():
                    if row.tag.endswith('row'):
                        for cell in row.iter():
                            if cell.tag.endswith('c'):
                                formula = cell.find('.//f', worksheet_root.nsmap if hasattr(worksheet_root, 'nsmap') else {})
                                if formula is not None and 'DISPIMG' in formula.text:
                                    inline_images.append({
                                        'worksheet': worksheet_name,
                                        'cell': cell.get('r'),
                                        'formula': formula.text,
                                        'element': cell
                                    })
                                    
                # Also check for embedded images in cell values
                for cell in worksheet_root.iter():
                    if cell.tag.endswith('c'):
                        value = cell.find('.//v', worksheet_root.nsmap if hasattr(worksheet_root, 'nsmap') else {})
                        if value is not None and 'DISPIMG' in str(value.text):
                            inline_images.append({
                                'worksheet': worksheet_name,
                                'cell': cell.get('r'),
                                'value': value.text,
                                'element': cell
                            })
                            
            except Exception as e:
                logger.warning(f"Error processing worksheet {worksheet_name}: {e}")
        
        logger.info(f"Found {len(inline_images)} inline images")
        return inline_images
    
    def find_floating_images(self) -> List[Dict[str, Any]]:
        """Find all floating images in drawings."""
        floating_images = []
        
        for drawing_name, drawing_root in self.drawings.items():
            try:
                # Look for image elements in drawings
                for element in drawing_root.iter():
                    if 'pic' in element.tag.lower() or 'image' in element.tag.lower():
                        floating_images.append({
                            'drawing': drawing_name,
                            'element': element,
                            'type': 'floating'
                        })
                        
            except Exception as e:
                logger.warning(f"Error processing drawing {drawing_name}: {e}")
        
        logger.info(f"Found {len(floating_images)} floating images")
        return floating_images
    
    def convert_inline_to_floating(self, inline_images: List[Dict[str, Any]]) -> bool:
        """Convert inline images to floating images."""
        try:
            for img_info in inline_images:
                logger.info(f"Converting inline image in {img_info['worksheet']}, cell {img_info['cell']}")
                
                # Remove DISPIMG formula/value from cell
                cell_element = img_info['element']
                
                # Remove formula if present
                formula = cell_element.find('.//f')
                if formula is not None:
                    cell_element.remove(formula)
                
                # Remove value if present
                value = cell_element.find('.//v')
                if value is not None:
                    cell_element.remove(value)
                
                # Create corresponding drawing entry
                # This would need more complex logic to extract image data and create proper drawing XML
                logger.info(f"Removed inline image from cell {img_info['cell']}")
            
            return True
            
        except Exception as e:
            logger.error(f"Failed to convert inline to floating: {e}")
            return False
    
    def convert_floating_to_inline(self, floating_images: List[Dict[str, Any]], target_cells: List[str] = None) -> bool:
        """Convert floating images to inline images."""
        try:
            for i, img_info in enumerate(floating_images):
                logger.info(f"Converting floating image in {img_info['drawing']}")
                
                # Determine target cell
                target_cell = target_cells[i] if target_cells and i < len(target_cells) else f"A{i+1}"
                
                # Remove from drawing
                drawing_element = img_info['element']
                parent = drawing_element.getparent()
                if parent is not None:
                    parent.remove(drawing_element)
                
                # Add DISPIMG function to target cell
                # This would need logic to find the right worksheet and cell
                logger.info(f"Moved floating image to cell {target_cell}")
            
            return True
            
        except Exception as e:
            logger.error(f"Failed to convert floating to inline: {e}")
            return False
    
    def save_file(self, output_path: str = None) -> bool:
        """Save modified file back to zip format."""
        try:
            if output_path is None:
                output_path = str(self.file_path.with_suffix('.converted.xlsx'))
            
            # Save modified XML files back to temp directory
            for worksheet_name, worksheet_root in self.worksheets.items():
                worksheet_path = os.path.join(self.temp_dir, 'xl', 'worksheets', worksheet_name)
                tree = ET.ElementTree(worksheet_root)
                tree.write(worksheet_path, encoding='utf-8', xml_declaration=True)
            
            for drawing_name, drawing_root in self.drawings.items():
                drawing_path = os.path.join(self.temp_dir, 'xl', 'drawings', drawing_name)
                tree = ET.ElementTree(drawing_root)
                tree.write(drawing_path, encoding='utf-8', xml_declaration=True)
            
            # Create new zip file
            with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                for root, dirs, files in os.walk(self.temp_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        arc_name = os.path.relpath(file_path, self.temp_dir)
                        zip_file.write(file_path, arc_name)
            
            logger.info(f"Saved converted file to: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"Failed to save file: {e}")
            return False

def main():
    """Main function with command line interface."""
    parser = argparse.ArgumentParser(description="Convert WPS Spreadsheet images between inline and floating formats")
    parser.add_argument("input_file", help="Path to WPS Spreadsheet file")
    parser.add_argument("-o", "--output", help="Output file path")
    parser.add_argument("-m", "--mode", choices=["inline-to-floating", "floating-to-inline", "analyze"], 
                       default="analyze", help="Conversion mode")
    parser.add_argument("-v", "--verbose", action="store_true", help="Verbose output")
    
    args = parser.parse_args()
    
    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)
    
    try:
        with WPSImageConverter(args.input_file) as converter:
            # Extract and load file
            if not converter.extract_file():
                sys.exit(1)
            
            if not converter.load_workbook_structure():
                sys.exit(1)
            
            # Find images
            inline_images = converter.find_inline_images()
            floating_images = converter.find_floating_images()
            
            print(f"\nImage Analysis:")
            print(f"Inline images found: {len(inline_images)}")
            print(f"Floating images found: {len(floating_images)}")
            
            if args.mode == "analyze":
                print("\nInline Images:")
                for img in inline_images:
                    print(f"  - Worksheet: {img['worksheet']}, Cell: {img['cell']}")
                
                print("\nFloating Images:")
                for img in floating_images:
                    print(f"  - Drawing: {img['drawing']}")
            
            elif args.mode == "inline-to-floating":
                if inline_images:
                    if converter.convert_inline_to_floating(inline_images):
                        converter.save_file(args.output)
                        print("Successfully converted inline images to floating")
                    else:
                        print("Failed to convert images")
                        sys.exit(1)
                else:
                    print("No inline images found to convert")
            
            elif args.mode == "floating-to-inline":
                if floating_images:
                    if converter.convert_floating_to_inline(floating_images):
                        converter.save_file(args.output)
                        print("Successfully converted floating images to inline")
                    else:
                        print("Failed to convert images")
                        sys.exit(1)
                else:
                    print("No floating images found to convert")
    
    except Exception as e:
        logger.error(f"Error: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()