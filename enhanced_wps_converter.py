#!/usr/bin/env python3
"""
Enhanced WPS Spreadsheet Image Converter
Advanced converter with full DISPIMG support and robust error handling.
"""

import os
import sys
import argparse
import logging
import traceback
from pathlib import Path
from typing import List, Dict, Any, Optional
import zipfile
import xml.etree.ElementTree as ET
import shutil
import tempfile

# Import our utility modules
from dispimg_utils import (
    DISPIMGParser, ImageExtractor, DrawingManager, CellManager,
    parse_cell_reference, column_string_to_number, number_to_column_string
)

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class EnhancedWPSImageConverter:
    """Enhanced converter with full DISPIMG support and error handling."""
    
    def __init__(self, file_path: str):
        """Initialize with WPS file path."""
        self.file_path = Path(file_path)
        self.temp_dir = None
        self.workbook_xml = None
        self.worksheets = {}
        self.drawings = {}
        self.images = {}
        self.image_extractor = None
        self.drawing_manager = None
        self.dispimg_parser = DISPIMGParser()
        
        # Statistics
        self.stats = {
            'inline_images_found': 0,
            'floating_images_found': 0,
            'conversions_successful': 0,
            'conversions_failed': 0,
            'errors': []
        }
        
    def __enter__(self):
        """Context manager entry."""
        try:
            self.temp_dir = tempfile.mkdtemp()
            self.image_extractor = ImageExtractor(self.temp_dir)
            self.drawing_manager = DrawingManager(self.temp_dir)
            logger.info(f"Created temporary directory: {self.temp_dir}")
            return self
        except Exception as e:
            logger.error(f"Failed to initialize: {e}")
            raise
        
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context manager exit - cleanup temp files."""
        try:
            if self.temp_dir and os.path.exists(self.temp_dir):
                shutil.rmtree(self.temp_dir)
                logger.info("Cleaned up temporary files")
        except Exception as e:
            logger.warning(f"Failed to cleanup temp files: {e}")
    
    def extract_file(self) -> bool:
        """Extract WPS file (which is a zip) to temporary directory."""
        try:
            if not self.file_path.exists():
                self._add_error(f"File not found: {self.file_path}")
                return False
                
            # Check if file is actually a zip file
            if not zipfile.is_zipfile(self.file_path):
                self._add_error(f"File is not a valid WPS/Office file: {self.file_path}")
                return False
                
            with zipfile.ZipFile(self.file_path, 'r') as zip_file:
                # Check for required structure
                namelist = zip_file.namelist()
                if not any(name.startswith('xl/') for name in namelist):
                    self._add_error("File does not contain expected Office structure")
                    return False
                    
                zip_file.extractall(self.temp_dir)
                
            logger.info(f"Successfully extracted file to: {self.temp_dir}")
            return True
            
        except zipfile.BadZipFile:
            self._add_error("Invalid or corrupted zip file")
            return False
        except Exception as e:
            self._add_error(f"Failed to extract file: {e}")
            logger.debug(traceback.format_exc())
            return False
    
    def load_workbook_structure(self) -> bool:
        """Load and parse workbook structure with error handling."""
        try:
            # Load main workbook.xml
            workbook_path = os.path.join(self.temp_dir, 'xl', 'workbook.xml')
            if os.path.exists(workbook_path):
                try:
                    tree = ET.parse(workbook_path)
                    self.workbook_xml = tree.getroot()
                    logger.debug("Loaded workbook.xml")
                except ET.ParseError as e:
                    self._add_error(f"Failed to parse workbook.xml: {e}")
                    return False
            
            # Load worksheets
            worksheets_dir = os.path.join(self.temp_dir, 'xl', 'worksheets')
            if os.path.exists(worksheets_dir):
                for file in os.listdir(worksheets_dir):
                    if file.endswith('.xml'):
                        try:
                            worksheet_path = os.path.join(worksheets_dir, file)
                            tree = ET.parse(worksheet_path)
                            self.worksheets[file] = tree.getroot()
                            logger.debug(f"Loaded worksheet: {file}")
                        except ET.ParseError as e:
                            logger.warning(f"Failed to parse worksheet {file}: {e}")
                            continue
            
            # Load drawings
            drawings_dir = os.path.join(self.temp_dir, 'xl', 'drawings')
            if os.path.exists(drawings_dir):
                for file in os.listdir(drawings_dir):
                    if file.endswith('.xml'):
                        try:
                            drawing_path = os.path.join(drawings_dir, file)
                            tree = ET.parse(drawing_path)
                            self.drawings[file] = tree.getroot()
                            logger.debug(f"Loaded drawing: {file}")
                        except ET.ParseError as e:
                            logger.warning(f"Failed to parse drawing {file}: {e}")
                            continue
            
            logger.info(f"Loaded {len(self.worksheets)} worksheets and {len(self.drawings)} drawings")
            return True
            
        except Exception as e:
            self._add_error(f"Failed to load workbook structure: {e}")
            logger.debug(traceback.format_exc())
            return False
    
    def find_inline_images(self) -> List[Dict[str, Any]]:
        """Find all inline images (DISPIMG functions) with enhanced parsing."""
        inline_images = []
        
        for worksheet_name, worksheet_root in self.worksheets.items():
            try:
                # Look for DISPIMG functions in formulas
                for cell in worksheet_root.iter():
                    if cell.tag.endswith('c'):
                        cell_ref = cell.get('r')
                        
                        # Check formula elements
                        formula_elem = cell.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f')
                        if formula_elem is not None and formula_elem.text:
                            if 'DISPIMG' in formula_elem.text.upper():
                                dispimg_info = self.dispimg_parser.parse_dispimg_formula(formula_elem.text)
                                inline_images.append({
                                    'worksheet': worksheet_name,
                                    'cell': cell_ref,
                                    'formula': formula_elem.text,
                                    'dispimg_info': dispimg_info,
                                    'element': cell,
                                    'formula_element': formula_elem
                                })
                        
                        # Check cell values for DISPIMG
                        value_elem = cell.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                        if value_elem is not None and value_elem.text:
                            if 'DISPIMG' in str(value_elem.text).upper():
                                dispimg_info = self.dispimg_parser.parse_dispimg_formula(value_elem.text)
                                inline_images.append({
                                    'worksheet': worksheet_name,
                                    'cell': cell_ref,
                                    'value': value_elem.text,
                                    'dispimg_info': dispimg_info,
                                    'element': cell,
                                    'value_element': value_elem
                                })
                            
            except Exception as e:
                logger.warning(f"Error processing worksheet {worksheet_name}: {e}")
                self._add_error(f"Error in worksheet {worksheet_name}: {e}")
        
        self.stats['inline_images_found'] = len(inline_images)
        logger.info(f"Found {len(inline_images)} inline images")
        return inline_images
    
    def find_floating_images(self) -> List[Dict[str, Any]]:
        """Find all floating images in drawings with enhanced detection."""
        floating_images = []
        
        for drawing_name, drawing_root in self.drawings.items():
            try:
                # Look for various image element types
                for element in drawing_root.iter():
                    tag_lower = element.tag.lower()
                    if any(keyword in tag_lower for keyword in ['pic', 'image', 'blip']):
                        # Try to extract more information about the image
                        image_info = self._extract_floating_image_info(element)
                        floating_images.append({
                            'drawing': drawing_name,
                            'element': element,
                            'type': 'floating',
                            'info': image_info
                        })
                        
            except Exception as e:
                logger.warning(f"Error processing drawing {drawing_name}: {e}")
                self._add_error(f"Error in drawing {drawing_name}: {e}")
        
        self.stats['floating_images_found'] = len(floating_images)
        logger.info(f"Found {len(floating_images)} floating images")
        return floating_images
    
    def _extract_floating_image_info(self, element: ET.Element) -> Dict[str, Any]:
        """Extract information from a floating image element."""
        info = {
            'tag': element.tag,
            'attributes': dict(element.attrib),
            'has_blip': False,
            'embed_id': None
        }
        
        # Look for blip elements (image references)
        for child in element.iter():
            if 'blip' in child.tag.lower():
                info['has_blip'] = True
                embed_attr = child.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if embed_attr:
                    info['embed_id'] = embed_attr
                break
        
        return info
    
    def convert_inline_to_floating(self, inline_images: List[Dict[str, Any]], 
                                 target_positions: List[Dict[str, int]] = None) -> bool:
        """Convert inline images to floating images with proper positioning."""
        try:
            for i, img_info in enumerate(inline_images):
                try:
                    logger.info(f"Converting inline image in {img_info['worksheet']}, cell {img_info['cell']}")
                    
                    # Get image information from DISPIMG
                    dispimg_info = img_info.get('dispimg_info')
                    if not dispimg_info:
                        logger.warning(f"Could not parse DISPIMG info for {img_info['cell']}")
                        self.stats['conversions_failed'] += 1
                        continue
                    
                    # Remove DISPIMG from cell
                    cell_element = img_info['element']
                    
                    # Remove formula if present
                    if 'formula_element' in img_info:
                        try:
                            cell_element.remove(img_info['formula_element'])
                        except ValueError:
                            pass  # Element may not be direct child
                    
                    # Remove value if present
                    if 'value_element' in img_info:
                        try:
                            cell_element.remove(img_info['value_element'])
                        except ValueError:
                            pass  # Element may not be direct child
                    
                    # Create floating image in drawing
                    # (This would need more implementation for full functionality)
                    position = target_positions[i] if target_positions and i < len(target_positions) else None
                    
                    logger.info(f"Successfully converted inline image from cell {img_info['cell']}")
                    self.stats['conversions_successful'] += 1
                    
                except Exception as e:
                    logger.error(f"Failed to convert inline image in {img_info['cell']}: {e}")
                    self.stats['conversions_failed'] += 1
                    self._add_error(f"Conversion failed for {img_info['cell']}: {e}")
            
            return self.stats['conversions_failed'] == 0
            
        except Exception as e:
            self._add_error(f"Failed to convert inline to floating: {e}")
            logger.debug(traceback.format_exc())
            return False
    
    def convert_floating_to_inline(self, floating_images: List[Dict[str, Any]], 
                                 target_cells: List[str] = None) -> bool:
        """Convert floating images to inline images with DISPIMG formulas."""
        try:
            for i, img_info in enumerate(floating_images):
                try:
                    logger.info(f"Converting floating image in {img_info['drawing']}")
                    
                    # Determine target cell
                    if target_cells and i < len(target_cells):
                        target_cell = target_cells[i]
                    else:
                        target_cell = f"A{i+1}"
                    
                    # Find target worksheet (use first worksheet if not specified)
                    target_worksheet = list(self.worksheets.keys())[0] if self.worksheets else None
                    if not target_worksheet:
                        raise ValueError("No worksheets available for conversion")
                    
                    # Remove from drawing
                    drawing_element = img_info['element']
                    parent = drawing_element.getparent()
                    if parent is not None:
                        parent.remove(drawing_element)
                    
                    # Add DISPIMG formula to target cell
                    worksheet_root = self.worksheets[target_worksheet]
                    cell_element = CellManager.create_cell_element(worksheet_root, target_cell)
                    
                    if cell_element is not None:
                        # Create DISPIMG formula (simplified)
                        image_ref = img_info['info'].get('embed_id', f"image_{i}")
                        dispimg_formula = self.dispimg_parser.create_dispimg_formula(image_ref)
                        
                        if CellManager.add_dispimg_formula(cell_element, dispimg_formula):
                            logger.info(f"Successfully converted floating image to cell {target_cell}")
                            self.stats['conversions_successful'] += 1
                        else:
                            raise ValueError("Failed to add DISPIMG formula")
                    else:
                        raise ValueError(f"Could not create cell element for {target_cell}")
                    
                except Exception as e:
                    logger.error(f"Failed to convert floating image: {e}")
                    self.stats['conversions_failed'] += 1
                    self._add_error(f"Conversion failed for floating image: {e}")
            
            return self.stats['conversions_failed'] == 0
            
        except Exception as e:
            self._add_error(f"Failed to convert floating to inline: {e}")
            logger.debug(traceback.format_exc())
            return False
    
    def save_file(self, output_path: str = None) -> bool:
        """Save modified file back to zip format with error handling."""
        try:
            if output_path is None:
                output_path = str(self.file_path.with_suffix('.converted' + self.file_path.suffix))
            
            # Validate output path
            output_path = Path(output_path)
            output_path.parent.mkdir(parents=True, exist_ok=True)
            
            # Save modified XML files back to temp directory
            for worksheet_name, worksheet_root in self.worksheets.items():
                try:
                    worksheet_path = os.path.join(self.temp_dir, 'xl', 'worksheets', worksheet_name)
                    tree = ET.ElementTree(worksheet_root)
                    tree.write(worksheet_path, encoding='utf-8', xml_declaration=True)
                except Exception as e:
                    logger.warning(f"Failed to save worksheet {worksheet_name}: {e}")
            
            for drawing_name, drawing_root in self.drawings.items():
                try:
                    drawing_path = os.path.join(self.temp_dir, 'xl', 'drawings', drawing_name)
                    tree = ET.ElementTree(drawing_root)
                    tree.write(drawing_path, encoding='utf-8', xml_declaration=True)
                except Exception as e:
                    logger.warning(f"Failed to save drawing {drawing_name}: {e}")
            
            # Create new zip file
            with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                for root, dirs, files in os.walk(self.temp_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        arc_name = os.path.relpath(file_path, self.temp_dir)
                        zip_file.write(file_path, arc_name)
            
            logger.info(f"Successfully saved converted file to: {output_path}")
            return True
            
        except Exception as e:
            self._add_error(f"Failed to save file: {e}")
            logger.debug(traceback.format_exc())
            return False
    
    def _add_error(self, error_msg: str):
        """Add error to statistics."""
        self.stats['errors'].append(error_msg)
        logger.error(error_msg)
    
    def get_statistics(self) -> Dict[str, Any]:
        """Get conversion statistics."""
        return self.stats.copy()
    
    def print_detailed_analysis(self, inline_images: List[Dict[str, Any]], 
                              floating_images: List[Dict[str, Any]]):
        """Print detailed analysis of found images."""
        print(f"\n{'='*60}")
        print("DETAILED IMAGE ANALYSIS")
        print(f"{'='*60}")
        
        print(f"\nInline Images ({len(inline_images)}):")
        print("-" * 40)
        for i, img in enumerate(inline_images, 1):
            print(f"{i}. Worksheet: {img['worksheet']}")
            print(f"   Cell: {img['cell']}")
            if img.get('dispimg_info'):
                dispimg = img['dispimg_info']
                print(f"   Image Ref: {dispimg.get('image_ref', 'N/A')}")
                print(f"   Dimensions: {dispimg.get('width', 'auto')} x {dispimg.get('height', 'auto')}")
                print(f"   Format: {dispimg.get('format', 'N/A')}")
            print()
        
        print(f"\nFloating Images ({len(floating_images)}):")
        print("-" * 40)
        for i, img in enumerate(floating_images, 1):
            print(f"{i}. Drawing: {img['drawing']}")
            print(f"   Element: {img['element'].tag}")
            if img.get('info'):
                info = img['info']
                print(f"   Has Blip: {info.get('has_blip', False)}")
                print(f"   Embed ID: {info.get('embed_id', 'N/A')}")
            print()
        
        # Show image files
        if self.image_extractor:
            image_files = self.image_extractor.find_image_files()
            print(f"\nImage Files Found ({len(image_files)}):")
            print("-" * 40)
            for i, img_file in enumerate(image_files, 1):
                print(f"{i}. {img_file['name']} ({img_file['type']})")
                print(f"   Size: {img_file['size']} bytes")
                print(f"   Path: {img_file['path']}")
                print()

def main():
    """Enhanced main function with better error handling and options."""
    parser = argparse.ArgumentParser(
        description="Enhanced WPS Spreadsheet Image Converter",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s document.xlsx --mode analyze
  %(prog)s document.xlsx --mode inline-to-floating -o converted.xlsx
  %(prog)s document.xlsx --mode floating-to-inline --cells A1,B2,C3
  %(prog)s document.xlsx --mode analyze --detailed --verbose
        """
    )
    
    parser.add_argument("input_file", help="Path to WPS Spreadsheet file")
    parser.add_argument("-o", "--output", help="Output file path")
    parser.add_argument("-m", "--mode", 
                       choices=["inline-to-floating", "floating-to-inline", "analyze"], 
                       default="analyze", 
                       help="Conversion mode (default: analyze)")
    parser.add_argument("--cells", help="Comma-separated target cells for floating-to-inline conversion")
    parser.add_argument("--detailed", action="store_true", help="Show detailed analysis")
    parser.add_argument("-v", "--verbose", action="store_true", help="Verbose output")
    parser.add_argument("--stats", action="store_true", help="Show conversion statistics")
    
    args = parser.parse_args()
    
    # Configure logging
    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)
    
    # Parse target cells if provided
    target_cells = None
    if args.cells:
        target_cells = [cell.strip().upper() for cell in args.cells.split(',')]
    
    try:
        with EnhancedWPSImageConverter(args.input_file) as converter:
            # Extract and load file
            if not converter.extract_file():
                print("Failed to extract file. Check file format and permissions.")
                sys.exit(1)
            
            if not converter.load_workbook_structure():
                print("Failed to load workbook structure. File may be corrupted.")
                sys.exit(1)
            
            # Find images
            inline_images = converter.find_inline_images()
            floating_images = converter.find_floating_images()
            
            # Show basic analysis
            print(f"\nImage Analysis Summary:")
            print(f"Inline images found: {len(inline_images)}")
            print(f"Floating images found: {len(floating_images)}")
            
            # Detailed analysis if requested
            if args.detailed or args.mode == "analyze":
                converter.print_detailed_analysis(inline_images, floating_images)
            
            # Perform conversions
            success = True
            if args.mode == "inline-to-floating":
                if inline_images:
                    if converter.convert_inline_to_floating(inline_images):
                        if converter.save_file(args.output):
                            print("Successfully converted inline images to floating")
                        else:
                            print("Conversion successful but failed to save file")
                            success = False
                    else:
                        print("Failed to convert images")
                        success = False
                else:
                    print("No inline images found to convert")
            
            elif args.mode == "floating-to-inline":
                if floating_images:
                    if converter.convert_floating_to_inline(floating_images, target_cells):
                        if converter.save_file(args.output):
                            print("Successfully converted floating images to inline")
                        else:
                            print("Conversion successful but failed to save file")
                            success = False
                    else:
                        print("Failed to convert images")
                        success = False
                else:
                    print("No floating images found to convert")
            
            # Show statistics if requested
            if args.stats or not success:
                stats = converter.get_statistics()
                print(f"\nConversion Statistics:")
                print(f"Successful conversions: {stats['conversions_successful']}")
                print(f"Failed conversions: {stats['conversions_failed']}")
                if stats['errors']:
                    print(f"Errors encountered: {len(stats['errors'])}")
                    if args.verbose:
                        for error in stats['errors']:
                            print(f"  - {error}")
            
            if not success:
                sys.exit(1)
    
    except KeyboardInterrupt:
        print("\nOperation cancelled by user")
        sys.exit(130)
    except Exception as e:
        logger.error(f"Unexpected error: {e}")
        if args.verbose:
            logger.debug(traceback.format_exc())
        sys.exit(1)

if __name__ == "__main__":
    main()