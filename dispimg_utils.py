#!/usr/bin/env python3
"""
DISPIMG Utility Functions
Specialized utilities for handling WPS Spreadsheet DISPIMG inline images.
"""

import re
import base64
import os
from typing import Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
from pathlib import Path

class DISPIMGParser:
    """Parser for DISPIMG function syntax and parameters."""
    
    @staticmethod
    def parse_dispimg_formula(formula: str) -> Optional[Dict[str, str]]:
        """
        Parse DISPIMG formula to extract parameters.
        
        DISPIMG format examples:
        =DISPIMG("image_name", width, height, format)
        =DISPIMG("path/to/image.jpg", 100, 200)
        """
        # Remove leading = if present
        formula = formula.lstrip('=')
        
        # Match DISPIMG function pattern
        pattern = r'DISPIMG\s*\(\s*"([^"]+)"\s*(?:,\s*(\d+))?\s*(?:,\s*(\d+))?\s*(?:,\s*"?([^"]*)"?)?\s*\)'
        match = re.match(pattern, formula, re.IGNORECASE)
        
        if match:
            return {
                'image_ref': match.group(1),
                'width': match.group(2),
                'height': match.group(3),
                'format': match.group(4)
            }
        return None
    
    @staticmethod
    def create_dispimg_formula(image_ref: str, width: int = None, height: int = None, format_type: str = None) -> str:
        """Create a DISPIMG formula string."""
        parts = [f'"{image_ref}"']
        
        if width is not None:
            parts.append(str(width))
            if height is not None:
                parts.append(str(height))
                if format_type is not None:
                    parts.append(f'"{format_type}"')
        
        return f'=DISPIMG({", ".join(parts)})'

class ImageExtractor:
    """Extract and manage images from WPS files."""
    
    def __init__(self, temp_dir: str):
        self.temp_dir = temp_dir
        self.media_dir = os.path.join(temp_dir, 'xl', 'media')
        self.embeddings_dir = os.path.join(temp_dir, 'xl', 'embeddings')
    
    def find_image_files(self) -> List[Dict[str, str]]:
        """Find all image files in the extracted WPS file."""
        image_files = []
        
        # Check media directory
        if os.path.exists(self.media_dir):
            for file in os.listdir(self.media_dir):
                if self._is_image_file(file):
                    image_files.append({
                        'name': file,
                        'path': os.path.join(self.media_dir, file),
                        'type': 'media',
                        'size': os.path.getsize(os.path.join(self.media_dir, file))
                    })
        
        # Check embeddings directory
        if os.path.exists(self.embeddings_dir):
            for file in os.listdir(self.embeddings_dir):
                if self._is_image_file(file):
                    image_files.append({
                        'name': file,
                        'path': os.path.join(self.embeddings_dir, file),
                        'type': 'embedding',
                        'size': os.path.getsize(os.path.join(self.embeddings_dir, file))
                    })
        
        return image_files
    
    def _is_image_file(self, filename: str) -> bool:
        """Check if file is an image based on extension."""
        image_extensions = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.webp'}
        return Path(filename).suffix.lower() in image_extensions
    
    def extract_image_data(self, image_path: str) -> Optional[bytes]:
        """Extract raw image data from file."""
        try:
            with open(image_path, 'rb') as f:
                return f.read()
        except Exception:
            return None
    
    def get_image_info(self, image_path: str) -> Dict[str, any]:
        """Get detailed information about an image file."""
        info = {
            'path': image_path,
            'name': os.path.basename(image_path),
            'size': 0,
            'exists': False
        }
        
        if os.path.exists(image_path):
            info['exists'] = True
            info['size'] = os.path.getsize(image_path)
            
            # Try to get image dimensions (requires PIL/Pillow)
            try:
                from PIL import Image
                with Image.open(image_path) as img:
                    info['width'] = img.width
                    info['height'] = img.height
                    info['format'] = img.format
            except ImportError:
                info['width'] = None
                info['height'] = None
                info['format'] = None
        
        return info

class DrawingManager:
    """Manage drawing XML files and floating images."""
    
    def __init__(self, temp_dir: str):
        self.temp_dir = temp_dir
        self.drawings_dir = os.path.join(temp_dir, 'xl', 'drawings')
        self.drawings_rels_dir = os.path.join(temp_dir, 'xl', 'drawings', '_rels')
    
    def create_drawing_xml(self, drawing_id: str) -> str:
        """Create a new drawing XML file."""
        drawing_filename = f"drawing{drawing_id}.xml"
        drawing_path = os.path.join(self.drawings_dir, drawing_filename)
        
        # Ensure drawings directory exists
        os.makedirs(self.drawings_dir, exist_ok=True)
        
        # Create basic drawing XML structure
        root = ET.Element("xdr:wsDr")
        root.set("xmlns:xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")
        root.set("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        
        tree = ET.ElementTree(root)
        tree.write(drawing_path, encoding='utf-8', xml_declaration=True)
        
        return drawing_filename
    
    def add_image_to_drawing(self, drawing_file: str, image_info: Dict[str, any], position: Dict[str, int] = None) -> bool:
        """Add an image element to a drawing XML file."""
        try:
            drawing_path = os.path.join(self.drawings_dir, drawing_file)
            
            if not os.path.exists(drawing_path):
                return False
            
            tree = ET.parse(drawing_path)
            root = tree.getroot()
            
            # Create image element structure
            # This is a simplified version - real implementation would need proper positioning
            two_cell_anchor = ET.SubElement(root, "xdr:twoCellAnchor")
            
            # From position
            from_elem = ET.SubElement(two_cell_anchor, "xdr:from")
            ET.SubElement(from_elem, "xdr:col").text = str(position.get('from_col', 0) if position else '0')
            ET.SubElement(from_elem, "xdr:colOff").text = "0"
            ET.SubElement(from_elem, "xdr:row").text = str(position.get('from_row', 0) if position else '0')
            ET.SubElement(from_elem, "xdr:rowOff").text = "0"
            
            # To position
            to_elem = ET.SubElement(two_cell_anchor, "xdr:to")
            ET.SubElement(to_elem, "xdr:col").text = str(position.get('to_col', 2) if position else '2')
            ET.SubElement(to_elem, "xdr:colOff").text = "0"
            ET.SubElement(to_elem, "xdr:row").text = str(position.get('to_row', 10) if position else '10')
            ET.SubElement(to_elem, "xdr:rowOff").text = "0"
            
            # Picture element
            pic_elem = ET.SubElement(two_cell_anchor, "xdr:pic")
            
            # Save the modified XML
            tree.write(drawing_path, encoding='utf-8', xml_declaration=True)
            return True
            
        except Exception:
            return False

class CellManager:
    """Manage cell operations for inline images."""
    
    @staticmethod
    def find_cell_element(worksheet_root: ET.Element, cell_ref: str) -> Optional[ET.Element]:
        """Find a specific cell element in worksheet XML."""
        for row in worksheet_root.iter():
            if row.tag.endswith('row'):
                for cell in row.iter():
                    if cell.tag.endswith('c') and cell.get('r') == cell_ref:
                        return cell
        return None
    
    @staticmethod
    def create_cell_element(worksheet_root: ET.Element, cell_ref: str) -> ET.Element:
        """Create a new cell element if it doesn't exist."""
        existing_cell = CellManager.find_cell_element(worksheet_root, cell_ref)
        if existing_cell is not None:
            return existing_cell
        
        # Parse cell reference (e.g., "A1" -> col=1, row=1)
        col_str = ''.join(filter(str.isalpha, cell_ref.upper()))
        row_num = int(''.join(filter(str.isdigit, cell_ref)))
        
        # Find or create the row
        row_element = None
        for row in worksheet_root.iter():
            if row.tag.endswith('row') and row.get('r') == str(row_num):
                row_element = row
                break
        
        if row_element is None:
            # Create new row element
            sheetdata = worksheet_root.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheetData')
            if sheetdata is not None:
                row_element = ET.SubElement(sheetdata, 'row')
                row_element.set('r', str(row_num))
        
        # Create cell element
        if row_element is not None:
            cell_element = ET.SubElement(row_element, 'c')
            cell_element.set('r', cell_ref)
            return cell_element
        
        return None
    
    @staticmethod
    def add_dispimg_formula(cell_element: ET.Element, formula: str) -> bool:
        """Add DISPIMG formula to a cell element."""
        try:
            # Remove existing formula if present
            existing_formula = cell_element.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f')
            if existing_formula is not None:
                cell_element.remove(existing_formula)
            
            # Add new formula
            formula_element = ET.SubElement(cell_element, 'f')
            formula_element.text = formula.lstrip('=')  # Remove leading = if present
            
            return True
        except Exception:
            return False

def parse_cell_reference(cell_ref: str) -> Tuple[str, int]:
    """Parse cell reference into column and row components."""
    col_str = ''.join(filter(str.isalpha, cell_ref.upper()))
    row_num = int(''.join(filter(str.isdigit, cell_ref)))
    return col_str, row_num

def column_string_to_number(col_str: str) -> int:
    """Convert column string (A, B, AA, etc.) to number."""
    result = 0
    for char in col_str:
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result

def number_to_column_string(col_num: int) -> str:
    """Convert column number to string (1->A, 2->B, 27->AA, etc.)."""
    result = ""
    while col_num > 0:
        col_num -= 1
        result = chr(col_num % 26 + ord('A')) + result
        col_num //= 26
    return result