#!/usr/bin/env python3
"""
DISPIMG Utility Functions
Specialized utilities for handling WPS Spreadsheet DISPIMG inline images.
"""

import base64
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union
import xml.etree.ElementTree as ET


class DISPIMGParser:
    """Parser for DISPIMG function syntax and parameters."""

    _DISPIMG_PATTERN = re.compile(r"^\s*DISPIMG\s*\((?P<args>.*)\)\s*$", re.IGNORECASE | re.DOTALL)

    @classmethod
    def parse_dispimg_formula(cls, formula: str) -> Optional[Dict[str, Optional[str]]]:
        """Parse a DISPIMG formula string and return its components.

        Args:
            formula: DISPIMG formula (with or without leading equals sign).

        Returns:
            A dictionary with keys image_ref, width, height and format or ``None``
            when the formula cannot be parsed.
        """
        if not formula:
            return None

        normalized = formula.strip()
        if not normalized:
            return None

        if normalized.startswith('='):
            normalized = normalized.lstrip('=').strip()

        match = cls._DISPIMG_PATTERN.match(normalized)
        if not match:
            return None

        arguments = cls._split_arguments(match.group('args'))
        if arguments is None or not arguments:
            return None

        image_ref = cls._strip_quotes(arguments[0])
        if not image_ref:
            return None

        result: Dict[str, Optional[str]] = {
            'image_ref': image_ref,
            'width': None,
            'height': None,
            'format': None
        }

        if len(arguments) > 1 and arguments[1]:
            result['width'] = cls._strip_quotes(arguments[1]) or None
        if len(arguments) > 2 and arguments[2]:
            result['height'] = cls._strip_quotes(arguments[2]) or None
        if len(arguments) > 3 and arguments[3]:
            result['format'] = cls._strip_quotes(arguments[3]) or None

        return result

    @staticmethod
    def _split_arguments(argument_string: str) -> Optional[List[str]]:
        """Split the argument section of a DISPIMG formula respecting quotes."""
        if argument_string is None:
            return None

        arguments: List[str] = []
        current: List[str] = []
        quote_char: Optional[str] = None
        i = 0
        length = len(argument_string)

        while i < length:
            char = argument_string[i]

            if quote_char:
                if char == quote_char:
                    next_index = i + 1
                    if next_index < length and argument_string[next_index] == quote_char:
                        current.append(quote_char)
                        i += 1
                    else:
                        quote_char = None
                else:
                    current.append(char)
            else:
                if char in ('"', "'"):
                    quote_char = char
                elif char == ',':
                    arguments.append(''.join(current).strip())
                    current = []
                else:
                    current.append(char)
            i += 1

        if quote_char is not None:
            return None

        arguments.append(''.join(current).strip())
        return arguments

    @staticmethod
    def _strip_quotes(value: Optional[str]) -> Optional[str]:
        """Remove surrounding quotes and Excel style escaped characters."""
        if value is None:
            return None

        stripped = value.strip()
        if len(stripped) >= 2 and stripped[0] == stripped[-1] and stripped[0] in ('"', "'"):
            inner = stripped[1:-1]
            if stripped[0] == '"':
                inner = inner.replace('""', '"')
            else:
                inner = inner.replace("''", "'")
            return inner
        return stripped

    @staticmethod
    def _quote_string(value: str) -> str:
        """Quote a string using Excel compatible escaping."""
        escaped = value.replace('"', '""')
        return f'"{escaped}"'

    @staticmethod
    def create_dispimg_formula(
        image_ref: str,
        width: Optional[Union[int, str]] = None,
        height: Optional[Union[int, str]] = None,
        format_type: Optional[str] = None
    ) -> str:
        """Create a DISPIMG formula string from its components."""
        parts: List[str] = [DISPIMGParser._quote_string(str(image_ref))]

        if width is not None:
            parts.append(str(width))
            if height is not None:
                parts.append(str(height))
                if format_type is not None:
                    parts.append(DISPIMGParser._quote_string(str(format_type)))
        return f"=DISPIMG({', '.join(parts)})"


class ImageExtractor:
    """Extract and manage images from WPS files."""

    def __init__(self, temp_dir: str):
        self.temp_dir = temp_dir
        self.media_dir = os.path.join(temp_dir, 'xl', 'media')
        self.embeddings_dir = os.path.join(temp_dir, 'xl', 'embeddings')

    def find_image_files(self) -> List[Dict[str, Any]]:
        """Find all image files in the extracted WPS file."""
        image_files: List[Dict[str, Any]] = []

        if os.path.exists(self.media_dir):
            for file in os.listdir(self.media_dir):
                if self._is_image_file(file):
                    path = os.path.join(self.media_dir, file)
                    image_files.append({
                        'name': file,
                        'path': path,
                        'type': 'media',
                        'size': os.path.getsize(path),
                        'format': self._infer_format_from_path(path)
                    })

        if os.path.exists(self.embeddings_dir):
            for file in os.listdir(self.embeddings_dir):
                if self._is_image_file(file):
                    path = os.path.join(self.embeddings_dir, file)
                    image_files.append({
                        'name': file,
                        'path': path,
                        'type': 'embedding',
                        'size': os.path.getsize(path),
                        'format': self._infer_format_from_path(path)
                    })

        return image_files

    @staticmethod
    def _infer_format_from_path(image_path: Union[str, Path]) -> Optional[str]:
        suffix = Path(image_path).suffix.lower()
        if suffix.startswith('.'):
            suffix = suffix[1:]
        return suffix or None

    @staticmethod
    def _is_image_file(filename: str) -> bool:
        """Check if file is an image based on extension."""
        image_extensions = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.webp'}
        return Path(filename).suffix.lower() in image_extensions

    def extract_image_data(self, image_path: str) -> Optional[bytes]:
        """Extract raw image data from file."""
        try:
            with open(image_path, 'rb') as file_handle:
                return file_handle.read()
        except Exception:
            return None

    def encode_image_to_base64(self, image_path: str) -> Optional[str]:
        """Read an image file and return a base64 encoded string."""
        data = self.extract_image_data(image_path)
        if data is None:
            return None
        return base64.b64encode(data).decode('ascii')

    def create_dispimg_formula_from_image(
        self,
        image_path: str,
        width: Optional[Union[int, str]] = None,
        height: Optional[Union[int, str]] = None,
        format_type: Optional[str] = None,
        embed_as_data_uri: bool = True
    ) -> Optional[str]:
        """Create a DISPIMG formula from an image file."""
        if not os.path.exists(image_path):
            return None

        encoded = self.encode_image_to_base64(image_path)
        if encoded is None:
            return None

        effective_format = format_type or self._infer_format_from_path(image_path)
        if embed_as_data_uri:
            prefix = 'data:image'
            if effective_format:
                prefix += f"/{effective_format}"
            image_ref = f"{prefix};base64,{encoded}"
        else:
            image_ref = encoded

        return DISPIMGParser.create_dispimg_formula(image_ref, width, height, effective_format)

    def generate_dispimg_formulas(
        self,
        width: Optional[Union[int, str]] = None,
        height: Optional[Union[int, str]] = None,
        format_type: Optional[str] = None,
        embed_as_data_uri: bool = True
    ) -> List[Dict[str, Any]]:
        """Generate DISPIMG formulas for all discovered images."""
        formulas: List[Dict[str, Any]] = []

        for image in self.find_image_files():
            effective_format = format_type or image.get('format')
            formula = self.create_dispimg_formula_from_image(
                image['path'],
                width=width,
                height=height,
                format_type=effective_format,
                embed_as_data_uri=embed_as_data_uri
            )
            if formula:
                formulas.append({
                    'name': image['name'],
                    'formula': formula,
                    'format': effective_format,
                    'type': image['type'],
                    'width': width,
                    'height': height
                })

        return formulas

    def get_image_info(self, image_path: str) -> Dict[str, Any]:
        """Get detailed information about an image file."""
        info: Dict[str, Any] = {
            'path': image_path,
            'name': os.path.basename(image_path),
            'size': 0,
            'exists': False
        }

        if os.path.exists(image_path):
            info['exists'] = True
            info['size'] = os.path.getsize(image_path)

            try:  # Optional dependency
                from PIL import Image  # type: ignore import-error
                with Image.open(image_path) as img:
                    info['width'] = img.width
                    info['height'] = img.height
                    info['format'] = img.format
            except ImportError:
                info['width'] = None
                info['height'] = None
                info['format'] = self._infer_format_from_path(image_path)
            except Exception:
                info['width'] = None
                info['height'] = None
                info['format'] = self._infer_format_from_path(image_path)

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

        os.makedirs(self.drawings_dir, exist_ok=True)

        root = ET.Element("xdr:wsDr")
        root.set("xmlns:xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")
        root.set("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main")

        tree = ET.ElementTree(root)
        tree.write(drawing_path, encoding='utf-8', xml_declaration=True)

        return drawing_filename

    def add_image_to_drawing(self, drawing_file: str, image_info: Dict[str, Any], position: Dict[str, int] = None) -> bool:
        """Add an image element to a drawing XML file."""
        try:
            drawing_path = os.path.join(self.drawings_dir, drawing_file)

            if not os.path.exists(drawing_path):
                return False

            tree = ET.parse(drawing_path)
            root = tree.getroot()

            two_cell_anchor = ET.SubElement(root, "xdr:twoCellAnchor")

            from_elem = ET.SubElement(two_cell_anchor, "xdr:from")
            ET.SubElement(from_elem, "xdr:col").text = str(position.get('from_col', 0) if position else '0')
            ET.SubElement(from_elem, "xdr:colOff").text = "0"
            ET.SubElement(from_elem, "xdr:row").text = str(position.get('from_row', 0) if position else '0')
            ET.SubElement(from_elem, "xdr:rowOff").text = "0"

            to_elem = ET.SubElement(two_cell_anchor, "xdr:to")
            ET.SubElement(to_elem, "xdr:col").text = str(position.get('to_col', 2) if position else '2')
            ET.SubElement(to_elem, "xdr:colOff").text = "0"
            ET.SubElement(to_elem, "xdr:row").text = str(position.get('to_row', 10) if position else '10')
            ET.SubElement(to_elem, "xdr:rowOff").text = "0"

            ET.SubElement(two_cell_anchor, "xdr:pic")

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
    def create_cell_element(worksheet_root: ET.Element, cell_ref: str) -> Optional[ET.Element]:
        """Create a new cell element if it doesn't exist."""
        existing_cell = CellManager.find_cell_element(worksheet_root, cell_ref)
        if existing_cell is not None:
            return existing_cell

        col_str = ''.join(filter(str.isalpha, cell_ref.upper()))
        row_num = int(''.join(filter(str.isdigit, cell_ref)))

        row_element: Optional[ET.Element] = None
        for row in worksheet_root.iter():
            if row.tag.endswith('row') and row.get('r') == str(row_num):
                row_element = row
                break

        if row_element is None:
            sheetdata = worksheet_root.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheetData')
            if sheetdata is not None:
                row_element = ET.SubElement(sheetdata, 'row')
                row_element.set('r', str(row_num))

        if row_element is not None:
            cell_element = ET.SubElement(row_element, 'c')
            cell_element.set('r', cell_ref)
            return cell_element

        return None

    @staticmethod
    def add_dispimg_formula(cell_element: ET.Element, formula: str) -> bool:
        """Add DISPIMG formula to a cell element."""
        try:
            existing_formula = cell_element.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f')
            if existing_formula is not None:
                cell_element.remove(existing_formula)

            formula_element = ET.SubElement(cell_element, 'f')
            formula_element.text = formula.lstrip('=')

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
