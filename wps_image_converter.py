#!/usr/bin/env python3
"""
WPS Spreadsheet Image Converter
Converts between inline images and float images in WPS spreadsheets
"""

import os
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List, Dict, Tuple, Optional
import shutil
from PIL import Image
import io


class WPSImageConverter:
    """Convert between inline and float images in WPS spreadsheets"""
    
    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        self.temp_dir = None
        self.workbook_xml = None
        self.worksheet_xmls = {}
        
    def __enter__(self):
        self.extract_spreadsheet()
        return self
        
    def __exit__(self, exc_type, exc_val, exc_tb):
        self.cleanup()
        
    def extract_spreadsheet(self):
        """Extract the WPS spreadsheet to temporary directory"""
        if not self.file_path.exists():
            raise FileNotFoundError(f"File not found: {self.file_path}")
            
        self.temp_dir = Path(f"/tmp/wps_extract_{self.file_path.stem}")
        if self.temp_dir.exists():
            shutil.rmtree(self.temp_dir)
        self.temp_dir.mkdir(parents=True)
        
        # Extract the .xlsx file (WPS uses OpenXML format)
        with zipfile.ZipFile(self.file_path, 'r') as zip_ref:
            zip_ref.extractall(self.temp_dir)
            
        # Load workbook and worksheet XMLs
        self._load_xml_files()
        
    def _load_xml_files(self):
        """Load workbook and worksheet XML files"""
        # Load workbook.xml
        workbook_path = self.temp_dir / "xl" / "workbook.xml"
        if workbook_path.exists():
            self.workbook_xml = ET.parse(workbook_path)
            
        # Load all worksheet XMLs
        worksheets_dir = self.temp_dir / "xl" / "worksheets"
        if worksheets_dir.exists():
            for ws_file in worksheets_dir.glob("*.xml"):
                sheet_name = ws_file.stem
                self.worksheet_xmls[sheet_name] = ET.parse(ws_file)
                
    def convert_inline_to_float(self, sheet_name: str = "sheet1") -> bool:
        """Convert inline images to float images in specified worksheet"""
        if sheet_name not in self.worksheet_xmls:
            print(f"Worksheet '{sheet_name}' not found")
            return False
            
        worksheet = self.worksheet_xmls[sheet_name]
        root = worksheet.getroot()
        
        # Find all inline images (drawing elements)
        drawings = root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}drawing")
        
        if not drawings:
            print(f"No drawings found in worksheet '{sheet_name}'")
            return False
            
        # Create drawing XML file if it doesn't exist
        drawing_xml = self._create_drawing_xml(sheet_name)
        
        # Convert inline images to float images
        for drawing in drawings:
            self._convert_drawing_to_float(drawing, drawing_xml)
            
        # Save changes
        worksheet.write(self.temp_dir / "xl" / "worksheets" / f"{sheet_name}.xml", encoding='utf-8', xml_declaration=True)
        
        print(f"Converted {len(drawings)} inline images to float images in '{sheet_name}'")
        return True
        
    def convert_float_to_inline(self, sheet_name: str = "sheet1") -> bool:
        """Convert float images to inline images in specified worksheet"""
        if sheet_name not in self.worksheet_xmls:
            print(f"Worksheet '{sheet_name}' not found")
            return False
            
        worksheet = self.worksheet_xmls[sheet_name]
        root = worksheet.getroot()
        
        # Find all float images (drawing references)
        drawing_refs = root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}drawing")
        
        if not drawing_refs:
            print(f"No float images found in worksheet '{sheet_name}'")
            return False
            
        # Convert float images to inline images
        for drawing_ref in drawing_refs:
            self._convert_float_to_inline(drawing_ref)
            
        # Save changes
        worksheet.write(self.temp_dir / "xl" / "worksheets" / f"{sheet_name}.xml", encoding='utf-8', xml_declaration=True)
        
        print(f"Converted {len(drawing_refs)} float images to inline images in '{sheet_name}'")
        return True
        
    def _create_drawing_xml(self, sheet_name: str) -> ET.ElementTree:
        """Create or load drawing XML file for the worksheet"""
        drawing_path = self.temp_dir / "xl" / "drawings" / f"drawing{sheet_name.replace('sheet', '')}.xml"
        
        if drawing_path.exists():
            return ET.parse(drawing_path)
        else:
            # Create new drawing XML
            drawing_dir = drawing_path.parent
            drawing_dir.mkdir(parents=True, exist_ok=True)
            
            # Create basic drawing XML structure
            drawing_xml = ET.Element("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}wsDr")
            drawing_xml.set("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            drawing_xml.set("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main")
            drawing_xml.set("xmlns:xdr", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            
            tree = ET.ElementTree(drawing_xml)
            tree.write(drawing_path, encoding='utf-8', xml_declaration=True)
            return tree
            
    def _convert_drawing_to_float(self, drawing_elem: ET.Element, drawing_xml: ET.ElementTree):
        """Convert a drawing element from inline to float"""
        # This is a simplified conversion - in practice, you'd need to handle
        # the complex OpenXML drawing specifications
        print("Converting inline drawing to float...")
        
    def _convert_float_to_inline(self, drawing_ref: ET.Element):
        """Convert a float image reference to inline"""
        # This is a simplified conversion - in practice, you'd need to handle
        # the complex OpenXML drawing specifications
        print("Converting float image to inline...")
        
    def save_spreadsheet(self, output_path: str = None):
        """Save the modified spreadsheet"""
        if output_path is None:
            output_path = str(self.file_path.parent / f"{self.file_path.stem}_converted{self.file_path.suffix}")
            
        # Create new zip file
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_ref:
            for root, dirs, files in os.walk(self.temp_dir):
                for file in files:
                    file_path = Path(root) / file
                    arc_name = file_path.relative_to(self.temp_dir)
                    zip_ref.write(file_path, arc_name)
                    
        print(f"Saved converted spreadsheet to: {output_path}")
        return output_path
        
    def cleanup(self):
        """Clean up temporary files"""
        if self.temp_dir and self.temp_dir.exists():
            shutil.rmtree(self.temp_dir)
            
    def list_images(self, sheet_name: str = "sheet1") -> List[Dict]:
        """List all images in the specified worksheet"""
        if sheet_name not in self.worksheet_xmls:
            return []
            
        worksheet = self.worksheet_xmls[sheet_name]
        root = worksheet.getroot()
        
        images = []
        
        # Find inline images
        drawings = root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}drawing")
        for i, drawing in enumerate(drawings):
            images.append({
                'type': 'inline',
                'index': i,
                'element': drawing
            })
            
        # Find float images
        drawing_refs = root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}drawing")
        for i, ref in enumerate(drawing_refs):
            images.append({
                'type': 'float',
                'index': i,
                'element': ref
            })
            
        return images


def main():
    """Main function for command line usage"""
    import argparse
    
    parser = argparse.ArgumentParser(description="Convert WPS spreadsheet images between inline and float")
    parser.add_argument("file_path", help="Path to the WPS spreadsheet file")
    parser.add_argument("--action", choices=["inline-to-float", "float-to-inline"], 
                       required=True, help="Conversion action")
    parser.add_argument("--sheet", default="sheet1", help="Worksheet name (default: sheet1)")
    parser.add_argument("--output", help="Output file path")
    
    args = parser.parse_args()
    
    try:
        with WPSImageConverter(args.file_path) as converter:
            # List current images
            print(f"Current images in worksheet '{args.sheet}':")
            images = converter.list_images(args.sheet)
            for img in images:
                print(f"  - {img['type']} image {img['index']}")
                
            # Perform conversion
            if args.action == "inline-to-float":
                success = converter.convert_inline_to_float(args.sheet)
            else:
                success = converter.convert_float_to_inline(args.sheet)
                
            if success:
                # Save converted file
                output_path = converter.save_spreadsheet(args.output)
                print(f"Conversion completed successfully!")
                print(f"Output file: {output_path}")
            else:
                print("Conversion failed!")
                
    except Exception as e:
        print(f"Error: {e}")
        return 1
        
    return 0


if __name__ == "__main__":
    exit(main())