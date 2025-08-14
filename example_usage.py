#!/usr/bin/env python3
"""
Example usage of WPS Image Converter
"""

from advanced_wps_converter import AdvancedWPSImageConverter
import os

def example_usage():
    """Example of how to use the WPS Image Converter"""
    
    # Example file path (replace with your actual WPS spreadsheet)
    file_path = "example_spreadsheet.xlsx"
    
    # Check if file exists
    if not os.path.exists(file_path):
        print(f"Example file '{file_path}' not found.")
        print("Please create a WPS spreadsheet with some images first.")
        return
    
    print("=== WPS Image Converter Example ===\n")
    
    try:
        # Use the converter as a context manager
        with AdvancedWPSImageConverter(file_path) as converter:
            
            # List all worksheets
            print("Available worksheets:")
            for sheet_name in converter.worksheet_xmls.keys():
                print(f"  - {sheet_name}")
            
            # List images in the first worksheet
            first_sheet = list(converter.worksheet_xmls.keys())[0]
            print(f"\nImages in worksheet '{first_sheet}':")
            images = converter.list_images(first_sheet)
            
            if not images:
                print("  No images found.")
            else:
                for img in images:
                    if img['type'] == 'inline':
                        print(f"  - {img['type']} image {img['index']}: {img['src']}")
                    else:
                        print(f"  - {img['type']} image {img['index']}: {img['r_id']}")
            
            # Example: Convert inline images to float (if any exist)
            inline_images = [img for img in images if img['type'] == 'inline']
            if inline_images:
                print(f"\nConverting {len(inline_images)} inline images to float...")
                success = converter.convert_inline_to_float(first_sheet)
                if success:
                    output_path = converter.save_spreadsheet("converted_inline_to_float.xlsx")
                    print(f"Saved as: {output_path}")
            else:
                print("\nNo inline images to convert.")
            
            # Example: Convert float images to inline (if any exist)
            float_images = [img for img in images if img['type'] == 'float']
            if float_images:
                print(f"\nConverting {len(float_images)} float images to inline...")
                success = converter.convert_float_to_inline(first_sheet)
                if success:
                    output_path = converter.save_spreadsheet("converted_float_to_inline.xlsx")
                    print(f"Saved as: {output_path}")
            else:
                print("\nNo float images to convert.")
                
    except Exception as e:
        print(f"Error: {e}")

def create_sample_spreadsheet():
    """Create a sample spreadsheet for testing"""
    try:
        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as OpenpyxlImage
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        
        # Add some sample data
        ws['A1'] = "Sample Data"
        ws['A2'] = "This is a test"
        
        # Try to add a sample image (if available)
        try:
            # Create a simple test image
            from PIL import Image, ImageDraw
            
            # Create a 100x100 test image
            img = Image.new('RGB', (100, 100), color='red')
            draw = ImageDraw.Draw(img)
            draw.text((10, 40), "TEST", fill='white')
            
            # Save temporarily
            img_path = "temp_test_image.png"
            img.save(img_path)
            
            # Add to worksheet
            img_obj = OpenpyxlImage(img_path)
            ws.add_image(img_obj, 'C1')
            
            # Clean up temp file
            os.remove(img_path)
            
        except Exception as e:
            print(f"Could not add sample image: {e}")
        
        # Save the workbook
        filename = "example_spreadsheet.xlsx"
        wb.save(filename)
        print(f"Created sample spreadsheet: {filename}")
        
    except ImportError:
        print("openpyxl not available. Install with: pip install openpyxl")
    except Exception as e:
        print(f"Error creating sample spreadsheet: {e}")

if __name__ == "__main__":
    print("WPS Image Converter Example\n")
    
    # Check if example file exists, create one if not
    if not os.path.exists("example_spreadsheet.xlsx"):
        print("Creating sample spreadsheet...")
        create_sample_spreadsheet()
        print()
    
    # Run the example
    example_usage()