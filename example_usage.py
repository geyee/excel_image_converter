#!/usr/bin/env python3
"""
Example Usage Script for WPS Spreadsheet Image Converter
Demonstrates various ways to use the converter programmatically.
"""

import sys
from pathlib import Path
from enhanced_wps_converter import EnhancedWPSImageConverter
from dispimg_utils import DISPIMGParser, ImageExtractor

def example_analyze_file(file_path: str):
    """Example: Analyze a WPS file for images."""
    print(f"=== Analyzing {file_path} ===")
    
    try:
        with EnhancedWPSImageConverter(file_path) as converter:
            # Extract and load the file
            if not converter.extract_file():
                print("Failed to extract file")
                return False
            
            if not converter.load_workbook_structure():
                print("Failed to load workbook structure")
                return False
            
            # Find images
            inline_images = converter.find_inline_images()
            floating_images = converter.find_floating_images()
            
            # Print results
            print(f"Found {len(inline_images)} inline images")
            print(f"Found {len(floating_images)} floating images")
            
            # Show detailed information
            if inline_images:
                print("\nInline Images:")
                for i, img in enumerate(inline_images, 1):
                    print(f"  {i}. Cell: {img['cell']}")
                    if img.get('dispimg_info'):
                        dispimg = img['dispimg_info']
                        print(f"     Image: {dispimg.get('image_ref', 'N/A')}")
                        print(f"     Size: {dispimg.get('width', 'auto')} x {dispimg.get('height', 'auto')}")
            
            if floating_images:
                print("\nFloating Images:")
                for i, img in enumerate(floating_images, 1):
                    print(f"  {i}. Drawing: {img['drawing']}")
                    print(f"     Element: {img['element'].tag}")
            
            # Show image files
            image_files = converter.image_extractor.find_image_files()
            if image_files:
                print(f"\nImage Files:")
                for img_file in image_files:
                    print(f"  - {img_file['name']} ({img_file['size']} bytes)")
            
            return True
            
    except Exception as e:
        print(f"Error analyzing file: {e}")
        return False

def example_convert_inline_to_floating(input_file: str, output_file: str):
    """Example: Convert inline images to floating images."""
    print(f"=== Converting inline to floating: {input_file} -> {output_file} ===")
    
    try:
        with EnhancedWPSImageConverter(input_file) as converter:
            # Extract and load
            if not converter.extract_file():
                print("Failed to extract file")
                return False
            
            if not converter.load_workbook_structure():
                print("Failed to load workbook structure")
                return False
            
            # Find inline images
            inline_images = converter.find_inline_images()
            if not inline_images:
                print("No inline images found to convert")
                return True
            
            print(f"Converting {len(inline_images)} inline images...")
            
            # Perform conversion
            if converter.convert_inline_to_floating(inline_images):
                if converter.save_file(output_file):
                    print(f"Successfully converted and saved to {output_file}")
                    
                    # Show statistics
                    stats = converter.get_statistics()
                    print(f"Successful conversions: {stats['conversions_successful']}")
                    print(f"Failed conversions: {stats['conversions_failed']}")
                    return True
                else:
                    print("Failed to save converted file")
                    return False
            else:
                print("Conversion failed")
                return False
                
    except Exception as e:
        print(f"Error during conversion: {e}")
        return False

def example_convert_floating_to_inline(input_file: str, output_file: str, target_cells: list = None):
    """Example: Convert floating images to inline images."""
    print(f"=== Converting floating to inline: {input_file} -> {output_file} ===")
    
    try:
        with EnhancedWPSImageConverter(input_file) as converter:
            # Extract and load
            if not converter.extract_file():
                print("Failed to extract file")
                return False
            
            if not converter.load_workbook_structure():
                print("Failed to load workbook structure")
                return False
            
            # Find floating images
            floating_images = converter.find_floating_images()
            if not floating_images:
                print("No floating images found to convert")
                return True
            
            print(f"Converting {len(floating_images)} floating images...")
            if target_cells:
                print(f"Target cells: {', '.join(target_cells)}")
            
            # Perform conversion
            if converter.convert_floating_to_inline(floating_images, target_cells):
                if converter.save_file(output_file):
                    print(f"Successfully converted and saved to {output_file}")
                    
                    # Show statistics
                    stats = converter.get_statistics()
                    print(f"Successful conversions: {stats['conversions_successful']}")
                    print(f"Failed conversions: {stats['conversions_failed']}")
                    return True
                else:
                    print("Failed to save converted file")
                    return False
            else:
                print("Conversion failed")
                return False
                
    except Exception as e:
        print(f"Error during conversion: {e}")
        return False

def example_dispimg_parsing():
    """Example: Parse and create DISPIMG formulas."""
    print("=== DISPIMG Formula Examples ===")
    
    parser = DISPIMGParser()
    
    # Test formulas
    test_formulas = [
        '=DISPIMG("image1.jpg")',
        '=DISPIMG("image2.png", 100)',
        '=DISPIMG("image3.gif", 150, 200)',
        '=DISPIMG("image4.bmp", 200, 300, "bitmap")',
        'DISPIMG("image5.tiff", 250, 150, "tiff")'  # Without leading =
    ]
    
    print("Parsing DISPIMG formulas:")
    for formula in test_formulas:
        info = parser.parse_dispimg_formula(formula)
        print(f"  Formula: {formula}")
        print(f"  Parsed:  {info}")
        print()
    
    print("Creating DISPIMG formulas:")
    examples = [
        ("myimage.jpg", None, None, None),
        ("photo.png", 100, None, None),
        ("diagram.svg", 150, 200, None),
        ("chart.png", 300, 250, "png")
    ]
    
    for image_ref, width, height, format_type in examples:
        formula = parser.create_dispimg_formula(image_ref, width, height, format_type)
        print(f"  {formula}")

def example_batch_processing(directory: str):
    """Example: Process multiple files in a directory."""
    print(f"=== Batch Processing Directory: {directory} ===")
    
    dir_path = Path(directory)
    if not dir_path.exists():
        print(f"Directory not found: {directory}")
        return False
    
    # Find all Excel/WPS files
    file_patterns = ['*.xlsx', '*.xlsm', '*.et', '*.ett']
    files = []
    for pattern in file_patterns:
        files.extend(dir_path.glob(pattern))
    
    if not files:
        print("No spreadsheet files found")
        return False
    
    print(f"Found {len(files)} spreadsheet files")
    
    results = []
    for file_path in files:
        print(f"\nProcessing: {file_path.name}")
        
        try:
            with EnhancedWPSImageConverter(str(file_path)) as converter:
                if converter.extract_file() and converter.load_workbook_structure():
                    inline_images = converter.find_inline_images()
                    floating_images = converter.find_floating_images()
                    
                    results.append({
                        'file': file_path.name,
                        'inline_count': len(inline_images),
                        'floating_count': len(floating_images),
                        'status': 'success'
                    })
                    
                    print(f"  Inline images: {len(inline_images)}")
                    print(f"  Floating images: {len(floating_images)}")
                else:
                    results.append({
                        'file': file_path.name,
                        'status': 'failed'
                    })
                    print(f"  Failed to process")
                    
        except Exception as e:
            results.append({
                'file': file_path.name,
                'status': 'error',
                'error': str(e)
            })
            print(f"  Error: {e}")
    
    # Summary
    print(f"\n=== Batch Processing Summary ===")
    successful = sum(1 for r in results if r['status'] == 'success')
    total_inline = sum(r.get('inline_count', 0) for r in results if r['status'] == 'success')
    total_floating = sum(r.get('floating_count', 0) for r in results if r['status'] == 'success')
    
    print(f"Files processed: {len(results)}")
    print(f"Successful: {successful}")
    print(f"Total inline images: {total_inline}")
    print(f"Total floating images: {total_floating}")
    
    return True

def main():
    """Main function demonstrating various usage examples."""
    print("WPS Spreadsheet Image Converter - Usage Examples")
    print("=" * 50)
    
    # Check if a test file is provided
    if len(sys.argv) > 1:
        test_file = sys.argv[1]
        
        if not Path(test_file).exists():
            print(f"Test file not found: {test_file}")
            sys.exit(1)
        
        print(f"Using test file: {test_file}")
        
        # Run examples with the test file
        example_analyze_file(test_file)
        
        # Example conversions (uncomment to test)
        # example_convert_inline_to_floating(test_file, "converted_floating.xlsx")
        # example_convert_floating_to_inline(test_file, "converted_inline.xlsx", ["B1", "C2", "D3"])
        
    else:
        print("No test file provided. Running DISPIMG parsing examples only.")
    
    # Always run the parsing examples
    print()
    example_dispimg_parsing()
    
    # Batch processing example (uncomment to test with a directory)
    # example_batch_processing("./test_files")
    
    print("\nExamples completed!")

if __name__ == "__main__":
    main()