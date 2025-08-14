#!/usr/bin/env python3
"""
Demonstration of WPS Image Converter showing file size differences
"""

import os
from advanced_wps_converter import AdvancedWPSImageConverter

def demo_conversion():
    """Demonstrate the conversion process"""
    
    original_file = "example_spreadsheet.xlsx"
    if not os.path.exists(original_file):
        print(f"Original file '{original_file}' not found. Please run example_usage.py first.")
        return
    
    print("=== WPS Image Converter Demonstration ===\n")
    
    # Get original file size
    original_size = os.path.getsize(original_file)
    print(f"Original file: {original_file}")
    print(f"Size: {original_size} bytes ({original_size/1024:.2f} KB)")
    
    # Check image types and convert accordingly
    with AdvancedWPSImageConverter(original_file) as converter:
        # List images
        images = converter.list_images("sheet1")
        print(f"   Found {len(images)} images:")
        for img in images:
            if img['type'] == 'inline':
                print(f"     - {img['type']} image {img['index']}: {img['src']}")
            else:
                print(f"     - {img['type']} image {img['index']}: {img['r_id']}")
        
        # Determine conversion direction based on current image type
        if any(img['type'] == 'inline' for img in images):
            # Convert inline to float
            print(f"\n1. Converting inline images to float images...")
            success = converter.convert_inline_to_float("sheet1")
            if success:
                inline_to_float_file = "demo_inline_to_float.xlsx"
                converter.save_spreadsheet(inline_to_float_file)
                inline_to_float_size = os.path.getsize(inline_to_float_file)
                print(f"   ✓ Saved as: {inline_to_float_file}")
                print(f"   Size: {inline_to_float_size} bytes ({inline_to_float_size/1024:.2f} KB)")
                print(f"   Size change: {inline_to_float_size - original_size:+d} bytes")
            else:
                print("   ✗ Conversion failed!")
                return
        else:
            # Convert float to inline first
            print(f"\n1. Converting float images to inline images...")
            success = converter.convert_float_to_inline("sheet1")
            if success:
                float_to_inline_file = "demo_float_to_inline.xlsx"
                converter.save_spreadsheet(float_to_inline_file)
                float_to_inline_size = os.path.getsize(float_to_inline_file)
                print(f"   ✓ Saved as: {float_to_inline_file}")
                print(f"   Size: {float_to_inline_size} bytes ({float_to_inline_size/1024:.2f} KB)")
                print(f"   Size change: {float_to_inline_size - original_size:+d} bytes")
            else:
                print("   ✗ Conversion failed!")
                return
            
            # Now convert inline to float
            print(f"\n2. Converting inline images back to float images...")
            with AdvancedWPSImageConverter(float_to_inline_file) as converter2:
                success = converter2.convert_inline_to_float("sheet1")
                if success:
                    inline_to_float_file = "demo_inline_to_float.xlsx"
                    converter2.save_spreadsheet(inline_to_float_file)
                    inline_to_float_size = os.path.getsize(inline_to_float_file)
                    print(f"   ✓ Saved as: {inline_to_float_file}")
                    print(f"   Size: {inline_to_float_size} bytes ({inline_to_float_size/1024:.2f} KB)")
                    print(f"   Size change: {inline_to_float_size - float_to_inline_size:+d} bytes")
                else:
                    print("   ✗ Conversion failed!")
                    return
    
    # Convert float to inline (if we have inline_to_float_file)
    if 'inline_to_float_file' in locals():
        print(f"\n2. Converting float images back to inline images...")
        with AdvancedWPSImageConverter(inline_to_float_file) as converter:
            # List images
            images = converter.list_images("sheet1")
            print(f"   Found {len(images)} images:")
            for img in images:
                if img['type'] == 'inline':
                    print(f"     - {img['type']} image {img['index']}: {img['src']}")
                else:
                    print(f"     - {img['type']} image {img['index']}: {img['r_id']}")
            
            # Convert
            success = converter.convert_float_to_inline("sheet1")
            if success:
                float_to_inline_file = "demo_float_to_inline.xlsx"
                converter.save_spreadsheet(float_to_inline_file)
                float_to_inline_size = os.path.getsize(float_to_inline_file)
                print(f"   ✓ Saved as: {float_to_inline_file}")
                print(f"   Size: {float_to_inline_size} bytes ({float_to_inline_size/1024:.2f} KB)")
                print(f"   Size change: {float_to_inline_size - inline_to_float_size:+d} bytes")
            else:
                print("   ✗ Conversion failed!")
                return
    else:
        # We already have float_to_inline_file from the first conversion
        print(f"\n2. Converting inline images back to float images...")
        with AdvancedWPSImageConverter(float_to_inline_file) as converter:
            # List images
            images = converter.list_images("sheet1")
            print(f"   Found {len(images)} images:")
            for img in images:
                if img['type'] == 'inline':
                    print(f"     - {img['type']} image {img['index']}: {img['src']}")
                else:
                    print(f"     - {img['type']} image {img['index']}: {img['r_id']}")
            
            # Convert
            success = converter.convert_inline_to_float("sheet1")
            if success:
                inline_to_float_file = "demo_inline_to_float.xlsx"
                converter.save_spreadsheet(inline_to_float_file)
                inline_to_float_size = os.path.getsize(inline_to_float_file)
                print(f"   ✓ Saved as: {inline_to_float_file}")
                print(f"   Size: {inline_to_float_size} bytes ({inline_to_float_size/1024:.2f} KB)")
                print(f"   Size change: {inline_to_float_size - float_to_inline_size:+d} bytes")
            else:
                print("   ✗ Conversion failed!")
                return
    
    # Summary
    print(f"\n=== Conversion Summary ===")
    print(f"Original:           {original_size:>8} bytes ({original_size/1024:>6.2f} KB)")
    print(f"Inline → Float:     {inline_to_float_size:>8} bytes ({inline_to_float_size/1024:>6.2f} KB)")
    print(f"Float → Inline:     {float_to_inline_size:>8} bytes ({float_to_inline_size/1024:>6.2f} KB)")
    
    # File size comparison
    print(f"\nFile size analysis:")
    if inline_to_float_size > original_size:
        print(f"  • Inline → Float: +{inline_to_float_size - original_size} bytes (larger due to positioning data)")
    else:
        print(f"  • Inline → Float: {inline_to_float_size - original_size:+d} bytes")
        
    if float_to_inline_size < inline_to_float_size:
        print(f"  • Float → Inline: {float_to_inline_size - inline_to_float_size:+d} bytes (smaller due to simplified format)")
    else:
        print(f"  • Float → Inline: {float_to_inline_size - inline_to_float_size:+d} bytes")
    
    print(f"\nFiles created:")
    print(f"  • {inline_to_float_file}")
    print(f"  • {float_to_inline_file}")
    
    print(f"\n🎉 Demonstration completed successfully!")
    print(f"   You can now open these files in WPS or Excel to see the differences.")

if __name__ == "__main__":
    demo_conversion()