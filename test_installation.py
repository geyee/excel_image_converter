#!/usr/bin/env python3
"""
Test script to verify WPS Image Converter installation
"""

def test_imports():
    """Test if all required modules can be imported"""
    print("Testing imports...")
    
    try:
        import zipfile
        print("✓ zipfile module imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import zipfile: {e}")
        return False
        
    try:
        import xml.etree.ElementTree as ET
        print("✓ xml.etree.ElementTree module imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import xml.etree.ElementTree: {e}")
        return False
        
    try:
        from pathlib import Path
        print("✓ pathlib.Path imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import pathlib.Path: {e}")
        return False
        
    try:
        import shutil
        print("✓ shutil module imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import shutil: {e}")
        return False
        
    try:
        from PIL import Image
        print("✓ PIL.Image imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import PIL.Image: {e}")
        print("  Install with: pip install Pillow")
        return False
        
    try:
        import io
        print("✓ io module imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import io: {e}")
        return False
        
    try:
        import uuid
        print("✓ uuid module imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import uuid: {e}")
        return False
        
    return True

def test_converter_import():
    """Test if the converter classes can be imported"""
    print("\nTesting converter imports...")
    
    try:
        from wps_image_converter import WPSImageConverter
        print("✓ WPSImageConverter imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import WPSImageConverter: {e}")
        return False
        
    try:
        from advanced_wps_converter import AdvancedWPSImageConverter
        print("✓ AdvancedWPSImageConverter imported successfully")
    except ImportError as e:
        print(f"✗ Failed to import AdvancedWPSImageConverter: {e}")
        return False
        
    return True

def test_basic_functionality():
    """Test basic functionality without requiring actual files"""
    print("\nTesting basic functionality...")
    
    try:
        from advanced_wps_converter import AdvancedWPSImageConverter
        
        # Test class instantiation (without file)
        converter = AdvancedWPSImageConverter.__new__(AdvancedWPSImageConverter)
        print("✓ Converter class can be instantiated")
        
        # Test method existence
        methods = ['convert_inline_to_float', 'convert_float_to_inline', 'list_images']
        for method in methods:
            if hasattr(converter, method):
                print(f"✓ Method {method} exists")
            else:
                print(f"✗ Method {method} missing")
                return False
                
        return True
        
    except Exception as e:
        print(f"✗ Basic functionality test failed: {e}")
        return False

def test_openpyxl():
    """Test if openpyxl is available for example usage"""
    print("\nTesting openpyxl availability...")
    
    try:
        import openpyxl
        print("✓ openpyxl imported successfully")
        
        # Test basic openpyxl functionality
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws['A1'] = "Test"
        print("✓ openpyxl basic functionality works")
        
        return True
        
    except ImportError as e:
        print(f"✗ openpyxl not available: {e}")
        print("  Install with: pip install openpyxl")
        return False
    except Exception as e:
        print(f"✗ openpyxl test failed: {e}")
        return False

def main():
    """Run all tests"""
    print("WPS Image Converter - Installation Test\n")
    
    tests = [
        ("Basic imports", test_imports),
        ("Converter imports", test_converter_import),
        ("Basic functionality", test_basic_functionality),
        ("openpyxl availability", test_openpyxl)
    ]
    
    passed = 0
    total = len(tests)
    
    for test_name, test_func in tests:
        print(f"Running: {test_name}")
        if test_func():
            passed += 1
            print(f"✓ {test_name} passed\n")
        else:
            print(f"✗ {test_name} failed\n")
    
    print(f"Test Results: {passed}/{total} tests passed")
    
    if passed == total:
        print("\n🎉 All tests passed! The WPS Image Converter is ready to use.")
        print("\nNext steps:")
        print("1. Create a WPS spreadsheet with some images")
        print("2. Run: python advanced_wps_converter.py your_file.xlsx --action inline-to-float")
        print("3. Or try the example: python example_usage.py")
    else:
        print(f"\n⚠️  {total - passed} test(s) failed. Please check the errors above.")
        print("\nCommon solutions:")
        print("1. Install missing dependencies: pip install -r requirements.txt")
        print("2. Check Python version (requires Python 3.6+)")
        print("3. Verify file permissions")
    
    return passed == total

if __name__ == "__main__":
    success = main()
    exit(0 if success else 1)