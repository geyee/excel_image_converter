# WPS Spreadsheet Image Converter

A comprehensive Python tool for converting between inline (DISPIMG) and floating images in WPS Spreadsheet files. This tool supports analysis, conversion, and manipulation of images in WPS Office and compatible spreadsheet formats.

## Features

- **Analyze Images**: Detect and analyze both inline (DISPIMG) and floating images
- **Convert Inline to Floating**: Transform DISPIMG functions into floating images
- **Convert Floating to Inline**: Convert floating images into DISPIMG functions
- **Detailed Reporting**: Comprehensive analysis with image information and statistics
- **Error Handling**: Robust error handling with detailed logging
- **Cross-Platform**: Works on Windows, macOS, and Linux

## Installation

1. Clone this repository:
```bash
git clone <repository-url>
cd excel_image_converter
```

2. Install dependencies (optional for enhanced functionality):
```bash
pip install -r requirements.txt
```

Note: The tool works with Python's standard library. Pillow is only needed for advanced image dimension detection.

## Usage

### Command Line Interface

#### Basic Analysis
```bash
# Analyze a WPS file for images
python enhanced_wps_converter.py document.xlsx

# Detailed analysis with verbose output
python enhanced_wps_converter.py document.xlsx --detailed --verbose
```

#### Convert Inline to Floating Images
```bash
# Convert all inline images to floating images
python enhanced_wps_converter.py document.xlsx --mode inline-to-floating -o converted.xlsx
```

#### Convert Floating to Inline Images
```bash
# Convert floating images to inline images in default cells (A1, A2, etc.)
python enhanced_wps_converter.py document.xlsx --mode floating-to-inline -o converted.xlsx

# Convert to specific target cells
python enhanced_wps_converter.py document.xlsx --mode floating-to-inline --cells B1,C2,D3 -o converted.xlsx
```

#### Advanced Options
```bash
# Show conversion statistics
python enhanced_wps_converter.py document.xlsx --stats

# Verbose logging with detailed error information
python enhanced_wps_converter.py document.xlsx --verbose

# Complete analysis with all details
python enhanced_wps_converter.py document.xlsx --mode analyze --detailed --verbose --stats
```

### Command Line Options

- `input_file`: Path to the WPS Spreadsheet file (required)
- `-o, --output`: Output file path for converted file
- `-m, --mode`: Conversion mode (analyze, inline-to-floating, floating-to-inline)
- `--cells`: Comma-separated target cells for floating-to-inline conversion
- `--detailed`: Show detailed analysis of found images
- `-v, --verbose`: Enable verbose logging
- `--stats`: Show conversion statistics

## DISPIMG Function Support

The tool fully supports WPS Spreadsheet's DISPIMG function syntax:

```
=DISPIMG("image_name")
=DISPIMG("image_name", width)
=DISPIMG("image_name", width, height)
=DISPIMG("image_name", width, height, "format")
```

### DISPIMG Parameters
- **image_name**: Reference to the image file or embedded image
- **width**: Image width in pixels (optional)
- **height**: Image height in pixels (optional) 
- **format**: Image format specification (optional)

## File Format Support

- **WPS Spreadsheet** (.et, .ett)
- **Microsoft Excel** (.xlsx, .xlsm)
- **OpenDocument Spreadsheet** (.ods) - partial support

The tool works with any spreadsheet file that uses the Office Open XML format internally.

## Technical Details

### Architecture

The converter consists of several components:

1. **WPSImageConverter**: Main converter class with file handling
2. **EnhancedWPSImageConverter**: Advanced converter with error handling
3. **DISPIMGParser**: Specialized parser for DISPIMG function syntax
4. **ImageExtractor**: Handles image file extraction and management
5. **DrawingManager**: Manages drawing XML files for floating images
6. **CellManager**: Handles cell operations for inline images

### File Structure

The tool extracts and manipulates the internal XML structure of Office files:

```
spreadsheet.xlsx (zip file)
├── xl/
│   ├── workbook.xml          # Main workbook structure
│   ├── worksheets/           # Individual worksheet data
│   │   ├── sheet1.xml
│   │   └── sheet2.xml
│   ├── drawings/             # Floating image definitions
│   │   ├── drawing1.xml
│   │   └── drawing2.xml
│   └── media/                # Embedded image files
│       ├── image1.png
│       └── image2.jpg
```

### Conversion Process

#### Inline to Floating Conversion:
1. Parse DISPIMG functions in worksheet cells
2. Extract image references and parameters
3. Remove DISPIMG formulas from cells
4. Create corresponding drawing XML entries
5. Update relationship files

#### Floating to Inline Conversion:
1. Locate floating images in drawing XML files
2. Extract image information and positioning
3. Remove image elements from drawings
4. Create DISPIMG formulas in target cells
5. Update worksheet XML with new formulas

## Examples

### Python API Usage

```python
from enhanced_wps_converter import EnhancedWPSImageConverter

# Analyze a file
with EnhancedWPSImageConverter("document.xlsx") as converter:
    converter.extract_file()
    converter.load_workbook_structure()
    
    inline_images = converter.find_inline_images()
    floating_images = converter.find_floating_images()
    
    print(f"Found {len(inline_images)} inline images")
    print(f"Found {len(floating_images)} floating images")

# Convert inline to floating
with EnhancedWPSImageConverter("document.xlsx") as converter:
    converter.extract_file()
    converter.load_workbook_structure()
    
    inline_images = converter.find_inline_images()
    if converter.convert_inline_to_floating(inline_images):
        converter.save_file("converted.xlsx")
```

### DISPIMG Parser Usage

```python
from dispimg_utils import DISPIMGParser

parser = DISPIMGParser()

# Parse DISPIMG formula
formula = '=DISPIMG("myimage.jpg", 100, 200, "jpeg")'
info = parser.parse_dispimg_formula(formula)
print(info)
# Output: {'image_ref': 'myimage.jpg', 'width': '100', 'height': '200', 'format': 'jpeg'}

# Create DISPIMG formula
formula = parser.create_dispimg_formula("newimage.png", 150, 100)
print(formula)
# Output: =DISPIMG("newimage.png", 150, 100)
```

## Error Handling

The tool includes comprehensive error handling:

- **File Validation**: Checks file existence and format
- **XML Parsing**: Handles malformed XML gracefully
- **Image Detection**: Continues processing despite individual errors
- **Conversion Errors**: Tracks and reports conversion failures
- **Statistics**: Provides detailed conversion statistics

### Error Categories

1. **File Errors**: Missing files, permission issues, invalid formats
2. **Structure Errors**: Corrupted or unexpected file structure
3. **Parsing Errors**: Invalid XML or DISPIMG syntax
4. **Conversion Errors**: Issues during image conversion process

## Troubleshooting

### Common Issues

1. **"File not found" Error**
   - Check file path and permissions
   - Ensure file exists and is accessible

2. **"Invalid or corrupted zip file" Error**
   - File may be corrupted or not a valid Office file
   - Try opening the file in WPS Spreadsheet to verify

3. **"No inline/floating images found"**
   - File may not contain the expected image types
   - Use `--detailed` option to see what was found

4. **Conversion Failures**
   - Check `--stats` output for detailed error information
   - Use `--verbose` for detailed logging

### Debug Mode

Enable verbose logging for detailed troubleshooting:

```bash
python enhanced_wps_converter.py document.xlsx --verbose --stats
```

## Limitations

- **WPS-Specific Features**: Some WPS-specific formatting may not be preserved
- **Complex Images**: Advanced image effects and transformations may not convert perfectly
- **Large Files**: Very large files may require significant memory
- **Relationships**: Complex image relationships may need manual adjustment

## Contributing

Contributions are welcome! Please ensure:

1. Code follows Python best practices
2. Add appropriate error handling
3. Include tests for new functionality
4. Update documentation as needed

## License

This project is released under the MIT License. See LICENSE file for details.

## Changelog

### Version 1.0.0
- Initial release with basic conversion functionality
- Support for DISPIMG function parsing
- Comprehensive error handling and logging
- Command-line interface with multiple options
