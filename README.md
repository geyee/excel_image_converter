# WPS Spreadsheet Image Converter

A Python tool for converting between inline images and float images in WPS spreadsheets (and other OpenXML-based spreadsheets like Excel).

## Features

- **Inline to Float Conversion**: Convert inline images to floating images that can be positioned freely
- **Float to Inline Conversion**: Convert floating images back to inline images
- **OpenXML Support**: Works with WPS, Microsoft Excel, and other OpenXML-compatible spreadsheets
- **Batch Processing**: Handle multiple images in a single operation
- **Preservation**: Maintains image quality and positioning during conversion

## What are Inline vs Float Images?

### Inline Images
- Embedded directly within cell content
- Move with cells when rows/columns are inserted/deleted
- Limited positioning options
- Smaller file size

### Float Images
- Positioned independently of cells
- Can be placed anywhere on the worksheet
- More flexible positioning and layering
- Larger file size due to additional positioning data

## Installation

1. Clone this repository:
```bash
git clone <repository-url>
cd wps_image_converter
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

### Command Line Interface

#### Convert Inline Images to Float Images
```bash
python advanced_wps_converter.py your_spreadsheet.xlsx --action inline-to-float --sheet Sheet1
```

#### Convert Float Images to Inline Images
```bash
python advanced_wps_converter.py your_spreadsheet.xlsx --action float-to-inline --sheet Sheet1
```

#### Specify Output File
```bash
python advanced_wps_converter.py your_spreadsheet.xlsx --action inline-to-float --output converted.xlsx
```

### Python API

```python
from advanced_wps_converter import AdvancedWPSImageConverter

# Convert inline images to float
with AdvancedWPSImageConverter("spreadsheet.xlsx") as converter:
    # List current images
    images = converter.list_images("Sheet1")
    print(f"Found {len(images)} images")
    
    # Convert inline to float
    success = converter.convert_inline_to_float("Sheet1")
    if success:
        converter.save_spreadsheet("converted.xlsx")

# Convert float images to inline
with AdvancedWPSImageConverter("spreadsheet.xlsx") as converter:
    success = converter.convert_float_to_inline("Sheet1")
    if success:
        converter.save_spreadsheet("converted_inline.xlsx")
```

### Example Usage

Run the example script to see the converter in action:
```bash
python example_usage.py
```

## How It Works

The converter works by:

1. **Extracting** the OpenXML structure of the spreadsheet
2. **Parsing** the XML files to identify image elements
3. **Converting** between different image representation formats:
   - Inline images use VML (Vector Markup Language) elements
   - Float images use DrawingML elements with positioning data
4. **Reconstructing** the spreadsheet with the new image format
5. **Saving** the modified spreadsheet

## File Structure

```
wps_image_converter/
├── advanced_wps_converter.py    # Main converter class
├── wps_image_converter.py       # Basic converter (simplified)
├── example_usage.py             # Usage examples
├── requirements.txt             # Python dependencies
└── README.md                   # This file
```

## Supported Formats

- **Input**: `.xlsx` files (WPS, Microsoft Excel, LibreOffice Calc)
- **Output**: `.xlsx` files with converted image formats

## Limitations

- Currently supports basic image conversion
- Complex image effects and formatting may not be fully preserved
- Requires the spreadsheet to be in OpenXML format (`.xlsx`)
- Some advanced positioning features may be simplified during conversion

## Troubleshooting

### Common Issues

1. **"File not found"**: Ensure the spreadsheet file exists and is accessible
2. **"No images found"**: The specified worksheet may not contain images
3. **Conversion errors**: Check that the spreadsheet isn't corrupted or password-protected

### Debug Mode

For detailed debugging, you can modify the script to add more verbose logging:
```python
import logging
logging.basicConfig(level=logging.DEBUG)
```

## Contributing

Contributions are welcome! Areas for improvement include:

- Better preservation of image formatting
- Support for more image types
- Batch processing of multiple files
- GUI interface
- Better error handling and recovery

## License

This project is open source. Please check the license file for details.

## Related Projects

- [openpyxl](https://openpyxl.readthedocs.io/) - Python library for reading/writing Excel files
- [python-docx](https://python-docx.readthedocs.io/) - Python library for Word documents
- [Pillow](https://pillow.readthedocs.io/) - Python Imaging Library

## Support

If you encounter issues or have questions:

1. Check the troubleshooting section above
2. Review the example usage
3. Open an issue on the project repository
4. Check that your WPS spreadsheet is in `.xlsx` format
