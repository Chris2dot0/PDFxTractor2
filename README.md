# PDFxTractor2 - Enhanced PDF to Excel Extraction Tool

A powerful Python tool for extracting structured data from PDF files and converting it to Excel format. This tool is specifically designed for engineering documents and technical specifications.

## 📋 Requirements

### System Requirements
- Python 3.7+
- Windows/Linux/macOS
- 

### Python Dependencies
```
PyPDF2==3.0.1
pdfplumber==0.10.3
pandas==2.1.4
openpyxl==3.1.2
python-docx==1.1.0
Pillow==1.1.0
numpy==1.24.3
regex==2023.10.3
tabula-py==2.8.2
camelot-py[cv]==0.11.0
opencv-python==4.8.1.78
PyMuPDF==1.23.8
```

## 🛠️ Installation

1. **Clone or download the project**
   ```bash
   git clone <repository-url>
   cd PDFxTractor2
   ```

2. **Install Python dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Verify installation**
   ```bash
   python pdf_extractor2.py --help
   ```

## 📁 Project Structure

```
PDFxTractor2/
├── Input/                    # Place PDF files here
├── Output/                   # Extracted Excel files will be saved here
├── pdf_extractor2.py         # Main extraction script
├── batch_processor.py        # Batch processing script
├── test_extractor.py         # Testing and debugging script
├── config.py                 # Configuration file
├── requirements.txt          # Python dependencies
└── README.md                # This file
```

## 🚀 Usage

### Basic Usage
1. Place your PDF files in the `Input/` folder
2. Run the main script:
   ```bash
   python pdf_extractor2.py
   ```
3. Check the `Output/` folder for results

### Advanced Usage

#### Batch Processing
Process multiple files with progress tracking:
```bash
python batch_processor.py
```

With custom options:
```bash
python batch_processor.py --input "MyPDFs" --output "Results" --recursive --max-files 50
```

#### Testing Individual Files
Test extraction on specific files:
```bash
python test_extractor.py list
python test_extractor.py test "filename.pdf"
python test_extractor.py text "filename.pdf"
python test_extractor.py tables "filename.pdf"
```

#### Custom Configuration
Edit `config.py` to customize:
- Field extraction patterns
- Output formats
- Excel formatting
- Processing settings


## 📊 Output Files

The tool generates multiple output formats:

### Individual File Outputs
- **Excel files** (`*_extracted.xlsx`): Formatted spreadsheets with multiple sheets
  - `Structured_Data`: Extracted field data
  - `Table_1`, `Table_2`, etc.: Extracted tables
  - `Summary`: Processing summary
- **JSON files** (`*_extracted.json`): Raw extracted data in JSON format
- **Text files** (`*_raw_text.txt`): Raw extracted text (when using test script)

### Combined Reports
- **Combined Excel Report** (`combined_extraction_report.xlsx`): All extracted data in one file
- **Batch Processing Report** (`batch_report_*.xlsx`): Processing statistics and errors

### Log Files
- `pdf_extractor.log`: Main processing logs
- `batch_processor.log`: Batch processing logs


## 🔧 Supported Fields

The tool extracts the following engineering fields:
- Tag No., Service, Line No.
- Area Classification, Ambient Temperature
- Process specifications (Flow Rate, Pressure, Temperature)
- Material specifications (Body Material, Seat Material, etc.)
- Actuator specifications
- And many more technical parameters

### v2.0 (Current)
- **Enhanced PDF Processing**: Multiple extraction methods (pdfplumber, PyPDF2)
- **Advanced Field Extraction**: Comprehensive regex patterns for engineering fields
- **Table Extraction**: Automatic table detection and extraction
- **Multiple Output Formats**: Excel, JSON, and text outputs
- **Batch Processing**: Process multiple files with progress tracking
- **Error Handling**: Robust error handling and logging
- **Excel Formatting**: Professional formatting with headers and styling
- **Configuration**: Customizable patterns and settings
- **Testing Tools**: Individual file testing and debugging
- **Combined Reports**: Summary reports for all processed files

### v1.0 (Previous)
- Basic PDF text extraction
- Simple field matching
- Sequential processing
- Basic error handling

## 🤝 Contributing

Feel free to submit issues, feature requests, or pull requests to improve the tool.

## 📄 License

This project is open source and available under the MIT License.

## ⚠️ Disclaimer

This tool is designed for engineering and technical documents. Results may vary depending on PDF quality, format, and structure. Always verify extracted data for accuracy in critical applications.
