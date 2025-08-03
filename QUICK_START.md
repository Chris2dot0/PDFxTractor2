# PDFxTractor2 - Quick Start Guide

## 🚀 Get Started in 3 Steps

### 1. Install Dependencies
```bash
python install.py
```
This will automatically:
- Check Python version
- Install all required packages
- Create Input/Output directories
- Test the installation

### 2. Add Your PDF Files
Place your PDF datasheets in the `Input/` folder.

### 3. Run Extraction
```bash
python pdf_extractor2.py
```

## 📊 What You'll Get

### Individual File Outputs
- **Excel files** (`*_extracted.xlsx`): Professional spreadsheets with:
  - `Structured_Data`: Extracted field data
  - `Table_1`, `Table_2`, etc.: Extracted tables
  - `Summary`: Processing summary
- **JSON files** (`*_extracted.json`): Raw data for further processing

### Combined Reports
- **Combined Excel Report**: All extracted data in one file
- **Batch Processing Report**: Statistics and error tracking

## 🛠️ Advanced Usage

### Test Individual Files
```bash
# List available files
python test_extractor.py list

# Test full extraction
python test_extractor.py test "filename.pdf"

# Test text extraction only
python test_extractor.py text "filename.pdf"

# Test table extraction only
python test_extractor.py tables "filename.pdf"
```

### Batch Processing
```bash
# Process all files with progress tracking
python batch_processor.py

# Process with custom options
python batch_processor.py --input "MyPDFs" --output "Results" --recursive --max-files 50
```

### Customize Extraction
Edit `config.py` to:
- Add custom field patterns
- Change output formats
- Modify Excel formatting
- Adjust processing settings

## 🔧 Supported Fields

The tool automatically extracts engineering fields like:
- Tag numbers, service descriptions, line numbers
- Area classifications, ambient temperatures
- Flow rates, pressures, temperatures
- Material specifications (body, seat, etc.)
- Valve types, sizes, ratings
- Manufacturer information, model numbers
- Actuator specifications, end connections
- Design codes, test pressures, operating torques

## 📁 File Structure
```
PDFxTractor2/
├── Input/                    # Your PDF files go here
├── Output/                   # Results are saved here
├── pdf_extractor2.py         # Main extraction script
├── batch_processor.py        # Batch processing
├── test_extractor.py         # Testing and debugging
├── config.py                 # Configuration
├── install.py                # Installation script
├── requirements.txt          # Dependencies
└── README.md                # Full documentation
```

## 🐛 Troubleshooting

### Common Issues
1. **Installation fails**: Run `pip install -r requirements.txt` manually
2. **No data extracted**: Check PDF quality and format
3. **Memory errors**: Process files individually or reduce batch size

### Getting Help
- Check the logs: `pdf_extractor.log`, `batch_processor.log`
- Use test script to debug individual files
- Review extracted raw text to understand PDF structure

## 📈 Performance Tips

- **Large files**: Process individually using test script
- **Many files**: Use batch processor with progress tracking
- **Complex PDFs**: Check raw text extraction first
- **Custom fields**: Add patterns to `config.py`

## 🎯 Example Workflow

1. **Start small**: Test with one file first
   ```bash
   python test_extractor.py test "sample.pdf"
   ```

2. **Review results**: Check Excel and JSON outputs

3. **Customize if needed**: Edit `config.py` for your specific fields

4. **Process all files**: Run batch processor
   ```bash
   python batch_processor.py
   ```

5. **Analyze combined results**: Review `combined_extraction_report.xlsx`

---

**Need more help?** Check the full `README.md` for detailed documentation. 