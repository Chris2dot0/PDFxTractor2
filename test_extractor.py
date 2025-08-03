#!/usr/bin/env python3
"""
Test script for PDFxTractor2
Use this script to test extraction on individual files and debug issues.
"""

import sys
from pathlib import Path
from pdf_extractor2 import PDFExtractor
import json

def test_single_pdf(pdf_path: str):
    """Test extraction on a single PDF file."""
    pdf_path = Path(pdf_path)
    
    if not pdf_path.exists():
        print(f"Error: File {pdf_path} does not exist.")
        return
    
    print(f"Testing extraction on: {pdf_path.name}")
    print("=" * 60)
    
    # Initialize extractor
    extractor = PDFExtractor()
    
    # Process the file
    result = extractor.process_pdf_file(pdf_path)
    
    if result:
        print(f"✓ Successfully processed {pdf_path.name}")
        print(f"  - Raw text length: {result.get('raw_text_length', 0)} characters")
        print(f"  - Structured fields extracted: {len(result.get('structured_data', {}))}")
        print(f"  - Tables extracted: {len(result.get('tables', []))}")
        
        # Display extracted structured data
        if result.get('structured_data'):
            print("\nExtracted Structured Data:")
            print("-" * 40)
            for field, value in result['structured_data'].items():
                print(f"  {field}: {value}")
        
        # Display table information
        if result.get('tables'):
            print(f"\nExtracted Tables:")
            print("-" * 40)
            for i, table in enumerate(result['tables']):
                print(f"  Table {i+1}: {table.shape[0]} rows x {table.shape[1]} columns")
                print(f"    Columns: {list(table.columns)}")
        
        # Save results
        output_dir = Path("Output")
        output_dir.mkdir(exist_ok=True)
        
        excel_path = output_dir / f"{pdf_path.stem}_test.xlsx"
        json_path = output_dir / f"{pdf_path.stem}_test.json"
        
        extractor.save_to_excel(result, excel_path)
        extractor.save_to_json(result, json_path)
        
        print(f"\n✓ Results saved to:")
        print(f"  - Excel: {excel_path}")
        print(f"  - JSON: {json_path}")
        
    else:
        print(f"✗ Failed to process {pdf_path.name}")

def test_text_extraction(pdf_path: str):
    """Test only text extraction from PDF."""
    pdf_path = Path(pdf_path)
    
    if not pdf_path.exists():
        print(f"Error: File {pdf_path} does not exist.")
        return
    
    print(f"Testing text extraction from: {pdf_path.name}")
    print("=" * 60)
    
    extractor = PDFExtractor()
    text_content = extractor.extract_text_from_pdf(pdf_path)
    
    print(f"Text length: {len(text_content)} characters")
    print(f"First 500 characters:")
    print("-" * 40)
    print(text_content[:500])
    print("-" * 40)
    
    # Save raw text to file
    output_dir = Path("Output")
    output_dir.mkdir(exist_ok=True)
    
    text_file = output_dir / f"{pdf_path.stem}_raw_text.txt"
    with open(text_file, 'w', encoding='utf-8') as f:
        f.write(text_content)
    
    print(f"✓ Raw text saved to: {text_file}")

def test_table_extraction(pdf_path: str):
    """Test only table extraction from PDF."""
    pdf_path = Path(pdf_path)
    
    if not pdf_path.exists():
        print(f"Error: File {pdf_path} does not exist.")
        return
    
    print(f"Testing table extraction from: {pdf_path.name}")
    print("=" * 60)
    
    extractor = PDFExtractor()
    tables = extractor.extract_tables_from_pdf(pdf_path)
    
    print(f"Found {len(tables)} tables")
    
    for i, table in enumerate(tables):
        print(f"\nTable {i+1}:")
        print(f"  Shape: {table.shape}")
        print(f"  Columns: {list(table.columns)}")
        print(f"  First few rows:")
        print(table.head(3).to_string())
        print("-" * 40)

def list_pdf_files():
    """List all PDF files in the Input directory."""
    input_dir = Path("Input")
    if not input_dir.exists():
        print("Input directory does not exist.")
        return
    
    pdf_files = list(input_dir.glob("*.pdf"))
    
    if not pdf_files:
        print("No PDF files found in Input directory.")
        return
    
    print("Available PDF files:")
    print("-" * 40)
    for i, pdf_file in enumerate(pdf_files, 1):
        print(f"{i}. {pdf_file.name}")

def main():
    """Main function for the test script."""
    print("PDFxTractor2 - Test Script")
    print("=" * 60)
    
    if len(sys.argv) < 2:
        print("Usage:")
        print("  python test_extractor.py list                    - List available PDF files")
        print("  python test_extractor.py test <filename>         - Test full extraction")
        print("  python test_extractor.py text <filename>         - Test text extraction only")
        print("  python test_extractor.py tables <filename>       - Test table extraction only")
        print("\nExamples:")
        print("  python test_extractor.py list")
        print("  python test_extractor.py test '1 - Control Valve with field names.pdf'")
        return
    
    command = sys.argv[1].lower()
    
    if command == "list":
        list_pdf_files()
    
    elif command == "test" and len(sys.argv) >= 3:
        pdf_path = sys.argv[2]
        if not pdf_path.startswith("Input/"):
            pdf_path = f"Input/{pdf_path}"
        test_single_pdf(pdf_path)
    
    elif command == "text" and len(sys.argv) >= 3:
        pdf_path = sys.argv[2]
        if not pdf_path.startswith("Input/"):
            pdf_path = f"Input/{pdf_path}"
        test_text_extraction(pdf_path)
    
    elif command == "tables" and len(sys.argv) >= 3:
        pdf_path = sys.argv[2]
        if not pdf_path.startswith("Input/"):
            pdf_path = f"Input/{pdf_path}"
        test_table_extraction(pdf_path)
    
    else:
        print("Invalid command or missing filename.")
        print("Use 'python test_extractor.py' for usage information.")

if __name__ == "__main__":
    main() 