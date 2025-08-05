#!/usr/bin/env python3
"""
Test script for petrochemical PDF extraction improvements.
This script helps verify that the alignment fixes are working correctly.
"""

import os
import sys
from pathlib import Path
from pdf_extractor2 import PDFExtractor

def test_petrochemical_extraction():
    """Test the improved petrochemical extraction functionality."""
    
    # Initialize the extractor
    extractor = PDFExtractor()
    
    # Check for test PDFs
    input_dir = Path("Input")
    if not input_dir.exists():
        print("❌ Input directory not found. Please place test PDFs in the 'Input' folder.")
        return
    
    pdf_files = list(input_dir.glob("*.pdf"))
    if not pdf_files:
        print("❌ No PDF files found in Input directory.")
        return
    
    print(f"🔍 Found {len(pdf_files)} PDF files to test")
    print("=" * 50)
    
    for pdf_file in pdf_files:
        print(f"\n📄 Testing: {pdf_file.name}")
        print("-" * 30)
        
        try:
            # Process the PDF
            result = extractor.process_pdf_file(pdf_file)
            
            if result and result.get('structured_data'):
                structured_data = result['structured_data']
                
                print(f"✅ Successfully extracted {len(structured_data)} fields")
                
                # Show key fields that should be properly aligned
                key_fields = [
                    'project_name', 'pid_no', 'service', 'location', 'line_no',
                    'equipment_no', 'area_classification', 'tag_number',
                    'plant_name', 'area_name', 'unit_name'
                ]
                
                print("\n📊 Key Field Extraction Results:")
                for field in key_fields:
                    value = structured_data.get(field, "❌ Not found")
                    print(f"  {field}: {value}")
                
                # Show custom fields
                custom_fields = {k: v for k, v in structured_data.items() if k.startswith('spec_udf_c')}
                if custom_fields:
                    print(f"\n🔧 Custom Fields ({len(custom_fields)} found):")
                    for field, value in custom_fields.items():
                        print(f"  {field}: {value}")
                
                # Check table extraction
                tables = result.get('tables', [])
                print(f"\n📋 Tables extracted: {len(tables)}")
                
                if tables:
                    for i, table in enumerate(tables):
                        print(f"  Table {i+1}: {table.shape[0]} rows × {table.shape[1]} columns")
                
            else:
                print("❌ No structured data extracted")
                
        except Exception as e:
            print(f"❌ Error processing {pdf_file.name}: {e}")
    
    print("\n" + "=" * 50)
    print("🎯 Test completed! Check the 'Output' folder for results.")
    print("📁 Look for files with '_extracted_structured.xlsx' suffix for better alignment.")

if __name__ == "__main__":
    test_petrochemical_extraction() 