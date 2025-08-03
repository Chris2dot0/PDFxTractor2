#!/usr/bin/env python3
"""
Batch Processor for PDFxTractor2
Process multiple PDF files with progress tracking and error handling.
"""

import os
import sys
import time
from pathlib import Path
from datetime import datetime
import pandas as pd
from pdf_extractor2 import PDFExtractor
import logging
import openpyxl

# Configure logging for batch processing
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('batch_processor.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class BatchProcessor:
    """Batch processor for multiple PDF files."""
    
    def __init__(self, input_dir: str = "Input", output_dir: str = "Output"):
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(exist_ok=True)
        self.extractor = PDFExtractor(input_dir, output_dir)
        
        # Processing statistics
        self.stats = {
            'total_files': 0,
            'processed': 0,
            'failed': 0,
            'skipped': 0,
            'start_time': None,
            'end_time': None
        }
        
        # Error tracking
        self.errors = []
    
    def get_pdf_files(self, recursive: bool = False) -> list:
        """Get list of PDF files to process."""
        if recursive:
            pdf_files = list(self.input_dir.rglob("*.pdf"))
        else:
            pdf_files = list(self.input_dir.glob("*.pdf"))
        
        return sorted(pdf_files)
    
    def process_batch(self, recursive: bool = False, max_files: int = None):
        """Process a batch of PDF files."""
        pdf_files = self.get_pdf_files(recursive)
        
        if not pdf_files:
            logger.warning(f"No PDF files found in {self.input_dir}")
            return
        
        if max_files:
            pdf_files = pdf_files[:max_files]
        
        self.stats['total_files'] = len(pdf_files)
        self.stats['start_time'] = datetime.now()
        
        logger.info(f"Starting batch processing of {len(pdf_files)} files")
        print(f"\n{'='*60}")
        print(f"PDFxTractor2 - Batch Processing")
        print(f"{'='*60}")
        print(f"Total files to process: {len(pdf_files)}")
        print(f"Input directory: {self.input_dir}")
        print(f"Output directory: {self.output_dir}")
        print(f"{'='*60}\n")
        
        for i, pdf_file in enumerate(pdf_files, 1):
            try:
                print(f"[{i}/{len(pdf_files)}] Processing: {pdf_file.name}")
                
                # Check if file is accessible
                if not pdf_file.exists():
                    logger.warning(f"File not found: {pdf_file}")
                    self.stats['skipped'] += 1
                    continue
                
                # Check file size
                file_size = pdf_file.stat().st_size
                if file_size == 0:
                    logger.warning(f"Empty file: {pdf_file}")
                    self.stats['skipped'] += 1
                    continue
                
                # Process the file
                start_time = time.time()
                result = self.extractor.process_pdf_file(pdf_file)
                processing_time = time.time() - start_time
                
                if result:
                    # Save results
                    base_name = pdf_file.stem
                    excel_path = self.output_dir / f"{base_name}_extracted.xlsx"
                    json_path = self.output_dir / f"{base_name}_extracted.json"
                    
                    self.extractor.save_to_excel(result, excel_path)
                    self.extractor.save_to_json(result, json_path)
                    
                    self.stats['processed'] += 1
                    print(f"  ✓ Success ({processing_time:.2f}s) - {len(result.get('structured_data', {}))} fields, {len(result.get('tables', []))} tables")
                    
                else:
                    self.stats['failed'] += 1
                    error_msg = f"No data extracted from {pdf_file.name}"
                    self.errors.append(error_msg)
                    print(f"  ✗ Failed - {error_msg}")
                
            except Exception as e:
                self.stats['failed'] += 1
                error_msg = f"Error processing {pdf_file.name}: {str(e)}"
                self.errors.append(error_msg)
                logger.error(error_msg)
                print(f"  ✗ Error - {str(e)}")
        
        self.stats['end_time'] = datetime.now()
        self._print_summary()
        self._save_batch_report()
    
    def _print_summary(self):
        """Print processing summary."""
        duration = self.stats['end_time'] - self.stats['start_time']
        
        print(f"\n{'='*60}")
        print(f"BATCH PROCESSING SUMMARY")
        print(f"{'='*60}")
        print(f"Total files: {self.stats['total_files']}")
        print(f"Successfully processed: {self.stats['processed']}")
        print(f"Failed: {self.stats['failed']}")
        print(f"Skipped: {self.stats['skipped']}")
        print(f"Success rate: {(self.stats['processed']/self.stats['total_files']*100):.1f}%")
        print(f"Total processing time: {duration}")
        print(f"Average time per file: {duration/self.stats['total_files']}")
        
        if self.errors:
            print(f"\nErrors encountered:")
            for error in self.errors:
                print(f"  - {error}")
        
        print(f"{'='*60}")
    
    def _save_batch_report(self):
        """Save batch processing report."""
        try:
            report_data = {
                'Batch Processing Report': [
                    ['Processing Date', self.stats['start_time'].strftime('%Y-%m-%d %H:%M:%S')],
                    ['Total Files', self.stats['total_files']],
                    ['Successfully Processed', self.stats['processed']],
                    ['Failed', self.stats['failed']],
                    ['Skipped', self.stats['skipped']],
                    ['Success Rate', f"{(self.stats['processed']/self.stats['total_files']*100):.1f}%"],
                    ['Total Processing Time', str(self.stats['end_time'] - self.stats['start_time'])],
                    ['Average Time Per File', str((self.stats['end_time'] - self.stats['start_time'])/self.stats['total_files'])]
                ]
            }
            
            if self.errors:
                report_data['Errors'] = [[error] for error in self.errors]
            
            # Save as Excel
            report_path = self.output_dir / f"batch_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            
            with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
                for sheet_name, data in report_data.items():
                    df = pd.DataFrame(data)
                    df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
                    
                    # Format the sheet
                    worksheet = writer.sheets[sheet_name]
                    header_font = openpyxl.styles.Font(bold=True, color="FFFFFF")
                    header_fill = openpyxl.styles.PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    
                    for cell in worksheet[1]:
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.alignment = openpyxl.styles.Alignment(horizontal="center")
            
            logger.info(f"Batch report saved to: {report_path}")
            
        except Exception as e:
            logger.error(f"Error saving batch report: {e}")

def main():
    """Main function for batch processing."""
    import argparse
    
    parser = argparse.ArgumentParser(description='Batch process PDF files with PDFxTractor2')
    parser.add_argument('--input', '-i', default='Input', help='Input directory (default: Input)')
    parser.add_argument('--output', '-o', default='Output', help='Output directory (default: Output)')
    parser.add_argument('--recursive', '-r', action='store_true', help='Process subdirectories recursively')
    parser.add_argument('--max-files', '-m', type=int, help='Maximum number of files to process')
    
    args = parser.parse_args()
    
    # Initialize batch processor
    processor = BatchProcessor(args.input, args.output)
    
    # Process batch
    processor.process_batch(recursive=args.recursive, max_files=args.max_files)

if __name__ == "__main__":
    main() 