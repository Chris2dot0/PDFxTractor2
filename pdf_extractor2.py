#!/usr/bin/env python3
"""
PDFxTractor2 - Enhanced PDF to Excel Extraction Tool
A powerful Python tool for extracting structured data from PDF files and converting it to Excel format.
Specifically designed for engineering documents and technical specifications.
"""

import os
import re
import json
import logging
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple
import pandas as pd
import pdfplumber
import PyPDF2
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('pdf_extractor.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class PDFExtractor:
    """Main class for extracting structured data from PDF files."""
    
    def __init__(self, input_dir: str = "Input", output_dir: str = "Output"):
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(exist_ok=True)
        
        # Define common engineering field patterns
        self.field_patterns = {
            'tag_no': r'(?i)(tag\s*no\.?|tag\s*number|equipment\s*tag)\s*[:=]?\s*([A-Z0-9\-_]+)',
            'service': r'(?i)(service|application|purpose)\s*[:=]?\s*([^,\n]+)',
            'line_no': r'(?i)(line\s*no\.?|line\s*number|pipeline)\s*[:=]?\s*([A-Z0-9\-_]+)',
            'area_classification': r'(?i)(area\s*classification|hazardous\s*area|zone)\s*[:=]?\s*([^,\n]+)',
            'ambient_temp': r'(?i)(ambient\s*temperature|operating\s*temp|env\.?\s*temp)\s*[:=]?\s*([0-9\-\.]+)\s*[°C]?',
            'flow_rate': r'(?i)(flow\s*rate|capacity|qty)\s*[:=]?\s*([0-9\-\.]+)\s*([A-Za-z/]+)',
            'pressure': r'(?i)(pressure|p)\s*[:=]?\s*([0-9\-\.]+)\s*([A-Za-z]+)',
            'temperature': r'(?i)(temperature|temp)\s*[:=]?\s*([0-9\-\.]+)\s*[°C]?',
            'body_material': r'(?i)(body\s*material|material\s*of\s*construction)\s*[:=]?\s*([^,\n]+)',
            'seat_material': r'(?i)(seat\s*material|sealing\s*material)\s*[:=]?\s*([^,\n]+)',
            'valve_type': r'(?i)(valve\s*type|type\s*of\s*valve)\s*[:=]?\s*([^,\n]+)',
            'size': r'(?i)(size|nominal\s*size|dn|nps)\s*[:=]?\s*([0-9\-\.]+)\s*([A-Za-z]+)?',
            'rating': r'(?i)(rating|class|pressure\s*class)\s*[:=]?\s*([0-9\-\.]+)',
            'manufacturer': r'(?i)(manufacturer|supplier|vendor)\s*[:=]?\s*([^,\n]+)',
            'model': r'(?i)(model|part\s*number|serial\s*number)\s*[:=]?\s*([A-Z0-9\-_]+)',
            'actuator_type': r'(?i)(actuator\s*type|actuation)\s*[:=]?\s*([^,\n]+)',
            'end_connection': r'(?i)(end\s*connection|connection\s*type)\s*[:=]?\s*([^,\n]+)',
            'design_code': r'(?i)(design\s*code|standard|specification)\s*[:=]?\s*([^,\n]+)',
            'test_pressure': r'(?i)(test\s*pressure|hydrostatic\s*test)\s*[:=]?\s*([0-9\-\.]+)\s*([A-Za-z]+)',
            'operating_torque': r'(?i)(operating\s*torque|torque\s*requirement)\s*[:=]?\s*([0-9\-\.]+)\s*([A-Za-z]+)'
        }
        
        # Table detection patterns
        self.table_patterns = [
            r'(?i)specification\s*table',
            r'(?i)technical\s*data',
            r'(?i)design\s*parameters',
            r'(?i)operating\s*conditions'
        ]
    
    def extract_text_from_pdf(self, pdf_path: Path) -> str:
        """Extract text content from PDF using multiple methods."""
        text_content = ""
        
        try:
            # Method 1: Using pdfplumber (better for complex layouts)
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text_content += page_text + "\n"
            
            # Method 2: Fallback to PyPDF2 if pdfplumber fails
            if not text_content.strip():
                with open(pdf_path, 'rb') as file:
                    pdf_reader = PyPDF2.PdfReader(file)
                    for page in pdf_reader.pages:
                        text_content += page.extract_text() + "\n"
                        
        except Exception as e:
            logger.error(f"Error extracting text from {pdf_path}: {e}")
            
        return text_content
    
    def extract_tables_from_pdf(self, pdf_path: Path) -> List[pd.DataFrame]:
        """Extract tables from PDF using pdfplumber."""
        tables = []
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page_num, page in enumerate(pdf.pages):
                    page_tables = page.extract_tables()
                    if page_tables:
                        for table_num, table in enumerate(page_tables):
                            if table and len(table) > 1:  # Ensure table has data
                                df = pd.DataFrame(table[1:], columns=table[0])
                                df = df.dropna(how='all')  # Remove empty rows
                                if not df.empty:
                                    tables.append(df)
                                    logger.info(f"Extracted table {table_num + 1} from page {page_num + 1}")
        except Exception as e:
            logger.error(f"Error extracting tables from {pdf_path}: {e}")
            
        return tables
    
    def extract_structured_data(self, text_content: str, tables: List[pd.DataFrame] = None) -> Dict[str, Any]:
        """Extract structured data using regex patterns and table data."""
        extracted_data = {}
        
        # First, try to extract from text using regex patterns
        for field_name, pattern in self.field_patterns.items():
            matches = re.findall(pattern, text_content, re.MULTILINE | re.IGNORECASE)
            if matches:
                # Take the first match, clean it up
                if isinstance(matches[0], tuple):
                    value = matches[0][-1].strip()  # Get the last group
                else:
                    value = matches[0].strip()
                
                # Clean up the value
                value = re.sub(r'[^\w\s\-\./°]', '', value)
                extracted_data[field_name] = value
                logger.debug(f"Extracted {field_name}: {value}")
        
        # Then, try to extract from tables if available
        if tables:
            # Use improved table extraction
            for table in tables:
                if not table.empty:
                    table_data = self._extract_table_data_improved(table)
                    extracted_data.update(table_data)
        
        # Finally, use targeted extraction based on the text structure
        targeted_data = self._extract_targeted_data(text_content)
        extracted_data.update(targeted_data)
        
        return extracted_data
    
    def _extract_targeted_data(self, text_content: str) -> Dict[str, Any]:
        """Extract data using targeted patterns based on the actual text structure."""
        targeted_data = {}
        
        # Updated targeted patterns to be more flexible for variations in petrochemical PDFs
        targeted_patterns = {
            'tag_no': r'(?i)Tag No\.?\s*(\S+)',
            'service': r'(?i)Service\s*(\S+)',
            'line_no': r'(?i)Line No\.?\s*(\S+)',
            'area_classification': r'(?i)Area Classification\s*(\S+)',
            'ambient_temp_min': r'(?i)Ambient Temperature:\s*Min\.?\s*Max\.?\s*(\S+)',
            'ambient_temp_max': r'(?i)Ambient Temperature:\s*Min\.?\s*Max\.?\s+\S+\s*(\S+)',
            'sound_pressure': r'(?i)Allowable Sound Pressure Level dBA\s*(\S+)',
            'tightness_requirements': r'(?i)Tightness Requirements\s*(\S+)',
            'power_failure_position': r'(?i)Power Failure Position\s*(\S+)',
            'line_size_inlet': r'(?i)Line Size and Schedule Inlet Outlet\s*(\S+)',
            'line_size_outlet': r'(?i)Line Size and Schedule Inlet Outlet\s+\S+\s*(\S+)',
            'design_pressure': r'(?i)Design Pressure\s*(\S+)',
            'design_temperature': r'(?i)Design Temperature\s*(\S+)',
            'operating_pressure': r'(?i)Operating Pressure\s*(\S+)',
            'operating_temperature': r'(?i)Operating Temperature\s*(\S+)',
            'flow_rate': r'(?i)Flow Rate\s*(\S+)',
            'valve_type': r'(?i)Valve Type\s*(\S+)',
            'valve_size': r'(?i)Valve Size\s*(\S+)',
            'body_material': r'(?i)Body Material\s*(\S+)',
            'seat_material': r'(?i)Seat Material\s*(\S+)',
            'actuator_type': r'(?i)Actuator Type\s*(\S+)',
            'manufacturer': r'(?i)Manufacturer\s*(\S+)',
            'model': r'(?i)Model\s*(\S+)',
            'serial_number': r'(?i)Serial Number\s*(\S+)',
            'design_code': r'(?i)Design Code\s*(\S+)',
            'test_pressure': r'(?i)Test Pressure\s*(\S+)',
            'operating_torque': r'(?i)Operating Torque\s*(\S+)'
        }
        
        for field_name, pattern in targeted_patterns.items():
            matches = re.findall(pattern, text_content)
            if matches:
                value = matches[0].strip()
                if value and value not in ['None', 'nan', '']:
                    targeted_data[field_name] = value
        
        # Also look for spec_udf_c* patterns with their values
        spec_pattern = r'spec_udf_c\d+'
        spec_matches = re.findall(spec_pattern, text_content)
        for i, spec_field in enumerate(spec_matches):
            # Try to find the value after the spec field
            value_pattern = rf'{spec_field}\s+(\w+)'
            value_matches = re.findall(value_pattern, text_content)
            if value_matches:
                targeted_data[spec_field] = value_matches[0].strip()
        
        return targeted_data
    
    def _extract_from_tables(self, tables: List[pd.DataFrame]) -> Dict[str, Any]:
        """Extract structured data from tables."""
        table_data = {}
        
        for table_idx, table in enumerate(tables):
            if table.empty:
                continue
                
            # First, try the petrochemical-specific extraction for better alignment
            petrochemical_data = self._extract_petrochemical_table_structure(table)
            if petrochemical_data:
                table_data.update(petrochemical_data)
                continue  # Skip generic extraction if petrochemical extraction found data
            
            # Fallback to generic extraction if petrochemical extraction didn't work
            # Convert table to string for easier processing
            table_str = table.to_string()
            
            # Look for key-value pairs in the table
            for field_name, pattern in self.field_patterns.items():
                if field_name not in table_data:  # Don't overwrite if already found
                    matches = re.findall(pattern, table_str, re.MULTILINE | re.IGNORECASE)
                    if matches:
                        if isinstance(matches[0], tuple):
                            value = matches[0][-1].strip()
                        else:
                            value = matches[0].strip()
                        
                        # Clean up the value
                        value = re.sub(r'[^\w\s\-\./°]', '', value)
                        table_data[field_name] = value
            
            # Also look for common field patterns in table headers and data
            table_data.update(self._extract_table_fields(table))
        
        return table_data
    
    def _extract_table_fields(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Extract fields from table structure."""
        fields = {}
        
        try:
            # Convert table to string for analysis
            table_str = table.to_string()
            
            # Look for common engineering field patterns in the table
            field_mappings = {
                'tag_no': [r'cmpnt_name', r'tag\s*no', r'equipment\s*id'],
                'service': [r'cmpnt_serv', r'service', r'application'],
                'line_no': [r'line_num', r'line\s*no', r'pipeline'],
                'area_classification': [r'udt_supplec', r'area\s*class', r'zone'],
                'pressure': [r'pressure', r'design\s*press', r'p'],
                'manufacturer': [r'cmpnt_mfr_id', r'manufacturer', r'supplier'],
                'model': [r'Number', r'model', r'part\s*number'],
                'body_material': [r'spec_udf_c91', r'body\s*material', r'material'],
                'seat_material': [r'spec_udf_c76', r'seat\s*material', r'sealing'],
                'design_code': [r'Control\s*Valve', r'design\s*code', r'standard'],
                'size': [r'size', r'nominal\s*size', r'dn', r'nps'],
                'rating': [r'rating', r'class', r'pressure\s*class'],
                'actuator_type': [r'actuator', r'actuation', r'operator'],
                'end_connection': [r'connection', r'end\s*connection', r'flange'],
                'temperature': [r'temperature', r'temp', r'design\s*temp'],
                'flow_rate': [r'flow', r'capacity', r'rate'],
                'test_pressure': [r'test\s*pressure', r'hydrostatic', r'test'],
                'operating_torque': [r'torque', r'operating\s*torque', r'torque\s*req']
            }
            
            for field_name, patterns in field_mappings.items():
                if field_name not in fields:  # Don't overwrite existing data
                    for pattern in patterns:
                        matches = re.findall(pattern, table_str, re.IGNORECASE)
                        if matches:
                            # Get the corresponding value from the table
                            value = self._get_table_value(table, pattern)
                            if value:
                                fields[field_name] = value
                                break
            
            # Also extract any spec_udf_c* fields (custom specification fields)
            spec_pattern = r'spec_udf_c\d+'
            spec_matches = re.findall(spec_pattern, table_str)
            for i, spec_field in enumerate(spec_matches):
                if spec_field not in fields:
                    value = self._get_table_value(table, spec_field)
                    if value:
                        fields[f'spec_{i+1}'] = value
            
            # Try to extract key-value pairs from table structure
            fields.update(self._extract_key_value_pairs(table))
            
        except Exception as e:
            logger.warning(f"Error extracting table fields: {e}")
        
        return fields
    
    def _extract_key_value_pairs(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Extract key-value pairs from table structure."""
        pairs = {}
        
        try:
            # Look for common patterns in the table
            # This is based on the structure we saw in the Excel screenshot
            
            # Common field mappings based on the table structure
            field_mappings = {
                'pid_no': 'P&ID No',
                'service': 'Service', 
                'location': 'Location',
                'line_no': 'Line No',
                'equipment_no': 'Equipment No',
                'area_classification': 'Area Classification',
                'design_pressure': 'Design Press (Min/Max)',
                'design_temperature': 'Design Temp (Min/Max)',
                'plant_name': 'Plant Name',
                'area_name': 'Area Name',
                'unit_name': 'Unit Name',
                'work_breakdown': 'Work Breakdown Structure',
                'ambient_temp': 'Ambient Temp Min/Max',
                'atmospheric_pressure': 'Atmospheric Pressure'
            }
            
            # Search for these fields in the table
            for field_key, field_label in field_mappings.items():
                value = self._find_field_value(table, field_label)
                if value:
                    pairs[field_key] = value
            
            # Also look for any spec_udf_c* patterns and their values
            spec_fields = self._extract_spec_fields(table)
            pairs.update(spec_fields)
            
        except Exception as e:
            logger.debug(f"Error extracting key-value pairs: {e}")
        
        return pairs
    
    def _find_field_value(self, table: pd.DataFrame, field_name: str) -> str:
        """Find the value corresponding to a field name in the table."""
        try:
            # Search in column headers first
            for col in table.columns:
                if col and isinstance(col, str) and field_name.lower() in col.lower():
                    # Get the first non-empty value in this column
                    for val in table[col]:
                        if pd.notna(val) and str(val).strip():
                            return str(val).strip()
            
            # Search in table data
            for idx, row in table.iterrows():
                for col in table.columns:
                    if pd.notna(row[col]) and isinstance(row[col], str):
                        if field_name.lower() in row[col].lower():
                            # Look for the corresponding value in adjacent columns
                            for adj_col in table.columns:
                                if adj_col != col:
                                    adj_val = row[adj_col]
                                    if pd.notna(adj_val) and str(adj_val).strip():
                                        return str(adj_val).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error finding field value for {field_name}: {e}")
            return ""
    
    def _extract_spec_fields(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Extract spec_udf_c* fields and their values."""
        spec_fields = {}
        
        try:
            # Look for spec_udf_c* patterns in the table
            spec_pattern = r'spec_udf_c\d+'
            
            for idx, row in table.iterrows():
                for col in table.columns:
                    if pd.notna(row[col]) and isinstance(row[col], str):
                        matches = re.findall(spec_pattern, row[col])
                        for match in matches:
                            # Try to find the corresponding value
                            value = self._get_adjacent_value(table, idx, col)
                            if value:
                                spec_fields[match] = value
            
        except Exception as e:
            logger.debug(f"Error extracting spec fields: {e}")
        
        return spec_fields
    
    def _get_adjacent_value(self, table: pd.DataFrame, row_idx: int, col_name: str) -> str:
        """Get the value from an adjacent column in the same row."""
        try:
            # Get the column index
            col_idx = table.columns.get_loc(col_name)
            
            # Try the next column
            if col_idx + 1 < len(table.columns):
                next_col = table.columns[col_idx + 1]
                val = table.iloc[row_idx][next_col]
                if pd.notna(val) and str(val).strip():
                    return str(val).strip()
            
            # Try the previous column
            if col_idx - 1 >= 0:
                prev_col = table.columns[col_idx - 1]
                val = table.iloc[row_idx][prev_col]
                if pd.notna(val) and str(val).strip():
                    return str(val).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error getting adjacent value: {e}")
            return ""
    
    def _get_table_value(self, table: pd.DataFrame, field_pattern: str) -> str:
        """Get the value corresponding to a field pattern in the table."""
        try:
            # Search for the pattern in the table
            for col in table.columns:
                if col and isinstance(col, str):
                    if re.search(field_pattern, col, re.IGNORECASE):
                        # Get the first non-empty value in this column
                        for val in table[col]:
                            if pd.notna(val) and str(val).strip():
                                return str(val).strip()
            
            # If not found in column headers, search in the data
            for idx, row in table.iterrows():
                for col in table.columns:
                    if pd.notna(row[col]) and isinstance(row[col], str):
                        if re.search(field_pattern, row[col], re.IGNORECASE):
                            return str(row[col]).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error getting table value for {field_pattern}: {e}")
            return ""
    
    def _extract_table_data_improved(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Improved method to extract structured data from table."""
        extracted_data = {}
        
        try:
            # Convert table to a more manageable format
            table_str = table.to_string()
            
            # Look for specific patterns we know exist in the table
            patterns_to_extract = {
                'tag_no': [r'cmpnt_name'],
                'service': [r'cmpnt_serv'],
                'line_no': [r'line_num'],
                'area_classification': [r'spec_udf_c01'],
                'manufacturer': [r'cmpnt_mfr_id'],
                'body_material': [r'spec_udf_c91'],
                'seat_material': [r'spec_udf_c76'],
                'design_code': [r'Control\s*Valve'],
                'model': [r'spec_udf_c73'],
                'pressure': [r'pressure', r'design\s*press'],
                'temperature': [r'temperature', r'design\s*temp'],
                'size': [r'size', r'nominal'],
                'rating': [r'rating', r'class'],
                'actuator_type': [r'actuator', r'actuation'],
                'end_connection': [r'connection', r'end'],
                'flow_rate': [r'flow', r'capacity'],
                'test_pressure': [r'test\s*pressure'],
                'operating_torque': [r'torque']
            }
            
            # Extract values for each pattern
            for field_name, patterns in patterns_to_extract.items():
                for pattern in patterns:
                    matches = re.findall(pattern, table_str, re.IGNORECASE)
                    if matches:
                        # Try to get the actual value from the table
                        value = self._get_clean_table_value(table, pattern)
                        if value and value not in ['None', 'nan', '']:
                            extracted_data[field_name] = value
                            break
            
            # Also extract any spec_udf_c* fields with their values
            spec_fields = self._extract_spec_fields_improved(table)
            extracted_data.update(spec_fields)
            
        except Exception as e:
            logger.warning(f"Error in improved table extraction: {e}")
        
        return extracted_data
    
    def _get_clean_table_value(self, table: pd.DataFrame, pattern: str) -> str:
        """Get a clean value from the table for a given pattern."""
        try:
            # First, try to find the pattern in column headers
            for col in table.columns:
                if col and isinstance(col, str):
                    if re.search(pattern, col, re.IGNORECASE):
                        # Look for the first non-empty value in this column
                        for val in table[col]:
                            if pd.notna(val) and str(val).strip() and str(val).strip() not in ['None', 'nan', '']:
                                return str(val).strip()
            
            # If not found in headers, search in the data
            for idx, row in table.iterrows():
                for col in table.columns:
                    if pd.notna(row[col]) and isinstance(row[col], str):
                        if re.search(pattern, row[col], re.IGNORECASE):
                            # Look for a value in adjacent columns
                            for adj_col in table.columns:
                                if adj_col != col:
                                    adj_val = row[adj_col]
                                    if pd.notna(adj_val) and str(adj_val).strip() and str(adj_val).strip() not in ['None', 'nan', '']:
                                        return str(adj_val).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error getting clean table value for {pattern}: {e}")
            return ""
    
    def _extract_spec_fields_improved(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Improved extraction of spec_udf_c* fields."""
        spec_fields = {}
        
        try:
            # Look for spec_udf_c* patterns in the table
            spec_pattern = r'spec_udf_c\d+'
            
            for idx, row in table.iterrows():
                for col in table.columns:
                    if pd.notna(row[col]) and isinstance(row[col], str):
                        matches = re.findall(spec_pattern, row[col])
                        for match in matches:
                            # Try to find the corresponding value in adjacent columns
                            value = self._get_adjacent_clean_value(table, idx, col)
                            if value and value not in ['None', 'nan', '']:
                                spec_fields[match] = value
            
        except Exception as e:
            logger.debug(f"Error extracting spec fields: {e}")
        
        return spec_fields
    
    def _get_adjacent_clean_value(self, table: pd.DataFrame, row_idx: int, col_name: str) -> str:
        """Get a clean value from an adjacent column."""
        try:
            # Get the column index
            col_idx = table.columns.get_loc(col_name)
            
            # Try the next column
            if col_idx + 1 < len(table.columns):
                next_col = table.columns[col_idx + 1]
                val = table.iloc[row_idx][next_col]
                if pd.notna(val) and str(val).strip() and str(val).strip() not in ['None', 'nan', '']:
                    return str(val).strip()
            
            # Try the previous column
            if col_idx - 1 >= 0:
                prev_col = table.columns[col_idx - 1]
                val = table.iloc[row_idx][prev_col]
                if pd.notna(val) and str(val).strip() and str(val).strip() not in ['None', 'nan', '']:
                    return str(val).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error getting adjacent clean value: {e}")
            return ""
    
    def _extract_petrochemical_table_structure(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Extract data from petrochemical engineering table structure with proper alignment."""
        extracted_data = {}
        
        try:
            # Handle the two-section table structure we see in petrochemical PDFs
            # Left section: Field names and their corresponding data fields
            # Right section: Additional specifications and values
            
            # First, identify the structure by looking for common patterns
            table_str = table.to_string()
            
            # Extract field mappings from the left section
            left_section_fields = {
                'project_name': ['Project Name', 'roject Name'],
                'pid_no': ['P&ID No', 'pid_no'],
                'service': ['Service', 'cmpnt_serv'],
                'location': ['Location', 'cmpnt_loc_id'],
                'line_no': ['Line No', 'line_num'],
                'equipment_no': ['Equipment No', 'equip_id'],
                'area_classification': ['Area Classification', 'udt_support_id16'],
                'design_pressure': ['Design Press', 'pd_press'],
                'design_temperature': ['Design Temp', 'pd_design'],
                'spec_udf_c09': ['spec udf c09', 'spec_udf_c10']
            }
            
            # Extract right section fields
            right_section_fields = {
                'tag_number': ['Tag Number', 'cmpnt_name'],
                'plant_name': ['Plant Name', 'plant_id'],
                'area_name': ['Area Name', 'area_id'],
                'unit_name': ['Unit Name', 'unit_id'],
                'work_breakdown': ['Work Breakdown Structure', 'udf_c10'],
                'ambient_temp': ['Ambient Temp', 'spec_ud'],
                'atmospheric_pressure': ['Atmospheric Pressure', 'spec_udf_c11'],
                'mwp_design_temp': ['MWP @ Design Temp', 'spec_udf_c27'],
                'spec_udf_c15': ['spec udf c15', 'spec_udf_c13'],
                'spec_udf_c16': ['spec udf c16']
            }
            
            # Process left section
            for field_name, patterns in left_section_fields.items():
                for pattern in patterns:
                    value = self._find_aligned_value(table, pattern)
                    if value:
                        extracted_data[field_name] = value
                        break
            
            # Process right section
            for field_name, patterns in right_section_fields.items():
                for pattern in patterns:
                    value = self._find_aligned_value(table, pattern)
                    if value:
                        extracted_data[field_name] = value
                        break
            
            # Handle Units columns properly
            units_data = self._extract_units_data(table)
            extracted_data.update(units_data)
            
        except Exception as e:
            logger.warning(f"Error in petrochemical table extraction: {e}")
        
        return extracted_data
    
    def _find_aligned_value(self, table: pd.DataFrame, field_pattern: str) -> str:
        """Find the value that corresponds to a field pattern with proper alignment."""
        try:
            # Look for the pattern in the table
            for idx, row in table.iterrows():
                for col_idx, col_name in enumerate(table.columns):
                    cell_value = str(row[col_name]) if pd.notna(row[col_name]) else ""
                    
                    if re.search(field_pattern, cell_value, re.IGNORECASE):
                        # Look for the corresponding value in the next column
                        if col_idx + 1 < len(table.columns):
                            next_col = table.columns[col_idx + 1]
                            next_value = row[next_col]
                            if pd.notna(next_value) and str(next_value).strip() and str(next_value).strip() not in ['None', 'nan', '']:
                                return str(next_value).strip()
                        
                        # If not found in next column, look in the same row but different columns
                        for other_col in table.columns:
                            if other_col != col_name:
                                other_value = row[other_col]
                                if pd.notna(other_value) and str(other_value).strip() and str(other_value).strip() not in ['None', 'nan', '']:
                                    # Check if this looks like a value (not another field name)
                                    if not re.search(r'[A-Za-z_]+', str(other_value)):
                                        return str(other_value).strip()
            
            return ""
            
        except Exception as e:
            logger.debug(f"Error finding aligned value for {field_pattern}: {e}")
            return ""
    
    def _extract_units_data(self, table: pd.DataFrame) -> Dict[str, Any]:
        """Extract units data from the table structure."""
        units_data = {}
        
        try:
            # Look for "Units" columns and their corresponding values
            for idx, row in table.iterrows():
                for col_idx, col_name in enumerate(table.columns):
                    cell_value = str(row[col_name]) if pd.notna(row[col_name]) else ""
                    
                    if re.search(r'Units', cell_value, re.IGNORECASE):
                        # Find the field name in the previous column
                        if col_idx > 0:
                            prev_col = table.columns[col_idx - 1]
                            field_name = row[prev_col]
                            if pd.notna(field_name) and str(field_name).strip():
                                units_data[f"{str(field_name).strip()}_units"] = cell_value.strip()
            
        except Exception as e:
            logger.debug(f"Error extracting units data: {e}")
        
        return units_data

    def process_pdf_file(self, pdf_path: Path) -> Dict[str, Any]:
        """Process a single PDF file and extract all data."""
        logger.info(f"Processing: {pdf_path.name}")
        
        # Extract text content
        text_content = self.extract_text_from_pdf(pdf_path)
        if not text_content.strip():
            logger.warning(f"No text content extracted from {pdf_path.name}")
            return {}
        
        # Extract tables
        tables = self.extract_tables_from_pdf(pdf_path)
        
        # Extract structured data
        structured_data = self.extract_structured_data(text_content, tables)
        
        # Combine results
        result = {
            'filename': pdf_path.name,
            'processed_date': datetime.now().isoformat(),
            'structured_data': structured_data,
            'tables': tables,
            'raw_text_length': len(text_content)
        }
        
        logger.info(f"Successfully processed {pdf_path.name}")
        return result
    
    def save_to_excel(self, data: Dict[str, Any], output_path: Path):
        """Save extracted data to Excel file with formatting."""
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # Save structured data
                if data.get('structured_data'):
                    df_structured = pd.DataFrame([data['structured_data']])
                    df_structured.to_excel(writer, sheet_name='Structured_Data', index=False)
                    
                    # Format the structured data sheet
                    workbook = writer.book
                    worksheet = writer.sheets['Structured_Data']
                    
                    # Apply formatting
                    header_font = Font(bold=True, color="FFFFFF")
                    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    
                    for cell in worksheet[1]:
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.alignment = Alignment(horizontal="center")
                
                # Save tables
                if data.get('tables'):
                    for i, table in enumerate(data['tables']):
                        sheet_name = f'Table_{i+1}'
                        if len(sheet_name) > 31:  # Excel sheet name limit
                            sheet_name = f'Table_{i+1}'[:31]
                        
                        table.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        # Format table sheet
                        worksheet = writer.sheets[sheet_name]
                        header_font = Font(bold=True, color="FFFFFF")
                        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                        
                        for cell in worksheet[1]:
                            cell.font = header_font
                            cell.fill = header_fill
                            cell.alignment = Alignment(horizontal="center")
                
                # Save summary
                summary_data = {
                    'Field': ['Filename', 'Processed Date', 'Raw Text Length', 'Structured Fields', 'Tables Extracted'],
                    'Value': [
                        data.get('filename', ''),
                        data.get('processed_date', ''),
                        data.get('raw_text_length', 0),
                        len(data.get('structured_data', {})),
                        len(data.get('tables', []))
                    ]
                }
                df_summary = pd.DataFrame(summary_data)
                df_summary.to_excel(writer, sheet_name='Summary', index=False)
                
                # Format summary sheet
                worksheet = writer.sheets['Summary']
                header_font = Font(bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                
                for cell in worksheet[1]:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal="center")
            
            logger.info(f"Data saved to: {output_path}")
            
        except Exception as e:
            logger.error(f"Error saving to Excel: {e}")
    
    def save_to_json(self, data: Dict[str, Any], output_path: Path):
        """Save extracted data to JSON file."""
        try:
            # Convert DataFrames to dictionaries for JSON serialization
            json_data = data.copy()
            if 'tables' in json_data:
                json_data['tables'] = [table.to_dict('records') for table in json_data['tables']]
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, indent=2, ensure_ascii=False)
            
            logger.info(f"Data saved to: {output_path}")
            
        except Exception as e:
            logger.error(f"Error saving to JSON: {e}")
    
    def save_to_excel_structured(self, data: Dict[str, Any], output_path: Path):
        """Save extracted data to Excel with better structure preservation."""
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # Save structured data with better organization
                if data.get('structured_data'):
                    # Create a more organized structured data sheet
                    structured_data = data['structured_data']
                    
                    # Separate data into logical groups
                    basic_info = {}
                    technical_specs = {}
                    custom_fields = {}
                    
                    for key, value in structured_data.items():
                        if key.startswith('spec_udf_c'):
                            custom_fields[key] = value
                        elif key in ['tag_number', 'project_name', 'pid_no', 'service', 'location', 'line_no', 'equipment_no']:
                            basic_info[key] = value
                        else:
                            technical_specs[key] = value
                    
                    # Create separate sheets for different data types
                    if basic_info:
                        df_basic = pd.DataFrame([basic_info])
                        df_basic.to_excel(writer, sheet_name='Basic_Info', index=False)
                        self._format_excel_sheet(writer, 'Basic_Info')
                    
                    if technical_specs:
                        df_tech = pd.DataFrame([technical_specs])
                        df_tech.to_excel(writer, sheet_name='Technical_Specs', index=False)
                        self._format_excel_sheet(writer, 'Technical_Specs')
                    
                    if custom_fields:
                        df_custom = pd.DataFrame([custom_fields])
                        df_custom.to_excel(writer, sheet_name='Custom_Fields', index=False)
                        self._format_excel_sheet(writer, 'Custom_Fields')
                    
                    # Also save the complete structured data
                    df_complete = pd.DataFrame([structured_data])
                    df_complete.to_excel(writer, sheet_name='Complete_Data', index=False)
                    self._format_excel_sheet(writer, 'Complete_Data')
                
                # Save original tables with better formatting
                if data.get('tables'):
                    for i, table in enumerate(data['tables']):
                        sheet_name = f'Original_Table_{i+1}'
                        if len(sheet_name) > 31:
                            sheet_name = f'Table_{i+1}'[:31]
                        
                        # Clean up the table data
                        cleaned_table = table.copy()
                        for col in cleaned_table.columns:
                            cleaned_table[col] = cleaned_table[col].astype(str).str.strip()
                        
                        cleaned_table.to_excel(writer, sheet_name=sheet_name, index=False)
                        self._format_excel_sheet(writer, sheet_name)
                
                # Save summary with more details
                summary_data = {
                    'Field': [
                        'Filename', 'Processed Date', 'Raw Text Length', 
                        'Basic Info Fields', 'Technical Spec Fields', 'Custom Fields',
                        'Tables Extracted', 'Total Structured Fields'
                    ],
                    'Value': [
                        data.get('filename', ''),
                        data.get('processed_date', ''),
                        data.get('raw_text_length', 0),
                        len(basic_info) if 'basic_info' in locals() else 0,
                        len(technical_specs) if 'technical_specs' in locals() else 0,
                        len(custom_fields) if 'custom_fields' in locals() else 0,
                        len(data.get('tables', [])),
                        len(data.get('structured_data', {}))
                    ]
                }
                df_summary = pd.DataFrame(summary_data)
                df_summary.to_excel(writer, sheet_name='Summary', index=False)
                self._format_excel_sheet(writer, 'Summary')
            
            logger.info(f"Structured data saved to: {output_path}")
            
        except Exception as e:
            logger.error(f"Error saving structured Excel: {e}")
    
    def _format_excel_sheet(self, writer, sheet_name: str):
        """Apply consistent formatting to Excel sheets."""
        try:
            worksheet = writer.sheets[sheet_name]
            
            # Format headers
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
                worksheet.column_dimensions[column_letter].width = adjusted_width
                
        except Exception as e:
            logger.debug(f"Error formatting sheet {sheet_name}: {e}")

    def process_all_pdfs(self):
        """Process all PDF files in the input directory."""
        pdf_files = list(self.input_dir.glob("*.pdf"))
        
        if not pdf_files:
            logger.warning(f"No PDF files found in {self.input_dir}")
            return
        
        all_results = []
        
        for pdf_file in pdf_files:
            try:
                # Process the PDF
                result = self.process_pdf_file(pdf_file)
                if result:
                    all_results.append(result)
                    
                    # Save individual results with structured output
                    output_name = f"{pdf_file.stem}_extracted_structured.xlsx"
                    output_path = self.output_dir / output_name
                    self.save_to_excel_structured(result, output_path)
                    
                    # Also save JSON for debugging
                    json_name = f"{pdf_file.stem}_extracted.json"
                    json_path = self.output_dir / json_name
                    self.save_to_json(result, json_path)
                    
            except Exception as e:
                logger.error(f"Error processing {pdf_file.name}: {e}")
        
        # Create combined report
        if all_results:
            self.create_combined_report(all_results)
        
        logger.info(f"Processed {len(all_results)} PDF files")
        return all_results
    
    def create_combined_report(self, all_results: List[Dict[str, Any]]):
        """Create a combined report with all extracted data."""
        try:
            # Combine all structured data
            combined_data = []
            for result in all_results:
                row = result['structured_data'].copy()
                row['filename'] = result['filename']
                row['processed_date'] = result['processed_date']
                combined_data.append(row)
            
            if combined_data:
                df_combined = pd.DataFrame(combined_data)
                
                # Save combined report
                combined_path = self.output_dir / "combined_extraction_report.xlsx"
                
                with pd.ExcelWriter(combined_path, engine='openpyxl') as writer:
                    df_combined.to_excel(writer, sheet_name='Combined_Data', index=False)
                    
                    # Format the combined sheet
                    workbook = writer.book
                    worksheet = writer.sheets['Combined_Data']
                    
                    header_font = Font(bold=True, color="FFFFFF")
                    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    
                    for cell in worksheet[1]:
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.alignment = Alignment(horizontal="center")
                
                logger.info(f"Combined report saved to: {combined_path}")
            
        except Exception as e:
            logger.error(f"Error creating combined report: {e}")

def main():
    """Main function to run the PDF extractor."""
    print("=" * 60)
    print("PDFxTractor2 - Enhanced PDF to Excel Extraction Tool")
    print("=" * 60)
    
    # Initialize extractor
    extractor = PDFExtractor()
    
    # Process all PDFs
    extractor.process_all_pdfs()
    
    print("\n" + "=" * 60)
    print("Processing complete! Check the Output folder for results.")
    print("=" * 60)

if __name__ == "__main__":
    main() 