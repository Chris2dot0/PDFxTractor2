"""
Configuration file for PDFxTractor2
Customize extraction patterns, output formats, and processing settings.
"""

# Output configuration
OUTPUT_FORMATS = ['excel', 'json']  # Available: 'excel', 'json', 'csv'
CREATE_COMBINED_REPORT = True
EXCEL_FORMATTING = True

# Logging configuration
LOG_LEVEL = 'INFO'  # DEBUG, INFO, WARNING, ERROR
LOG_TO_FILE = True
LOG_TO_CONSOLE = True

# Processing configuration
EXTRACT_TABLES = True
EXTRACT_IMAGES = False  # Future feature
MAX_PAGES_PER_PDF = None  # None for unlimited
SKIP_EMPTY_PDFS = True

# Custom field patterns for engineering documents
# Add your specific patterns here
CUSTOM_FIELD_PATTERNS = {
    # Example custom patterns
    'project_name': r'(?i)(project\s*name|project\s*title)\s*[:=]?\s*([^,\n]+)',
    'document_number': r'(?i)(document\s*no\.?|doc\s*number|drawing\s*no\.?)\s*[:=]?\s*([A-Z0-9\-_]+)',
    'revision': r'(?i)(revision|rev\.?)\s*[:=]?\s*([A-Z0-9]+)',
    'date': r'(?i)(date|issued\s*date)\s*[:=]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})',
    'engineer': r'(?i)(engineer|designer|prepared\s*by)\s*[:=]?\s*([^,\n]+)',
    'approved_by': r'(?i)(approved\s*by|authorized\s*by)\s*[:=]?\s*([^,\n]+)',
}

# Table detection patterns
TABLE_DETECTION_PATTERNS = [
    r'(?i)specification\s*table',
    r'(?i)technical\s*data',
    r'(?i)design\s*parameters',
    r'(?i)operating\s*conditions',
    r'(?i)material\s*specifications',
    r'(?i)dimensions',
    r'(?i)performance\s*data',
]

# Excel formatting settings
EXCEL_STYLES = {
    'header_font': {
        'bold': True,
        'color': 'FFFFFF',
        'size': 12
    },
    'header_fill': {
        'start_color': '366092',
        'end_color': '366092',
        'fill_type': 'solid'
    },
    'data_font': {
        'size': 11
    },
    'alternate_row_fill': {
        'start_color': 'F2F2F2',
        'end_color': 'F2F2F2',
        'fill_type': 'solid'
    }
}

# File naming patterns
OUTPUT_FILE_PATTERNS = {
    'excel': '{filename}_extracted.xlsx',
    'json': '{filename}_extracted.json',
    'combined': 'combined_extraction_report.xlsx'
}

# Supported file extensions
SUPPORTED_EXTENSIONS = ['.pdf']

# Error handling
CONTINUE_ON_ERROR = True
MAX_RETRIES = 3
RETRY_DELAY = 1  # seconds

# Performance settings
BATCH_SIZE = 10  # Number of PDFs to process in parallel (future feature)
MEMORY_LIMIT = '2GB'  # Memory limit for processing large PDFs 