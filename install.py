#!/usr/bin/env python3
"""
Installation script for PDFxTractor2
Helps users set up the environment and install dependencies.
"""

import os
import sys
import subprocess
import platform
from pathlib import Path

def check_python_version():
    """Check if Python version is compatible."""
    version = sys.version_info
    if version.major < 3 or (version.major == 3 and version.minor < 7):
        print("❌ Error: Python 3.7 or higher is required.")
        print(f"Current version: {version.major}.{version.minor}.{version.micro}")
        return False
    
    print(f"✅ Python version: {version.major}.{version.minor}.{version.micro}")
    return True

def check_pip():
    """Check if pip is available."""
    try:
        subprocess.run([sys.executable, "-m", "pip", "--version"], 
                      check=True, capture_output=True)
        print("✅ pip is available")
        return True
    except subprocess.CalledProcessError:
        print("❌ Error: pip is not available")
        return False

def install_dependencies():
    """Install required dependencies."""
    print("\n📦 Installing dependencies...")
    
    try:
        # Upgrade pip first
        print("Upgrading pip...")
        subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", "pip"], 
                      check=True, capture_output=True)
        
        # Install requirements
        print("Installing requirements...")
        result = subprocess.run([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"], 
                               check=True, capture_output=True, text=True)
        
        print("✅ Dependencies installed successfully")
        return True
        
    except subprocess.CalledProcessError as e:
        print(f"❌ Error installing dependencies: {e}")
        print("Try running: pip install -r requirements.txt manually")
        return False

def create_directories():
    """Create necessary directories."""
    directories = ["Input", "Output"]
    
    for directory in directories:
        Path(directory).mkdir(exist_ok=True)
        print(f"✅ Created directory: {directory}")

def test_installation():
    """Test if the installation was successful."""
    print("\n🧪 Testing installation...")
    
    try:
        # Test importing main modules
        import pdfplumber
        import pandas
        import openpyxl
        import PyPDF2
        
        print("✅ All required modules imported successfully")
        
        # Test the main script
        from pdf_extractor2 import PDFExtractor
        extractor = PDFExtractor()
        print("✅ PDFExtractor class initialized successfully")
        
        return True
        
    except ImportError as e:
        print(f"❌ Import error: {e}")
        return False
    except Exception as e:
        print(f"❌ Error: {e}")
        return False

def main():
    """Main installation function."""
    print("=" * 60)
    print("PDFxTractor2 - Installation Script")
    print("=" * 60)
    
    # Check Python version
    if not check_python_version():
        sys.exit(1)
    
    # Check pip
    if not check_pip():
        sys.exit(1)
    
    # Create directories
    create_directories()
    
    # Install dependencies
    if not install_dependencies():
        sys.exit(1)
    
    # Test installation
    if not test_installation():
        print("\n❌ Installation test failed. Please check the errors above.")
        sys.exit(1)
    
    print("\n" + "=" * 60)
    print("🎉 Installation completed successfully!")
    print("=" * 60)
    print("\nNext steps:")
    print("1. Place your PDF files in the 'Input' folder")
    print("2. Run: python pdf_extractor2.py")
    print("3. Check the 'Output' folder for results")
    print("\nFor testing:")
    print("- python test_extractor.py list")
    print("- python test_extractor.py test 'filename.pdf'")
    print("\nFor batch processing:")
    print("- python batch_processor.py")
    print("\nFor help:")
    print("- python pdf_extractor2.py --help")
    print("- python batch_processor.py --help")

if __name__ == "__main__":
    main() 