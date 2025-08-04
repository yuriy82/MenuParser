#!/usr/bin/env python3
"""
Installation script for Menu Parser tool.
"""

import os
import sys
import subprocess
import platform

def check_python_version():
    """Check if Python version is compatible."""
    if sys.version_info < (3, 8):
        print("❌ Python 3.8 or higher is required.")
        print(f"Current version: {sys.version}")
        return False
    print(f"✓ Python version: {sys.version}")
    return True

def install_dependencies():
    """Install required dependencies."""
    print("\n📦 Installing dependencies...")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"])
        print("✓ Dependencies installed successfully!")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ Failed to install dependencies: {e}")
        return False

def check_tesseract():
    """Check if Tesseract OCR is installed."""
    print("\n🔍 Checking Tesseract OCR installation...")
    
    try:
        result = subprocess.run(["tesseract", "--version"], 
                              capture_output=True, text=True)
        if result.returncode == 0:
            print("✓ Tesseract OCR is installed")
            return True
    except FileNotFoundError:
        pass
    
    print("⚠️  Tesseract OCR not found. Image processing will not work.")
    print("To install Tesseract:")
    if platform.system() == "Windows":
        print("  - Download from: https://github.com/UB-Mannheim/tesseract/wiki")
    elif platform.system() == "Darwin":  # macOS
        print("  - Run: brew install tesseract")
    else:  # Linux
        print("  - Run: sudo apt-get install tesseract-ocr")
    
    return False

def run_tests():
    """Run basic tests to verify installation."""
    print("\n🧪 Running basic tests...")
    try:
        subprocess.check_call([sys.executable, "test_menu_parser.py"])
        print("✓ All tests passed!")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ Tests failed: {e}")
        return False

def main():
    """Main installation function."""
    print("Menu Parser - Installation Script")
    print("=" * 40)
    
    # Check Python version
    if not check_python_version():
        return False
    
    # Install dependencies
    if not install_dependencies():
        return False
    
    # Check Tesseract
    check_tesseract()
    
    # Run tests
    if not run_tests():
        return False
    
    print("\n" + "=" * 40)
    print("🎉 Installation completed successfully!")
    print("\nUsage examples:")
    print("  python menu_parser.py --input sample_menu.txt --output meal_plan.docx")
    print("  python menu_parser.py --input menu.pdf --days 21 --output plan.docx")
    print("  python menu_parser.py --input menu.docx --nutrition-db nutrition.csv --export-json data.json")
    
    return True

if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1) 