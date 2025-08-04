#!/usr/bin/env python3
"""
Test script for the Menu Parser tool.
"""

import os
import sys
import logging
from pathlib import Path

# Add current directory to path for imports
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from menu_parser import MenuParser, MenuParserConfig

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


def test_english_menu():
    """Test parsing English menu."""
    print("\n=== Testing English Menu Parsing ===")
    
    config = MenuParserConfig(
        input_file="sample_menu.txt",
        output_file="output_english_menu.docx",
        days=7,
        nutrition_db="sample_nutrition.csv",
        export_json="output_english_menu.json",
        export_csv="output_english_menu.csv",
        language="en",
        verbose=True
    )
    
    parser = MenuParser(config)
    parser.run()
    
    print("✓ English menu parsing completed successfully!")


def test_ukrainian_menu():
    """Test parsing Ukrainian menu."""
    print("\n=== Testing Ukrainian Menu Parsing ===")
    
    config = MenuParserConfig(
        input_file="sample_menu_ukrainian.txt",
        output_file="output_ukrainian_menu.docx",
        days=2,
        nutrition_db="sample_nutrition.csv",
        export_json="output_ukrainian_menu.json",
        export_csv="output_ukrainian_menu.csv",
        language="uk",
        verbose=True
    )
    
    parser = MenuParser(config)
    parser.run()
    
    print("✓ Ukrainian menu parsing completed successfully!")


def test_without_nutrition_db():
    """Test parsing without custom nutrition database."""
    print("\n=== Testing Without Custom Nutrition Database ===")
    
    config = MenuParserConfig(
        input_file="sample_menu.txt",
        output_file="output_default_nutrition.docx",
        days=3,
        export_json="output_default_nutrition.json",
        verbose=True
    )
    
    parser = MenuParser(config)
    parser.run()
    
    print("✓ Default nutrition parsing completed successfully!")


def main():
    """Run all tests."""
    print("Menu Parser Test Suite")
    print("=" * 50)
    
    # Check if sample files exist
    required_files = [
        "sample_menu.txt",
        "sample_menu_ukrainian.txt",
        "sample_nutrition.csv"
    ]
    
    missing_files = [f for f in required_files if not os.path.exists(f)]
    if missing_files:
        print(f"❌ Missing required files: {missing_files}")
        print("Please ensure all sample files are present.")
        return
    
    try:
        # Test English menu
        test_english_menu()
        
        # Test Ukrainian menu
        test_ukrainian_menu()
        
        # Test without nutrition database
        test_without_nutrition_db()
        
        print("\n" + "=" * 50)
        print("🎉 All tests completed successfully!")
        print("\nGenerated files:")
        print("- output_english_menu.docx (Word document)")
        print("- output_english_menu.json (JSON data)")
        print("- output_english_menu.csv (CSV data)")
        print("- output_ukrainian_menu.docx (Word document)")
        print("- output_ukrainian_menu.json (JSON data)")
        print("- output_ukrainian_menu.csv (CSV data)")
        print("- output_default_nutrition.docx (Word document)")
        print("- output_default_nutrition.json (JSON data)")
        
    except Exception as e:
        print(f"❌ Test failed: {str(e)}")
        logger.error(f"Test failed: {str(e)}", exc_info=True)


if __name__ == '__main__':
    main() 