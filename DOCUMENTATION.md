# Menu Parser Documentation

## Table of Contents

1. [Overview](#overview)
2. [Installation](#installation)
3. [Quick Start](#quick-start)
4. [Command Line Interface](#command-line-interface)
5. [Input Formats](#input-formats)
6. [Output Formats](#output-formats)
7. [Nutrition Calculation](#nutrition-calculation)
8. [Language Support](#language-support)
9. [API Reference](#api-reference)
10. [Examples](#examples)
11. [Troubleshooting](#troubleshooting)
12. [Development](#development)

## Overview

The Menu Parser is a comprehensive command-line tool designed to convert unstructured menu documents into structured meal plans with nutrition enrichment. It supports multiple input formats, automatic language detection, and generates professional Word documents ready for printing.

### Key Features

- **Multi-format Input**: PDF, DOCX, TXT, and image files (with OCR)
- **Language Detection**: Automatic detection of English and Ukrainian
- **Nutrition Calculation**: Automatic nutrition facts calculation based on ingredients
- **Professional Output**: Formatted Word documents with tables and summaries
- **Export Options**: JSON and CSV export for downstream integration
- **Custom Nutrition Database**: Support for user-provided nutrition values

## Installation

### Prerequisites

- Python 3.8 or higher
- Tesseract OCR (for image processing)

### Quick Installation

```bash
# Clone or download the project
git clone <repository-url>
cd MenuParser

# Run the automated installation script
python install.py
```

The installation script will:
- Install all required Python dependencies
- Verify Tesseract OCR installation
- Set up the project for immediate use

### Manual Installation

```bash
# Install dependencies
pip install -r requirements.txt

# Install Tesseract OCR
# Windows: Download from https://github.com/UB-Mannheim/tesseract/wiki
# macOS: brew install tesseract
# Linux: sudo apt-get install tesseract-ocr
```

## Quick Start

### Basic Usage

```bash
# Parse a text file and generate Word document
python menu_parser.py --input sample_menu.txt --output meal_plan.docx

# Parse PDF with custom nutrition database
python menu_parser.py --input menu.pdf --nutrition-db nutrition.csv --output plan.docx

# Parse with additional exports
python menu_parser.py --input menu.docx --export-json data.json --export-csv data.csv
```

### Test the Installation

```bash
# Run the demo script
python demo.py
```

## Command Line Interface

### Options

| Option | Short | Required | Description |
|--------|-------|----------|-------------|
| `--input` | `-i` | Yes | Input file path (PDF, DOCX, TXT, or image) |
| `--output` | `-o` | Yes | Output Word document path |
| `--days` | `-d` | No | Number of days to parse (default: 21) |
| `--nutrition-db` | | No | Optional nutrition database CSV file |
| `--export-json` | | No | Export meal data to JSON file |
| `--export-csv` | | No | Export meal data to CSV file |
| `--language` | | No | Force language detection (en/uk) |
| `--verbose` | `-v` | No | Enable verbose logging |

### Examples

```bash
# Basic parsing
python menu_parser.py -i menu.txt -o output.docx

# Parse 28 days with custom nutrition database
python menu_parser.py -i menu.pdf -o plan.docx -d 28 --nutrition-db nutrition.csv

# Force Ukrainian language detection
python menu_parser.py -i menu.txt -o output.docx --language uk

# Export to multiple formats
python menu_parser.py -i menu.docx -o plan.docx --export-json data.json --export-csv data.csv

# Verbose output for debugging
python menu_parser.py -i menu.txt -o output.docx -v
```

## Input Formats

### Supported File Types

- **PDF**: Extracted text from PDF documents
- **DOCX**: Microsoft Word documents
- **TXT**: Plain text files
- **Images**: JPG, PNG, TIFF (requires Tesseract OCR)

### Text Format Structure

The parser expects a structured format with day blocks and meal sections:

```
Day 1
Breakfast: Meal Name
Ingredients: ingredient1, ingredient2, ingredient3
Instructions: step1, step2, step3

Snack: Meal Name
Ingredients: ingredient1, ingredient2
Instructions: step1, step2

Lunch: Meal Name
Ingredients: ingredient1, ingredient2, ingredient3
Instructions: step1, step2, step3

Dinner: Meal Name
Ingredients: ingredient1, ingredient2, ingredient3
Instructions: step1, step2, step3

Day 2
...
```

### Ukrainian Format

```
День 1
Сніданок: Назва Страви
Інгредієнти: інгредієнт1, інгредієнт2
Інструкції: крок1, крок2
...
```

## Output Formats

### Word Document

The generated Word document includes:

- **Title Page**: Document title and metadata
- **Weekly Sections**: Each week on a separate page
- **Daily Tables**: Overview table for each day
- **Recipe Sections**: Detailed ingredients and instructions
- **Nutrition Facts**: Per-meal nutrition information
- **Daily Summaries**: Total nutrition per day
- **Weekly Summaries**: Total and average nutrition per week

### JSON Export

```json
{
  "days": [
    {
      "day_number": 1,
      "breakfast": {
        "name": "Oatmeal with Berries",
        "meal_type": "breakfast",
        "ingredients": ["1 cup oats", "1/2 cup berries"],
        "instructions": ["Cook oats", "Add berries"],
        "nutrition": {
          "calories": 389.0,
          "carbs": 68.0,
          "protein": 13.0,
          "fat": 6.0
        }
      },
      "total_nutrition": {
        "calories": 1200.0,
        "carbs": 150.0,
        "protein": 80.0,
        "fat": 45.0
      }
    }
  ],
  "metadata": {
    "total_days": 7,
    "language": "en",
    "generated_at": "2024-01-01T12:00:00"
  }
}
```

### CSV Export

The CSV export includes one row per meal with columns:
- Day, Meal_Type, Meal_Name, Ingredients, Instructions
- Calories, Protein_g, Carbs_g, Fat_g, Fiber_g, Sugar_g, Sodium_mg

## Nutrition Calculation

### Default Database

The tool includes a built-in nutrition database with common ingredients. Values are per 100g unless specified otherwise.

### Custom Nutrition Database

Create a CSV file with custom nutrition values:

```csv
ingredient,calories,carbs,protein,fat,fiber,sugar,sodium,unit
chicken,165,0,25,3,0,0,74,100g
salmon,208,0,22,13,0,0,59,100g
oats,389,68,13,6,10,1,2,100g
```

### Unit Conversions

The tool automatically converts common units:
- `g`, `gram`, `grams` → 1.0
- `kg`, `kilogram`, `kilograms` → 1000.0
- `cup`, `cups` → 240.0
- `tbsp`, `tablespoon`, `tablespoons` → 15.0
- `tsp`, `teaspoon`, `teaspoons` → 5.0
- `piece`, `pieces` → 100.0 (default)

## Language Support

### Automatic Detection

The tool automatically detects English or Ukrainian based on:
- Character patterns (Ukrainian Cyrillic characters)
- Common meal words (сніданок, обід, вечеря, etc.)

### Manual Language Selection

```bash
# Force English
python menu_parser.py -i menu.txt -o output.docx --language en

# Force Ukrainian
python menu_parser.py -i menu.txt -o output.docx --language uk
```

## API Reference

### MenuParser Class

```python
from menu_parser import MenuParser, MenuParserConfig

config = MenuParserConfig(
    input_file="menu.txt",
    output_file="output.docx",
    days=21,
    nutrition_db="nutrition.csv",
    export_json="data.json",
    export_csv="data.csv",
    language="en",
    verbose=True
)

parser = MenuParser(config)
parser.run()
```

### Models

```python
from models import Meal, Day, Week, NutritionFacts

# Create a meal
meal = Meal(
    name="Oatmeal with Berries",
    meal_type="breakfast",
    ingredients=["1 cup oats", "1/2 cup berries"],
    instructions=["Cook oats", "Add berries"]
)

# Create a day
day = Day(
    day_number=1,
    breakfast=meal,
    lunch=meal,
    dinner=meal
)
```

## Examples

### Example 1: Basic Menu Parsing

```bash
# Parse a simple text menu
python menu_parser.py -i sample_menu.txt -o meal_plan.docx
```

### Example 2: PDF with Custom Nutrition

```bash
# Parse PDF with custom nutrition database
python menu_parser.py -i menu.pdf -o plan.docx --nutrition-db nutrition.csv
```

### Example 3: Multi-format Export

```bash
# Parse and export to multiple formats
python menu_parser.py -i menu.docx -o plan.docx --export-json data.json --export-csv data.csv
```

### Example 4: Ukrainian Menu

```bash
# Parse Ukrainian menu
python menu_parser.py -i ukrainian_menu.txt -o plan.docx --language uk
```

## Troubleshooting

### Common Issues

#### 1. Import Errors
```
ModuleNotFoundError: No module named 'parsers'
```
**Solution**: Ensure all files are in the same directory or install the package properly.

#### 2. Tesseract Not Found
```
FileNotFoundError: [Errno 2] No such file or directory: 'tesseract'
```
**Solution**: Install Tesseract OCR for your operating system.

#### 3. PDF Parsing Issues
```
PyPDF2.errors.PdfReadError: File is not a PDF
```
**Solution**: Ensure the PDF file is not corrupted and is a valid PDF document.

#### 4. Nutrition Calculation Errors
```
Warning: Error calculating nutrition for ingredient 'unknown_ingredient'
```
**Solution**: Add the ingredient to your custom nutrition database CSV file.

### Debug Mode

Enable verbose logging for detailed information:

```bash
python menu_parser.py -i menu.txt -o output.docx -v
```

### Log Files

The tool logs information to help with debugging:
- File parsing status
- Language detection results
- Nutrition calculation details
- Export progress

## Development

### Project Structure

```
MenuParser/
├── menu_parser.py      # Main CLI interface
├── models.py           # Data models
├── parsers.py          # File format parsers
├── exporters.py        # Output format exporters
├── requirements.txt    # Dependencies
├── setup.py           # Package setup
├── install.py         # Automated installation script
├── demo.py            # Demo script
├── README.md          # Project overview
├── DOCUMENTATION.md   # Comprehensive documentation
├── FEATURES.md        # Feature summary
├── sample_menu.txt    # Sample English menu
├── sample_menu_ukrainian.txt # Sample Ukrainian menu
├── sample_nutrition.csv # Sample nutrition database
└── .gitignore         # Git ignore patterns
```

### Repository Cleanup
The project has been cleaned up to remove temporary files, test scripts, and multiple versions of output data, ensuring a clean and professional codebase ready for production use.

### Adding New Features

1. **New File Format**: Add parser class to `parsers.py`
2. **New Output Format**: Add exporter class to `exporters.py`
3. **New Language**: Update language detection in `parsers.py`
4. **New Nutrition Data**: Extend the nutrition database

### Testing

```bash
# Run the demo script
python demo.py
```

### Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests for new functionality
5. Submit a pull request

## License

This project is licensed under the MIT License. See the LICENSE file for details.

## Support

For issues and questions:
1. Check the troubleshooting section
2. Review the examples
3. Enable verbose logging for debugging
4. Create an issue with detailed information

---

*Last updated: January 2024* 