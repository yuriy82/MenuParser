# Menu Parser

A command-line tool for converting unstructured menu documents into structured meal plans with nutrition enrichment.

> **Note**: This repository has been cleaned up to remove temporary files, test scripts, and multiple versions of output data, ensuring a clean and professional codebase ready for production use.

## Features

### Core Functionality (Must Have)
- **Multi-format Input Support**: PDF, DOCX, raw text, and scanned images via OCR
- **Daily Structure Parsing**: Breakfast, snacks, lunch, dinner (with salad + main courses)
- **Ingredient & Instruction Extraction**: Parses ingredients lists and cooking instructions per course
- **Nutrition Calculation**: Calculates carbs, proteins, fats for each meal individually
- **Nutrition Summaries**: Daily and weekly nutrition summaries
- **Word Document Output**: Formatted Microsoft Word document ready for printing
- **Command-line Interface**: Accepts source file and day-count parameters

### Enhanced Features (Should Have)
- **Nutrition Overrides**: User-provided nutrition values via local database
- **Export Options**: JSON or CSV export for downstream integrations

### Advanced Features (Could Have)
- **Language Detection**: English/Ukrainian language detection and parsing
- **Unit Conversions**: Grams ↔ pieces conversion based on conversion table
- **Custom Templates**: Plugin system for customizing Word output styles

## Installation

### Quick Installation
```bash
# Clone the repository
git clone <repository-url>
cd MenuParser

# Run the automated installation script
python install.py
```

### Manual Installation
1. Clone the repository
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
3. Install Tesseract OCR (for image processing):
   - Windows: Download from https://github.com/UB-Mannheim/tesseract/wiki
   - Linux: `sudo apt-get install tesseract-ocr`
   - macOS: `brew install tesseract`

## Usage

### Basic Usage
```bash
python menu_parser.py --input menu.pdf --days 21 --output meal_plan.docx
```

### Advanced Usage
```bash
python menu_parser.py --input menu.docx --days 28 --output meal_plan.docx --nutrition-db nutrition.csv --export-json meal_data.json
```

### Command Line Options
- `--input`: Source file (PDF, DOCX, TXT, or image)
- `--days`: Number of days to parse (default: 21)
- `--output`: Output Word document path
- `--nutrition-db`: Optional nutrition database CSV file
- `--export-json`: Export meal data to JSON
- `--export-csv`: Export meal data to CSV
- `--language`: Force language detection (en/uk)

## Input Format Examples

The tool can handle various input formats:

### Text Format
```
Day 1
Breakfast: Oatmeal with berries
Ingredients: 1 cup oats, 1/2 cup berries
Instructions: Cook oats, add berries

Snack: Apple
Ingredients: 1 apple
Instructions: Wash and slice

Lunch: Grilled chicken salad
Ingredients: 200g chicken, mixed greens, olive oil
Instructions: Grill chicken, assemble salad

Dinner: Salmon with vegetables
Ingredients: 150g salmon, broccoli, carrots
Instructions: Bake salmon, steam vegetables
```

### Supported File Types
- **PDF**: Extracted text from PDF documents
- **DOCX**: Microsoft Word documents
- **TXT**: Plain text files
- **Images**: Scanned documents via OCR

## Output Format

The tool generates a structured Word document containing:
- Daily meal tables with nutrition facts
- Recipe sections with ingredients and instructions
- Daily nutrition summaries
- Weekly nutrition summaries
- Print-ready formatting

## Nutrition Database

Create a CSV file with custom nutrition values:
```csv
ingredient,carbs,protein,fat,unit
chicken,0,25,3,100g
salmon,0,22,13,100g
oats,68,13,6,100g
```

## Project Structure

```
MenuParser/
├── menu_parser.py              # Main CLI interface
├── models.py                   # Data models and structures
├── parsers.py                  # File format parsers
├── exporters.py                # Output format exporters
├── demo.py                     # Interactive demo script
├── install.py                  # Automated installation script
├── setup.py                    # Package setup
├── requirements.txt            # Python dependencies
├── README.md                   # This file
├── DOCUMENTATION.md            # Comprehensive documentation
├── FEATURES.md                 # Feature summary
├── sample_menu.txt             # Sample English menu
├── sample_menu_ukrainian.txt   # Sample Ukrainian menu
└── sample_nutrition.csv        # Sample nutrition database
```

## License

MIT License 