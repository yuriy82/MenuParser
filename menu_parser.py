#!/usr/bin/env python3
"""
Menu Parser - A command-line tool for converting unstructured menu documents 
into structured meal plans with nutrition enrichment.
"""

import os
import sys
import json
import csv
import re
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any
from dataclasses import dataclass, asdict
from datetime import datetime, timedelta

import click
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml

# Import our custom modules
try:
    from parsers import (
        PDFParser, DOCXParser, TextParser, OCRParser,
        LanguageDetector, NutritionCalculator
    )
    from models import Meal, Day, Week, NutritionFacts
    from exporters import WordExporter, JSONExporter, CSVExporter
except ImportError:
    # For development/testing when modules are in the same directory
    import sys
    import os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from parsers import (
        PDFParser, DOCXParser, TextParser, OCRParser,
        LanguageDetector, NutritionCalculator
    )
    from models import Meal, Day, Week, NutritionFacts
    from exporters import WordExporter, JSONExporter, CSVExporter

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


@dataclass
class MenuParserConfig:
    """Configuration for the menu parser."""
    input_file: str
    output_file: str
    days: int = 21
    nutrition_db: Optional[str] = None
    export_json: Optional[str] = None
    export_csv: Optional[str] = None
    language: Optional[str] = None
    verbose: bool = False


class MenuParser:
    """Main menu parser class that orchestrates the parsing and generation process."""
    
    def __init__(self, config: MenuParserConfig):
        self.config = config
        self.parsers = {
            '.pdf': PDFParser(),
            '.docx': DOCXParser(),
            '.txt': TextParser(),
            '.jpg': OCRParser(),
            '.jpeg': OCRParser(),
            '.png': OCRParser(),
            '.tiff': OCRParser(),
        }
        
        # Initialize components
        self.language_detector = LanguageDetector()
        self.nutrition_calculator = NutritionCalculator()
        
        # Load nutrition database if provided
        if config.nutrition_db and os.path.exists(config.nutrition_db):
            self.nutrition_calculator.load_database(config.nutrition_db)
        
        # Initialize exporters
        self.word_exporter = WordExporter()
        self.json_exporter = JSONExporter()
        self.csv_exporter = CSVExporter()
        
        # Parsed data
        self.raw_text = ""
        self.parsed_meals: List[Day] = []
        self.language = "en"
    
    def parse_input_file(self) -> str:
        """Parse the input file and extract raw text."""
        input_path = Path(self.config.input_file)
        
        if not input_path.exists():
            raise FileNotFoundError(f"Input file not found: {self.config.input_file}")
        
        file_extension = input_path.suffix.lower()
        
        if file_extension not in self.parsers:
            raise ValueError(f"Unsupported file format: {file_extension}")
        
        parser = self.parsers[file_extension]
        self.raw_text = parser.parse(self.config.input_file)
        
        if self.config.verbose:
            logger.info(f"Extracted {len(self.raw_text)} characters from {self.config.input_file}")
        
        return self.raw_text
    
    def detect_language(self) -> str:
        """Detect the language of the input text."""
        if self.config.language:
            self.language = self.config.language
        else:
            self.language = self.language_detector.detect(self.raw_text)
        
        if self.config.verbose:
            logger.info(f"Detected language: {self.language}")
        
        return self.language
    
    def parse_meals(self) -> List[Day]:
        """Parse the raw text into structured meal data."""
        # Split text into days
        day_blocks = self._split_into_days(self.raw_text)
        
        # Parse each day
        for i, day_text in enumerate(day_blocks[:self.config.days]):
            day = self._parse_day(day_text, i + 1)
            if day:
                self.parsed_meals.append(day)
        
        if self.config.verbose:
            logger.info(f"Parsed {len(self.parsed_meals)} days")
        
        return self.parsed_meals
    
    def _split_into_days(self, text: str) -> List[str]:
        """Split text into day blocks."""
        # Look for day patterns
        day_patterns = [
            r'Day\s+\d+',
            r'День\s+\d+',  # Ukrainian
            r'\d+\s*день',   # Ukrainian alternative
        ]
        
        # Find all day markers
        day_markers = []
        for pattern in day_patterns:
            matches = re.finditer(pattern, text, re.IGNORECASE)
            day_markers.extend([(m.start(), m.group()) for m in matches])
        
        # Sort by position
        day_markers.sort(key=lambda x: x[0])
        
        # Split text into day blocks
        day_blocks = []
        for i, (start, marker) in enumerate(day_markers):
            if i + 1 < len(day_markers):
                end = day_markers[i + 1][0]
            else:
                end = len(text)
            
            day_block = text[start:end].strip()
            if day_block:
                day_blocks.append(day_block)
        
        return day_blocks
    
    def _parse_day(self, day_text: str, day_number: int) -> Optional[Day]:
        """Parse a single day's text into a Day object."""
        meals = {
            'breakfast': None,
            'snack': None,
            'lunch': None,
            'dinner': None
        }
        
        # Define meal patterns for different languages
        meal_patterns = {
            'en': {
                'breakfast': r'breakfast[:\s]*(.*?)(?=snack|lunch|dinner|$)',
                'snack': r'snack[:\s]*(.*?)(?=breakfast|lunch|dinner|$)',
                'lunch': r'lunch[:\s]*(.*?)(?=breakfast|snack|dinner|$)',
                'dinner': r'dinner[:\s]*(.*?)(?=breakfast|snack|lunch|$)',
            },
            'uk': {
                'breakfast': r'снід+а+н+о+к+[:\s]*(.*?)(?=перек+у+с+|об+і+д+|вечер+я+|$)',
                'snack': r'перек+у+с+[:\s]*(.*?)(?=снід+а+н+о+к+|об+і+д+|вечер+я+|$)',
                'lunch': r'об+і+д+[:\s]*(.*?)(?=снід+а+н+о+к+|перек+у+с+|вечер+я+|$)',
                'dinner': r'вечер+я+[:\s]*(.*?)(?=снід+а+н+о+к+|перек+у+с+|об+і+д+|$)',
            }
        }
        
        patterns = meal_patterns.get(self.language, meal_patterns['en'])
        
        for meal_type, pattern in patterns.items():
            match = re.search(pattern, day_text, re.IGNORECASE | re.DOTALL)
            if match:
                meal_text = match.group(1).strip()
                meal = self._parse_meal(meal_text, meal_type)
                if meal:
                    meals[meal_type] = meal
        
        # Create Day object
        day = Day(
            day_number=day_number,
            breakfast=meals['breakfast'],
            snack=meals['snack'],
            lunch=meals['lunch'],
            dinner=meals['dinner']
        )
        
        return day
    
    def _parse_meal(self, meal_text: str, meal_type: str) -> Optional[Meal]:
        """Parse meal text into a Meal object."""
        # Extract meal name
        lines = meal_text.split('\n')
        meal_name = lines[0].strip() if lines else ""
        
        # Extract ingredients and instructions
        ingredients = []
        instructions = []
        
        in_ingredients = False
        in_instructions = False
        
        for line in lines[1:]:
            line = line.strip()
            if not line:
                continue
            
            # Check for section headers
            if re.match(r'ingredients?[:\s]*', line, re.IGNORECASE):
                in_ingredients = True
                in_instructions = False
                continue
            elif re.match(r'instructions?[:\s]*', line, re.IGNORECASE):
                in_ingredients = False
                in_instructions = True
                continue
            
            # Add to appropriate section
            if in_ingredients:
                ingredients.append(line)
            elif in_instructions:
                instructions.append(line)
            else:
                # If no section header found, assume it's ingredients
                ingredients.append(line)
        
        if not meal_name:
            return None
        
        # Create Meal object
        meal = Meal(
            name=meal_name,
            meal_type=meal_type,
            ingredients=ingredients,
            instructions=instructions
        )
        
        # Calculate nutrition facts
        meal.nutrition = self.nutrition_calculator.calculate_nutrition(meal)
        
        return meal
    
    def generate_weeks(self) -> List[Week]:
        """Group days into weeks."""
        weeks = []
        for i in range(0, len(self.parsed_meals), 7):
            week_days = self.parsed_meals[i:i+7]
            week = Week(
                week_number=len(weeks) + 1,
                days=week_days
            )
            weeks.append(week)
        
        return weeks
    
    def export_word_document(self) -> None:
        """Export the parsed data to a Word document."""
        weeks = self.generate_weeks()
        self.word_exporter.export(
            weeks=weeks,
            output_file=self.config.output_file,
            language=self.language
        )
        
        if self.config.verbose:
            logger.info(f"Word document exported to: {self.config.output_file}")
    
    def export_json(self) -> None:
        """Export data to JSON format."""
        if not self.config.export_json:
            return
        
        data = {
            'days': [asdict(day) for day in self.parsed_meals],
            'weeks': [asdict(week) for week in self.generate_weeks()],
            'metadata': {
                'total_days': len(self.parsed_meals),
                'language': self.language,
                'generated_at': datetime.now().isoformat()
            }
        }
        
        self.json_exporter.export(data, self.config.export_json)
        
        if self.config.verbose:
            logger.info(f"JSON data exported to: {self.config.export_json}")
    
    def export_csv(self) -> None:
        """Export data to CSV format."""
        if not self.config.export_csv:
            return
        
        self.csv_exporter.export(self.parsed_meals, self.config.export_csv)
        
        if self.config.verbose:
            logger.info(f"CSV data exported to: {self.config.export_csv}")
    
    def run(self) -> None:
        """Run the complete menu parsing process."""
        try:
            # Parse input file
            self.parse_input_file()
            
            # Detect language
            self.detect_language()
            
            # Parse meals
            self.parse_meals()
            
            # Export Word document
            self.export_word_document()
            
            # Export additional formats if requested
            self.export_json()
            self.export_csv()
            
            logger.info("Menu parsing completed successfully!")
            
        except Exception as e:
            logger.error(f"Error during menu parsing: {str(e)}")
            raise


@click.command()
@click.option('--input', '-i', required=True, help='Input file path (PDF, DOCX, TXT, or image)')
@click.option('--output', '-o', required=True, help='Output Word document path')
@click.option('--days', '-d', default=21, help='Number of days to parse (default: 21)')
@click.option('--nutrition-db', help='Optional nutrition database CSV file')
@click.option('--export-json', help='Export meal data to JSON file')
@click.option('--export-csv', help='Export meal data to CSV file')
@click.option('--language', type=click.Choice(['en', 'uk']), help='Force language detection')
@click.option('--verbose', '-v', is_flag=True, help='Enable verbose logging')
def main(input, output, days, nutrition_db, export_json, export_csv, language, verbose):
    """Menu Parser - Convert unstructured menu documents into structured meal plans."""
    
    # Set logging level
    if verbose:
        logging.getLogger().setLevel(logging.DEBUG)
    
    # Create configuration
    config = MenuParserConfig(
        input_file=input,
        output_file=output,
        days=days,
        nutrition_db=nutrition_db,
        export_json=export_json,
        export_csv=export_csv,
        language=language,
        verbose=verbose
    )
    
    # Create and run parser
    parser = MenuParser(config)
    parser.run()


if __name__ == '__main__':
    main() 